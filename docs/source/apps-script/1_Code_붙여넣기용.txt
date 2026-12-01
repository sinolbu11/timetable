/**
 * 학교 시간표 변동 관리 (구글 시트용 Apps Script) · v0.1
 *
 * - 수업계: 구글 시트에서 교사·기본 시간표·변동을 관리하고, '전체현황' 탭에서
 *   모든 선생님의 하루 시간표와 빈 시간을 한눈에 봅니다.
 * - 선생님 PC 프로그램: 웹 앱 주소 + 읽기 키로 내 시간표와 변동을 2~3분마다 읽어갑니다.
 * - 변동이 저장되면 관련 선생님께 학교 메일로 알림을 보냅니다(설정에서 끌 수 있음).
 */

var SH = { SET: '설정', T: '교사', B: '기본시간표', C: '변동', O: '전체현황', H: '시수', BL: '시정', W: '주간 변동' };
var DOWS = ['일', '월', '화', '수', '목', '금', '토'];
var TYPES = ['교체', '보강', '합반'];
var OLD_TYPES = ['자습', '취소', '강의실 변경'];   // 이전에 입력한 줄도 계속 계산되도록
var T_HEAD = ['이름', '담당 과목', '학교 메일', '담임 반', '개인 코드 (자동)'];
var B_HEAD = ['이름', '요일', '교시', '반', '과목', '강의실'];
var C_HEAD = ['유형', '반', '날짜', '교시', '상대 날짜', '상대 교시', '상대 반', '들어갈 선생님', '메모', '원래 수업 (자동)', '바뀐 내용 (자동)', '상태 (자동)', '알림 (자동)', '나이스 반영', '확인한 선생님 (자동)'];
var COL = { TYPE: 1, CLS: 2, DATE: 3, PERIOD: 4, DATE2: 5, PERIOD2: 6, CLS2: 7, TEACHER: 8, MEMO: 9, ORIG: 10, DESC: 11, STATUS: 12, NOTIFY: 13, NEIS: 14, ACK: 15 };
var MAX_ROWS = 2000;

/* ======================= 메뉴 ======================= */

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('시간표 관리')
    .addItem('변동 등록 (시간표에서 클릭)', 'openChangeDialog')
    .addItem('출장·연수 일괄 보강', 'openBulkDialog')
    .addSeparator()
    .addSubMenu(ui.createMenu('나이스')
      .addItem('나이스 입력 도우미', 'openNeisHelper')
      .addItem('주간 변동 내역 내보내기 (엑셀·PDF)', 'openWeeklyExport')
      .addItem('나이스 교사 시간표 가져오기 (학기 초)', 'importNeisTeacherTable'))
    .addSubMenu(ui.createMenu('보기·집계')
      .addItem('전체 현황 새로고침', 'refreshOverview')
      .addItem('날짜별 선생님 시수 (감독 배정용)', 'openHours')
      .addItem('보강·교체 횟수 집계 (선생님별)', 'openCoverStats'))
    .addSubMenu(ui.createMenu('변동 탭 정리')
      .addItem('변동 상태 다시 확인', 'revalidateAll')
      .addItem('변동 정리하기 (여러 번 바꾼 것을 최종 결과만)', 'compactChanges')
      .addItem('알림 지금 보내기', 'processNotifications'))
    .addSubMenu(ui.createMenu('선생님·학생 안내')
      .addItem('선생님 개인 코드 메일 보내기', 'sendTeacherCodes')
      .addItem('반 시간표 주소 보기 (학생용)', 'showClassUrl'))
    .addSeparator()
    .addSubMenu(ui.createMenu('설정·관리')
      .addItem('처음 설정하기', 'setup')
      .addItem('학사일정 불러오기 확인', 'checkSchedule')
      .addItem('읽기 키 보기 (관리용)', 'showKey')
      .addItem('읽기 키 새로 만들기', 'resetKey')
      .addSeparator()
      .addItem('학기 마감 (기록 보관 후 새로 시작)', 'closeSemester')
      .addItem('예시 데이터 넣기 (테스트용)', 'fillSample'))
    .addToUi();
}


/* ======================= 권한 확인 ======================= */
/**
 * 웹 화면(google.script.run)에서는 이름 끝에 _가 없는 함수를 누구나 부를 수 있어서,
 * 시트를 바꾸는 기능은 시트 편집 권한이 있는 사람만 실행되게 막습니다.
 */
function requireEditor_() {
  var email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
  var ok = false;
  var ck = 'ED|' + email;
  try { if (email && CacheService.getScriptCache().get(ck) === '1') return; } catch (e) { }
  if (email) {
    try { ok = email === String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
    if (!ok) {
      try { ok = SpreadsheetApp.getActive().getEditors().some(function (u) { return String(u.getEmail()).toLowerCase() === email; }); } catch (e) { }
    }
  }
  if (!ok) throw new Error('이 기능은 시간표 시트 편집 권한이 있는 선생님만 쓸 수 있어요.');
  try { CacheService.getScriptCache().put(ck, '1', 600); } catch (e) { }   // 10분 동안은 다시 확인하지 않음 (빠르게)
}

/* ======================= 처음 설정 ======================= */

function setup() {
  requireEditor_();
  var ss = SpreadsheetApp.getActive();

  var set = ensureSheet_(ss, SH.SET, ['항목', '값'], [160, 320]);
  if (set.getLastRow() < 2) {
    set.getRange(2, 1, 6, 2).setValues([
      ['학교 이름', '심인고등학교'],
      ['교육청 코드', 'D10'],
      ['학교 코드', '7240094'],
      ['하루 교시 수', 7],
      ['메일 알림', '사용'],
      ['읽기 키', newKey_()]
    ]);
    set.getRange('B6').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['사용', '사용 안 함'], true).build());
    set.getRange('A9').setValue('읽기 키는 선생님 PC 프로그램 설정에 넣는 값이에요. 바깥에 공유하지 마세요.').setFontColor('#5F6368');
  }
  // 이전 버전에서 만든 시트에도 새 설정 줄을 추가
  ensureSettingRow_(set, '관리자 메일', Session.getEffectiveUser().getEmail());
  ensureSettingRow_(set, '나이스 인증키', '');
  ensureSettingRow_(set, 'PC 앱 주소', '');
  ensureSettingRow_(set, '교시 시작 시간', '08:40, 09:40, 10:40, 11:40, 13:30, 14:30, 15:30');
  ensureSettingRow_(set, '수업 시간(분)', 50);
  ensureSettingRow_(set, '전날 메일 알림', '사용 안 함');
  try {
    var dl = set.getRange(1, 1, set.getLastRow(), 1).getValues().map(function (r) { return String(r[0]).trim(); }).indexOf('전날 메일 알림');
    if (dl >= 0) set.getRange(dl + 1, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['사용', '사용 안 함'], true).build())
      .setNote('사용: 매일 오후 4시쯤, 다음 수업일에 바뀐 수업이 있는 선생님께만 메일을 한 번 더 보내요.');
  } catch (e) { }

  var t = ensureSheet_(ss, SH.T, T_HEAD, [120, 160, 240, 90, 130]);
  if (!String(t.getRange(1, 5).getValue()).trim()) {
    t.getRange(1, 5).setValue('개인 코드 (자동)').setFontWeight('bold').setBackground('#1A1C1E').setFontColor('#FFFFFF');
  }
  t.getRange('E1').setNote('선생님 PC 앱(트레이 앱)에 넣는 개인 코드예요. 자동으로 만들어져요.\n코드가 새어 나갔다면 그 칸을 지우고 [시간표 관리 → 선생님 개인 코드 메일 보내기]를 다시 누르면 새 코드가 만들어져요.');
  ensureTeacherCodes_();
  t.getRange('A1').setNote('이름은 겹치지 않게 적어 주세요. 동명이인은 "김민수A", "김민수B"처럼 구분해요.');

  var b = ensureSheet_(ss, SH.B, B_HEAD, [120, 60, 60, 70, 180, 120]);
  b.getRange(2, 2, MAX_ROWS, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['월', '화', '수', '목', '금'], true).build());
  b.getRange(2, 1, MAX_ROWS, 1).setDataValidation(teacherRule_(ss));
  b.getRange('A1').setNote('학기 초 수업계 시간표 자료를 한 줄에 한 수업씩 넣어요. 반은 "2-3"처럼 적어요.');

  b.getRange(2, 4, MAX_ROWS, 1).setNumberFormat('@');
  var c = ensureChangeSheet_(ss, true);
  ensureBellSheet_(ss);
  t.getRange(2, 4, MAX_ROWS, 1).setNumberFormat('@');
  fixClsCells_(t, 4); fixClsCells_(b, 4); fixClsCells_(c, COL.CLS); fixClsCells_(c, COL.CLS2);

  var o = ensureSheet_(ss, SH.O, null, [110, 120, 120, 120, 120, 120, 120, 120]);
  if (!o.getRange('B1').getValue()) {
    o.getRange('A1').setValue('날짜').setFontWeight('bold');
    o.getRange('B1').setValue(new Date()).setNumberFormat('yyyy-mm-dd (ddd)')
      .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build())
      .setBackground('#FFF7E6').setFontWeight('bold');
    o.getRange('C1').setValue('← 날짜를 바꾸면 그날 전체 선생님 시간표가 다시 그려져요.').setFontColor('#5F6368');
  }

  ss.setActiveSheet(c);
  installTriggers_();
  bumpVersion_();
  refreshOverview();
  ss.toast('설정을 마쳤어요. 교사 탭과 기본시간표 탭부터 채워 주세요.', '시간표 관리', 8);
}

/** 날짜로 바뀌어 저장된 반 칸("3-5" → 3월 5일)을 다시 글자 "3-5"로 되돌림 */
function fixClsCells_(sh, col) {
  if (!sh || sh.getLastRow() < 2) return;
  var rg = sh.getRange(2, col, sh.getLastRow() - 1, 1);
  var vals = rg.getValues(), changed = false;
  for (var i = 0; i < vals.length; i++) {
    var v = vals[i][0];
    if (Object.prototype.toString.call(v) === '[object Date]') { vals[i][0] = normCls(v); changed = true; }
  }
  rg.setNumberFormat('@');
  if (changed) rg.setValues(vals);
}

/** 변동 탭을 새 칸 구성(유형·반·날짜·교시·상대 날짜…)으로 준비. 예전 형식이면 보관 후 새로 만듦 */
function ensureChangeSheet_(ss, force) {
  var old = ss.getSheetByName(SH.C);
  if (!force && old && String(old.getRange(1, 1).getValue()).trim() === '유형') return ensureAckCol_(old);   // 이미 새 형식이면 그대로
  var carry = [];
  if (old && old.getLastRow() > 0 && String(old.getRange(1, 1).getValue()).trim() !== '유형') {
    // 예전 칸 구성의 변동 탭은 이름을 바꿔 보관하고, 새 형식으로 잘못 들어간 줄(첫 칸이 유형)만 옮겨 담음
    if (old.getLastRow() > 1) {
      old.getRange(2, 1, old.getLastRow() - 1, 9).getValues().forEach(function (r) {
        if (TYPES.indexOf(String(r[0]).trim()) >= 0) {
          r[COL.CLS - 1] = normCls(r[COL.CLS - 1]);     // "1-6"이 날짜로 바뀌어 있었으면 되돌림
          r[COL.CLS2 - 1] = normCls(r[COL.CLS2 - 1]);
          carry.push(r);
        }
      });
    }
    old.setName('변동(이전 형식) ' + Utilities.formatDate(new Date(), tz_(), 'MMdd HHmm'));
  }
  var c = ensureSheet_(ss, SH.C, C_HEAD, [70, 80, 120, 50, 120, 70, 90, 110, 160, 160, 300, 240, 130, 80]);
  var periods = [];
  for (var i = 1; i <= 10; i++) periods.push(String(i));
  var dateRule = SpreadsheetApp.newDataValidation().requireDate().build();
  var perRule = SpreadsheetApp.newDataValidation().requireValueInList(periods, true).build();
  c.getRange(2, COL.TYPE, MAX_ROWS, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TYPES, true).build());
  c.getRange(2, COL.CLS, MAX_ROWS, 1).setNumberFormat('@');
  c.getRange(2, COL.CLS2, MAX_ROWS, 1).setNumberFormat('@');
  c.getRange(2, COL.DATE, MAX_ROWS, 1).setDataValidation(dateRule).setNumberFormat('yyyy-mm-dd (ddd)');
  c.getRange(2, COL.DATE2, MAX_ROWS, 1).setDataValidation(dateRule).setNumberFormat('yyyy-mm-dd (ddd)');
  c.getRange(2, COL.PERIOD, MAX_ROWS, 1).setDataValidation(perRule);
  c.getRange(2, COL.PERIOD2, MAX_ROWS, 1).setDataValidation(perRule);
  c.getRange(2, COL.TEACHER, MAX_ROWS, 1).setDataValidation(teacherRule_(ss));
  c.getRange(2, COL.NEIS, MAX_ROWS, 1).insertCheckboxes();
  c.getRange(1, COL.ORIG, MAX_ROWS + 1, 4).setBackground('#F1F1EC');
  c.getRange(1, COL.ORIG, 1, 4).setBackground('#E2E2DD').setFontColor('#1A1C1E');
  c.getRange('A1').setNote('교체: 반·날짜·교시 + 상대 날짜·상대 교시 (두 수업의 선생님은 시간표에서 자동으로 찾아요)\n보강: 반·날짜·교시 + 들어갈 선생님\n합반: 반·날짜·교시 + 상대 반(같은 시간에 함께 수업할 반)');
  c.getRange('G1').setNote('교체: 다른 반 수업과 바꿀 때만 적어요 (비우면 같은 반).\n합반: 함께 수업할 반을 적어요.');
  if (carry.length) {
    c.getRange(2, COL.CLS, carry.length, 1).setNumberFormat('@');
    c.getRange(2, COL.CLS2, carry.length, 1).setNumberFormat('@');
    c.getRange(2, 1, carry.length, 9).setValues(carry);
  }
  return ensureAckCol_(c);
}

/** 변동 탭 맨 끝 "확인한 선생님" 칸 (예전에 만든 탭에도 추가) */
function ensureAckCol_(sh) {
  var label = C_HEAD[COL.ACK - 1];
  if (sh.getMaxColumns() < COL.ACK) sh.insertColumnsAfter(sh.getMaxColumns(), COL.ACK - sh.getMaxColumns());
  if (String(sh.getRange(1, COL.ACK).getValue()).trim() !== label) {
    sh.getRange(1, COL.ACK).setValue(label).setFontWeight('bold').setBackground('#E2E2DD').setFontColor('#1A1C1E')
      .setNote('선생님이 "내 시간표" 화면이나 PC 앱에서 [확인했어요]를 누르면 이름과 시각이 자동으로 적혀요.\n변동 내용을 고치면 다시 비워져요.');
    sh.setColumnWidth(COL.ACK, 240);
  }
  return sh;
}

function ensureSettingRow_(set, label, value) {
  var last = Math.max(set.getLastRow(), 1);
  var labels = set.getRange(1, 1, last, 1).getValues().map(function (r) { return String(r[0]).trim(); });
  if (labels.indexOf(label) >= 0) return;
  // 설정 줄은 2행부터 이어져 있으므로, 처음 나오는 빈 줄(안내 문구 위)에 넣기
  var row = 2;
  while (row - 1 < labels.length && labels[row - 1]) row++;
  if (row <= set.getLastRow()) set.insertRowBefore(row);
  set.getRange(row, 1, 1, 2).setValues([[label, value]]);
}

function ensureSheet_(ss, name, headers, widths) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (headers && sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#1A1C1E').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  }
  if (widths) widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  return sh;
}

function teacherRule_(ss) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInRange(ss.getSheetByName(SH.T).getRange('A2:A'), true)
    .setAllowInvalid(false).build();
}

function installTriggers_() {
  var ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var f = t.getHandlerFunction();
    if (f === 'onSheetEdit' || f === 'onSheetChange' || f === 'processNotifications' || f === 'dailyDigest') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onSheetChange').forSpreadsheet(ss).onChange().create();
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(16).create();
  ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('processNotifications').timeBased().everyMinutes(5).create();
}

/* ======================= 선생님 개인 코드 ======================= */

/** 교사 탭에서 개인 코드가 빈 선생님에게 겹치지 않는 코드를 만들어 줌 */
function ensureTeacherCodes_() {
  var t = SpreadsheetApp.getActive().getSheetByName(SH.T);
  if (!t || t.getLastRow() < 2) return 0;
  var rg = t.getRange(2, 1, t.getLastRow() - 1, 5);
  var v = rg.getValues();
  var used = {}, made = 0;
  v.forEach(function (r) { if (r[4]) used[String(r[4]).toUpperCase()] = true; });
  var ch = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  for (var i = 0; i < v.length; i++) {
    if (!String(v[i][0]).trim() || String(v[i][4]).trim()) continue;
    var c;
    do { c = ''; for (var k = 0; k < 8; k++) c += ch.charAt(Math.floor(Math.random() * ch.length)); } while (used[c]);
    used[c] = true; v[i][4] = c; made++;
  }
  if (made) { t.getRange(2, 5, v.length, 1).setValues(v.map(function (r) { return [r[4]]; })); bumpVersion_(); }
  return made;
}

/** 각 선생님 학교 메일로 개인 코드를 보냄 */
function sendTeacherCodes() {
  requireEditor_();
  var ui = SpreadsheetApp.getUi();
  ensureTeacherCodes_();
  var s = readSettings_();
  var list = readTeachers_().filter(function (t) { return t.email && t.code; });
  var noMail = readTeachers_().filter(function (t) { return !t.email; }).length;
  if (!list.length) { ui.alert('학교 메일이 적힌 선생님이 없어요. 교사 탭의 학교 메일 칸을 먼저 채워 주세요.'); return; }
  var r = ui.alert('선생님 개인 코드 메일 보내기', list.length + '명에게 각자의 개인 코드를 학교 메일로 보낼까요?' +
    (noMail ? '\n(학교 메일이 없는 ' + noMail + '명은 빠져요)' : ''), ui.ButtonSet.YES_NO);
  if (r !== ui.Button.YES) return;
  var school = String(s['학교 이름'] || '');
  var url = String(s['PC 앱 주소'] || '').trim();
  list.forEach(function (t) {
    MailApp.sendEmail({
      to: t.email,
      subject: '[' + school + '] 내 시간표 프로그램 개인 코드',
      body: t.name + ' 선생님, 안녕하세요.\n\n' +
        '내 시간표 프로그램(작업 표시줄 시간표 아이콘)에 넣을 개인 코드예요.\n\n' +
        '    개인 코드: ' + t.code + '\n\n' +
        '프로그램을 처음 실행하면 설정 창이 떠요. "개인 코드" 칸에 위 코드를 넣고 저장하면 선생님 시간표만 보여요.\n' +
        (url ? '데이터 주소 칸이 비어 있다면 이 주소를 넣어 주세요: ' + url + '\n' : '') +
        '\n이 코드는 선생님만 쓰는 코드예요. 다른 분께 알려 주지 마세요.\n수업계 시간표 시트에서 자동으로 보낸 메일이에요.'
    });
  });
  ui.alert(list.length + '명에게 보냈어요.');
}

/* ======================= 설정·키 ======================= */

function newKey_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }

function showKey() {
  requireEditor_();
  var s = readSettings_();
  SpreadsheetApp.getUi().alert('읽기 키', '선생님 PC 프로그램 설정에 넣을 값이에요.\n\n' + s['읽기 키'] + '\n\n바깥에 공유하지 마세요.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function resetKey() {
  requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var r = ui.alert('읽기 키 새로 만들기', '새 키를 만들면 지금 키를 쓰는 모든 PC 프로그램에 새 키를 다시 넣어야 해요. 계속할까요?', ui.ButtonSet.YES_NO);
  if (r !== ui.Button.YES) return;
  var set = SpreadsheetApp.getActive().getSheetByName(SH.SET);
  var vals = set.getRange(1, 1, set.getLastRow(), 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (vals[i][0] === '읽기 키') { set.getRange(i + 1, 2).setValue(newKey_()); break; }
  }
  bumpVersion_();
  showKey();
}

function readSettings_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.SET);
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0]) out[String(r[0]).trim()] = r[1];
  });
  return out;
}

/* ======================= 교시 시간 ======================= */
/** 설정 탭 "교시 시작 시간"(08:40, 09:40 …)과 "수업 시간(분)" → [{p, s:'08:40', e:'09:30'}] */
function bells_(s) { return parseBells_(s['교시 시작 시간'], s['수업 시간(분)']); }
/** 수업 시간(분): "45" 하나면 모든 교시, "50, 50, 45" 처럼 쓰면 교시 순서대로 (모자라면 마지막 값) */
function lensOf_(lenRaw, fallback) {
  var a = String(lenRaw == null ? '' : lenRaw).split(/[,\s/]+/).map(Number).filter(function (x) { return x > 0; });
  return a.length ? a : [Number(fallback) || 50];
}
function lenAt_(lens, p) { return lens[Math.min(p - 1, lens.length - 1)]; }
function parseBells_(raw, lenRaw) {
  var lens = lensOf_(lenRaw, 50), out = [];
  if (Object.prototype.toString.call(raw) === '[object Date]') raw = Utilities.formatDate(raw, tz_(), 'HH:mm');
  String(raw || '').split(/[,\s/]+/).forEach(function (x) {
    var m = String(x).match(/^(\d{1,2})[:.시](\d{2})/);
    if (!m) return;
    var st = Number(m[1]) * 60 + Number(m[2]), en = st + lenAt_(lens, out.length + 1);
    function hm(v) { return ('0' + Math.floor(v / 60)).slice(-2) + ':' + ('0' + v % 60).slice(-2); }
    out.push({ p: out.length + 1, s: hm(st), e: hm(en) });
  });
  return out;
}

/**
 * 그날 교시 시간. "시정" 탭에 그 날짜 줄이 있으면 그것, 없으면 그 요일 줄, 없으면 설정 탭 기본값.
 * 반환: { bells: [{p,s,e}], note: '단축수업' }
 */
function bellsFor_(ymd, s) {
  var rows = cachedRead_('BL', readBellRows_);
  var hit = rows.filter(function (r) { return r.key === ymd; })[0] || rows.filter(function (r) { return r.key === dowOf(ymd); })[0];
  if (hit) {
    var len = hit.len || s['수업 시간(분)'];
    var starts = String(hit.times || '').match(/\d{1,2}[:.시]\d{2}/g) || [];
    var b = starts.length === 1
      ? autoBells_(starts[0], len, Number(s['하루 교시 수']) || 7)          // 1교시 시작만 적으면 자동 계산
      : parseBells_(hit.times || s['교시 시작 시간'], len);
    if (b.length) return { bells: b, note: hit.note || '시정 변경' };
  }
  return { bells: bells_(s), note: '' };
}
/** 1교시 시작 시간 + 수업 시간(분) → 쉬는 시간 10분, 4교시 뒤 점심 60분으로 교시 시간 계산 */
function autoBells_(start, lenRaw, periods) {
  var m = String(start).match(/(\d{1,2})[:.시](\d{2})/);
  if (!m) return [];
  var lens = lensOf_(lenRaw, 50), t = Number(m[1]) * 60 + Number(m[2]), out = [];
  function hm(v) { return ('0' + Math.floor(v / 60)).slice(-2) + ':' + ('0' + v % 60).slice(-2); }
  for (var p = 1; p <= periods; p++) {
    var len = lenAt_(lens, p);
    out.push({ p: p, s: hm(t), e: hm(t + len) });
    t += len + (p === 4 ? 60 : 10);
  }
  return out;
}
function readBellRows_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.BL);
  if (!sh || sh.getLastRow() < 2) return [];
  var rg = sh.getRange(2, 1, sh.getLastRow() - 1, 4), disp = rg.getDisplayValues();
  return rg.getValues().map(function (r, i) {
    var k = r[0], key = '';
    if (Object.prototype.toString.call(k) === '[object Date]') key = Utilities.formatDate(k, tz_(), 'yyyy-MM-dd');
    else {
      var v = String(k || '').trim(), m = v.match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
      key = m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : ('월화수목금'.indexOf(v.charAt(0)) >= 0 ? v.charAt(0) : '');
    }
    var times = String(disp[i][1] || '')   // 화면에 보이는 글자 그대로 (시각으로 바뀌어도 읽히게)
      .replace(/(오후|PM|pm)\s*(\d{1,2})([:.]\d{2})/g, function (_, ap, h, mm) { h = Number(h); return (h < 12 ? h + 12 : h) + mm; })
      .replace(/(오전|AM|am)\s*/g, '').replace(/(\d{1,2}:\d{2}):\d{2}/g, '$1');
    return { key: key, times: String(times || '').trim(), len: String(disp[i][2] || '').trim(), note: String(r[3] || '').trim() };
  }).filter(function (r) { return r.key; });
}
/** 시정 탭 준비 (처음 설정하기에서) */
function ensureBellSheet_(ss) {
  var sh = ss.getSheetByName(SH.BL);
  if (sh) return sh;
  sh = ensureSheet_(ss, SH.BL, ['날짜 또는 요일', '교시 시작 시간', '수업 시간(분)', '메모 (화면에 보여요)'], [130, 420, 100, 220]);
  sh.getRange(2, 2, MAX_ROWS, 2).setNumberFormat('@');
  sh.getRange('A1').setNote('특정 날짜만 교시 시간이 바뀌면 날짜(예: 2026-11-12)를, 매주 같은 요일이 다르면 요일(예: 수)을 적어요.\n날짜 줄이 요일 줄보다 먼저 적용돼요. 이 탭에 없는 날은 설정 탭의 교시 시작 시간을 써요.');
  sh.getRange('B1').setNote('보통은 1교시 시작 시간 하나만 적어요. (예: 09:30)\n그러면 C열 수업 시간(분)으로 나머지 교시를 계산해요. 쉬는 시간 10분, 4교시 뒤 점심 60분.\n교시마다 직접 정하려면 08:40, 09:35, 10:30 … 처럼 쉼표로 모두 적어요.');
  return sh;
}

/* ======================= 변동 확인 ======================= */
/** "홍길동 10/29 11:40, 김철수 10/29 12:00" 에 이름이 있는지 */
function ackHas_(ack, name) {
  return String(ack || '').split(/\s*,\s*/).some(function (x) { return x.split(' ')[0] === name; });
}
/** 이 변동에 "들어가는" 선생님들 (확인이 필요한 사람) */
function ackNeed_(atomics, eventRow) {
  var out = [];
  atomics.forEach(function (a) { if (a.eventRow === eventRow && a.to && out.indexOf(a.to) < 0) out.push(a.to); });
  return out;
}
/** 화면에서 [확인했어요] */
function ackChange(eventRow) {
  var who = whoAmI_();
  if (!who.name) throw new Error('교사 탭에서 선생님을 찾지 못했어요.');
  return ackFor_(who.name, eventRow);
}
function ackFor_(name, eventRow) {
  eventRow = Number(eventRow);
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    var sh = ensureAckCol_(SpreadsheetApp.getActive().getSheetByName(SH.C));
    if (!(eventRow >= 2 && eventRow <= sh.getLastRow())) throw new Error('변동을 찾지 못했어요.');
    var exp = expandEvents_(readEventsSheet_(), readBase_());
    if (ackNeed_(exp.atomics, eventRow).indexOf(name) < 0) throw new Error('선생님이 들어가는 변동이 아니에요.');
    var cell = sh.getRange(eventRow, COL.ACK), cur = String(cell.getValue() || '').trim();
    if (!ackHas_(cur, name)) {
      cur = (cur ? cur + ', ' : '') + name + ' ' + Utilities.formatDate(new Date(), tz_(), 'MM/dd HH:mm');
      cell.setValue(cur);
      bumpVersion_();
    }
    return { ok: true, ack: cur };
  } finally { lock.releaseLock(); }
}

/* ======================= 나이스 학사일정 ======================= */
/** 월요일부터 일주일 학사일정 → { 'yyyy-MM-dd': [{n: 이름, off: 쉬는 날, g: '1·2학년'}] }. 6시간 보관 */
function scheduleWeek_(mon) {
  var cache = CacheService.getScriptCache(), ck = 'SC|' + mon;
  try { var hit = cache.get(ck); if (hit) return JSON.parse(hit); } catch (e) { }
  var s = settingsFast_(), out = {}, ok = false;
  var office = String(s['교육청 코드'] || ''), school = String(s['학교 코드'] || '');
  if (office && school) {
    var q = ['Type=json', 'ATPT_OFCDC_SC_CODE=' + office, 'SD_SCHUL_CODE=' + school,
             'AA_FROM_YMD=' + mon.replace(/-/g, ''), 'AA_TO_YMD=' + addDays(mon, 6).replace(/-/g, '')];
    var key = String(s['나이스 인증키'] || '').trim();
    if (key) q.push('KEY=' + encodeURIComponent(key), 'pSize=100');
    try {
      var r = UrlFetchApp.fetch('https://open.neis.go.kr/hub/SchoolSchedule?' + q.join('&'), { muteHttpExceptions: true });
      var j = JSON.parse(r.getContentText());
      ok = true;
      if (j.SchoolSchedule) {
        (j.SchoolSchedule[1].row || []).forEach(function (row) {
          var d = String(row.AA_YMD), ymd = d.slice(0, 4) + '-' + d.slice(4, 6) + '-' + d.slice(6, 8);
          var dow = dowOf(ymd);
          if (dow === '토' || dow === '일') return;
          var name = String(row.EVENT_NM || '').trim();
          if (!name) return;
          var kind = String(row.SBTR_DD_SC_NM || '');
          var gs = [['ONE_GRADE_EVENT_YN', 1], ['TW_GRADE_EVENT_YN', 2], ['THREE_GRADE_EVENT_YN', 3]]
            .filter(function (x) { return String(row[x[0]] || '').toUpperCase() === 'Y'; }).map(function (x) { return x[1]; });
          var g = (gs.length && gs.length < 3) ? gs.join('·') + '학년' : '';
          if (!out[ymd]) out[ymd] = [];
          if (!out[ymd].some(function (x) { return x.n === name; }))
            out[ymd].push({ n: name, off: /휴업|공휴|휴일/.test(kind) || /방학|재량휴업|휴업일/.test(name), g: g });
        });
      }
    } catch (e) { }
  }
  try { cache.put(ck, JSON.stringify(out), ok ? 21600 : 600); } catch (e) { }
  return out;
}
/** 여러 날짜의 학사일정 (화면용) */
function scheduleFor_(from, days) {
  var out = {}, seen = {};
  for (var i = 0; i < days; i++) {
    var d = addDays(from, i), mon = mondayOf(d);
    if (dowOf(d) === '토' || dowOf(d) === '일') continue;
    if (!seen[mon]) seen[mon] = scheduleWeek_(mon);
    if (seen[mon][d]) out[d] = seen[mon][d];
  }
  return out;
}
/** 메뉴: 학사일정 불러오기 확인 (이번 달) */
function checkSchedule() {
  requireEditor_();
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var first = today.slice(0, 8) + '01', lines = [];
  for (var w = 0; w < 6; w++) {
    var mon = addDays(mondayOf(first), 7 * w);
    CacheService.getScriptCache().remove('SC|' + mon);
    var sc = scheduleWeek_(mon);
    Object.keys(sc).sort().forEach(function (d) {
      if (d.slice(0, 7) !== today.slice(0, 7)) return;
      sc[d].forEach(function (x) { lines.push(mdS_(d) + '(' + dowOf(d) + ') ' + x.n + (x.g ? ' [' + x.g + ']' : '') + (x.off ? '  ← 쉬는 날' : '')); });
    });
  }
  var key = String(readSettings_()['나이스 인증키'] || '').trim();
  SpreadsheetApp.getUi().alert('이번 달 학사일정',
    (lines.length ? lines.join('\n') : '불러온 일정이 없어요.') +
    (key ? '' : '\n\n※ 설정 탭 "나이스 인증키"가 비어 있으면 한 주에 5건까지만 받아와요. (open.neis.go.kr에서 무료 발급)'),
    SpreadsheetApp.getUi().ButtonSet.OK);
}

/** 화면·앱 요청용: 시트를 매번 읽지 않도록 버전별로 잠깐 보관 */
function cachedRead_(tag, fn) {
  var cache = CacheService.getScriptCache(), ck = tag + '|' + getVersion_();
  try { var hit = cache.get(ck); if (hit) return JSON.parse(hit); } catch (e) { }
  var v = fn();
  try { cache.put(ck, JSON.stringify(v), 21600); } catch (e) { }
  return v;
}
function settingsFast_() { return cachedRead_('SET', readSettings_); }
function teachersFast_() { return cachedRead_('TCH', readTeachers_); }

function getVersion_() { return PropertiesService.getScriptProperties().getProperty('ver') || '0'; }
function bumpVersion_() { PropertiesService.getScriptProperties().setProperty('ver', String(Date.now())); }

/* ======================= 데이터 읽기 ======================= */

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'Asia/Seoul'; }

function toYmd_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  var m = String(v).trim().match(/^(\d{4})[-.\/]\s*(\d{1,2})[-.\/]\s*(\d{1,2})/);
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

function readTeachers_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.T);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues()
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) {
      return { name: String(r[0]).trim(), subject: String(r[1]).trim(), email: String(r[2]).trim(), homeroom: normCls(r[3]), code: String(r[4] || '').trim() };
    });
}

function readBase_() {
  var cache = CacheService.getScriptCache(), ck = 'B|' + getVersion_();
  try { var hit = cache.get(ck); if (hit) return JSON.parse(hit); } catch (e) { }
  var out = readBaseSheet_();
  try { cache.put(ck, JSON.stringify(out), 21600); } catch (e) { }
  return out;
}
function readBaseSheet_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.B);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues()
    .filter(function (r) { return String(r[0]).trim() && r[1] && r[2]; })
    .map(function (r) {
      return { name: String(r[0]).trim(), dow: String(r[1]).trim().charAt(0), period: Number(r[2]), cls: normCls(r[3]), subject: String(r[4]).trim(), room: String(r[5]).trim() };
    });
}

/** 변동 탭의 한 줄 = 한 건. 버전별로 잠깐 보관해서 빠르게 (시트가 바뀌면 버전이 올라가 새로 읽음) */
function readEvents_() { return cachedRead_('EV', readEventsSheet_); }
/** 변동 탭을 직접 읽기 (메일 보내기처럼 최신 값이 꼭 필요할 때) */
function readEventsSheet_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.C);
  if (!sh || sh.getLastRow() < 2 || String(sh.getRange(1, 1).getValue()).trim() !== '유형') return [];
  var width = Math.min(C_HEAD.length, sh.getMaxColumns());
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    var type = String(r[COL.TYPE - 1]).trim(), date = toYmd_(r[COL.DATE - 1]);
    if (!type && !date) continue;
    out.push({
      row: i + 2, type: type, cls: normCls(r[COL.CLS - 1]), date: date, period: Number(r[COL.PERIOD - 1]) || 0,
      date2: toYmd_(r[COL.DATE2 - 1]), period2: Number(r[COL.PERIOD2 - 1]) || 0, cls2: normCls(r[COL.CLS2 - 1]),
      teacher: String(r[COL.TEACHER - 1]).trim(), memo: String(r[COL.MEMO - 1]).trim(),
      status: String(r[COL.STATUS - 1]), notify: String(r[COL.NOTIFY - 1]), neis: r[COL.NEIS - 1] === true,
      ack: String(r[COL.ACK - 1] || '')
    });
  }
  return out;
}

function mdS_(ymd) { return ymd.slice(5).replace('-', '/'); }
/** '월 11/09 3교시'. same이 같은 날짜면 '3교시'만 */
function slotL_(ymd, p, same) { return (same === ymd ? '' : dowOf(ymd) + ' ' + mdS_(ymd) + ' ') + p + '교시'; }

/**
 * 한 선생님 기준으로 변동을 묶어서 문장으로: 
 *  move = 내 수업이 옮겨져요 (빠진 칸과 들어간 칸을 한 건으로), in = 보강·합반 들어가요, out = 수업이 빠져요
 * changes는 칸별 최종 결과(atomics). 반환 항목의 date는 "내가 수업하는 날"(move·in) 또는 빠지는 날(out).
 */
function mineItems_(changes, who, base) {
  var res = [];
  if (!who) return res;
  function baseOf(c) { return base.filter(function (x) { return x.dow === dowOf(c.date) && x.period === c.period && x.cls === c.cls; })[0]; }
  function warnOf(c) { return String(c.status || '').charAt(0) === '⚠'; }
  var ins = changes.filter(function (c) { return c.to === who && c.from !== who; });
  var outs = changes.filter(function (c) { return c.from === who && c.to !== who; });
  var used = {};
  ins.forEach(function (c) {
    var w = warnOf(c), item = { date: c.date, period: c.period, cls: c.cls, subject: c.subject, row: c.eventRow,
      acked: ackHas_(c.ack, who), needAck: !w, warn: w, now: slotL_(c.date, c.period), old: '' };
    var m = null;
    if (c.type === '교체') {
      var cand = outs.filter(function (o, i) { o._i = i; return !used[i] && o.subject !== undefined && (baseOf(o) || {}).subject === c.subject && (o.cls === c.cls || o.eventRow === c.eventRow); });
      cand.sort(function (a, b) {
        var ea = a.eventRow === c.eventRow ? 0 : 1, eb = b.eventRow === c.eventRow ? 0 : 1;
        if (ea !== eb) return ea - eb;
        return Math.abs(new Date(a.date) - new Date(c.date)) - Math.abs(new Date(b.date) - new Date(c.date));
      });
      m = cand[0] || null;
    }
    if (m) {
      used[m._i] = 1;
      item.kind = 'move';
      item.title = '내 수업이 옮겨져요 · ' + c.cls + ' ' + c.subject;
      item.old = (m.cls !== c.cls ? m.cls + ' ' : '') + slotL_(m.date, m.period);
      item.oldDate = m.date;
      item.note = m.to && m.to === c.from ? m.to + ' 선생님과 교체' : (m.to ? '원래 시간엔 ' + m.to + ' 선생님이 들어가요' : '원래 시간은 비어요');
    } else if (c.type === '합반') {
      var b0 = baseOf(c);
      item.kind = 'in';
      item.title = '합반 수업 · ' + c.cls + ' 함께';
      item.note = (c.from ? c.from + ' 선생님 ' + (b0 ? b0.subject + ' ' : '') + '대신 ' : '') + c.cls + ' 학생도 함께 수업해요';
    } else {
      item.kind = 'in';
      item.title = (c.type === '보강' ? '보강 들어가요 · ' : '수업 들어가요 · ') + c.cls + ' ' + (c.subject || '');
      item.note = c.from ? c.from + ' 선생님 수업 대신' : '새로 들어가요';
    }
    res.push(item);
  });
  outs.forEach(function (o, i) {
    if (used[i]) return;
    var b0 = baseOf(o) || {};
    res.push({ kind: 'out', date: o.date, period: o.period, cls: o.cls, subject: b0.subject || '', row: o.eventRow, acked: null, needAck: false, warn: warnOf(o),
      title: '수업이 빠져요 · ' + o.cls + ' ' + (b0.subject || ''), old: slotL_(o.date, o.period), now: '',
      note: o.to ? (o.type === '보강' ? o.to + ' 선생님이 보강 들어가요' : o.type === '합반' ? o.to + ' 선생님 반과 합반해요' : o.to + ' 선생님 ' + (o.subject || '') + ' 수업으로 바뀌어요') : '수업이 없어져요' });
  });
  outs.forEach(function (o) { delete o._i; });
  res.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.period - b.period; });
  return res;
}

/**
 * 한 건(event)을 계산용 단위 변동(atomic)으로 풀기. 선생님은 반·날짜·교시로 기본 시간표에서 찾음.
 * 반환: { atomics: [...], err: {행: 메시지}, info: {행: {orig, desc, teachers}} }
 */
function expandEvents_(events, base) {
  // 변동 탭의 줄 순서대로 차례로 적용 (옮기고 또 옮기는 교체 가능).
  // 계산이 끝나면 칸(반·날짜·교시)마다 "원래 선생님 → 최종 선생님" 하나로 정리해서 내보냄.
  var err = {}, info = {}, cur = {}, touch = {}, order = [], idx = {};
  base.forEach(function (b) { var k = b.dow + '|' + b.period + '|' + b.cls; if (!idx[k]) idx[k] = b; });
  function owner(cls, ymd, p) { return idx[dowOf(ymd) + '|' + p + '|' + cls] || null; }
  function key(cls, ymd, p) { return cls + '|' + ymd + '|' + p; }
  function get(cls, ymd, p) {
    var k = key(cls, ymd, p);
    if (!(k in cur)) { var b = owner(cls, ymd, p); cur[k] = b ? { name: b.name, subject: b.subject, org: k } : null; }
    return cur[k];
  }
  function put(cls, ymd, p, v, ev) {
    var k = key(cls, ymd, p);
    cur[k] = v;
    if (!touch[k]) { touch[k] = { cls: cls, date: ymd, period: p }; order.push(k); }
    touch[k].type = ev.type; touch[k].ev = ev;
  }
  function where(cls, ymd, p) { return cls + ' ' + mdS_(ymd) + '(' + dowOf(ymd) + ') ' + p + '교시'; }
  var evs = events.slice().sort(function (x, y) { return x.row - y.row; });
  evs.forEach(function (ev) {
    var r = ev.row;
    if (!ev.type || !ev.cls || !ev.date || !ev.period) { err[r] = '⚠ 유형·반·날짜·교시를 모두 입력해 주세요.'; return; }
    if (TYPES.indexOf(ev.type) < 0) { err[r] = '⚠ 유형은 ' + TYPES.join(', ') + ' 중에서 골라 주세요.'; return; }
    if (!owner(ev.cls, ev.date, ev.period)) { err[r] = '⚠ ' + where(ev.cls, ev.date, ev.period) + '에는 기본 시간표 수업이 없어요.'; return; }
    var a = get(ev.cls, ev.date, ev.period);
    if (!a) { err[r] = '⚠ ' + where(ev.cls, ev.date, ev.period) + '에는 지금 수업이 없어요.'; return; }
    if (a.merge) { err[r] = '⚠ ' + where(ev.cls, ev.date, ev.period) + '은 이미 합반한 수업이라 다시 바꿀 수 없어요.'; return; }
    info[r] = { orig: a.name + ' · ' + a.subject, desc: '', teachers: [a.name] };
    if (ev.type === '교체') {
      if (!ev.date2 || !ev.period2) { err[r] = '⚠ 교체는 상대 날짜와 상대 교시를 입력해 주세요.'; return; }
      var cls2 = ev.cls2 || ev.cls;
      if (cls2 === ev.cls && ev.date2 === ev.date && ev.period2 === ev.period) { err[r] = '⚠ 같은 수업끼리는 교체할 수 없어요.'; return; }
      if (!owner(cls2, ev.date2, ev.period2)) { err[r] = '⚠ 상대 수업(' + where(cls2, ev.date2, ev.period2) + ')이 기본 시간표에 없어요.'; return; }
      var b = get(cls2, ev.date2, ev.period2);
      if (!b) { err[r] = '⚠ 상대 수업(' + where(cls2, ev.date2, ev.period2) + ')이 지금 없어요.'; return; }
      if (b.merge) { err[r] = '⚠ 상대 수업은 이미 합반한 수업이라 바꿀 수 없어요.'; return; }
      if (b.name === a.name) { err[r] = '⚠ 두 수업 모두 ' + a.name + ' 선생님 수업이라 교체할 필요가 없어요.'; return; }
      info[r].steps = [
        { cls: ev.cls, date: ev.date, period: Number(ev.period), was: a.subject, wasT: a.name, now: b.subject, nowT: b.name, pair: (cls2 !== ev.cls ? cls2 + ' ' : '') + mdS_(ev.date2) + '(' + dowOf(ev.date2) + ') ' + ev.period2 + '교시' },
        { cls: cls2, date: ev.date2, period: Number(ev.period2), was: b.subject, wasT: b.name, now: a.subject, nowT: a.name, pair: (cls2 !== ev.cls ? ev.cls + ' ' : '') + mdS_(ev.date) + '(' + dowOf(ev.date) + ') ' + ev.period + '교시' }];
      put(ev.cls, ev.date, ev.period, { name: b.name, subject: b.subject, org: b.org || '' }, ev);
      put(cls2, ev.date2, ev.period2, { name: a.name, subject: a.subject, org: a.org || '' }, ev);
      info[r].teachers.push(b.name);
      var x1 = (cls2 !== ev.cls ? ev.cls + ' ' : '') + slotL_(ev.date, ev.period), x2 = (cls2 !== ev.cls ? cls2 + ' ' : '') + slotL_(ev.date2, ev.period2, ev.date);
      var y2 = (cls2 !== ev.cls ? cls2 + ' ' : '') + slotL_(ev.date2, ev.period2), y1 = (cls2 !== ev.cls ? ev.cls + ' ' : '') + slotL_(ev.date, ev.period, ev.date2);
      info[r].lines = [{ name: a.name, text: x1 + ' → ' + x2, subj: a.subject }, { name: b.name, text: y2 + ' → ' + y1, subj: b.subject }];
      info[r].desc = mdS_(ev.date) + ' ' + ev.period + '교시 ' + ev.cls + ' ' + a.name + '→' + b.name + ' (' + b.subject + ')  /  ' +
                     mdS_(ev.date2) + ' ' + ev.period2 + '교시 ' + cls2 + ' ' + b.name + '→' + a.name + ' (' + a.subject + ')';
    } else if (ev.type === '보강') {
      if (!ev.teacher) { err[r] = '⚠ 보강은 들어갈 선생님을 골라 주세요.'; return; }
      if (ev.teacher === a.name) { err[r] = '⚠ 이미 ' + a.name + ' 선생님 수업이에요.'; return; }
      info[r].steps = [{ cls: ev.cls, date: ev.date, period: Number(ev.period), was: a.subject, wasT: a.name, now: a.subject, nowT: ev.teacher, pair: '' }];
      put(ev.cls, ev.date, ev.period, { name: ev.teacher, subject: a.subject, cover: 1 }, ev);
      info[r].teachers.push(ev.teacher);
      info[r].lines = [{ name: ev.teacher, text: slotL_(ev.date, ev.period) + ' 보강 들어감', subj: a.subject }, { name: a.name, text: '이 시간 빠짐', dim: 1 }];
      info[r].desc = mdS_(ev.date) + ' ' + ev.period + '교시 ' + ev.cls + ' ' + a.name + '→' + ev.teacher + ' (보강, ' + a.subject + ')';
    } else {
      var host = ev.teacher, hostCls = ev.cls2;
      if (hostCls) {
        var h = get(hostCls, ev.date, ev.period);
        if (!h) { err[r] = '⚠ 함께 수업할 ' + hostCls + '에는 그 시간 수업이 없어요.'; return; }
        host = h.name;
      }
      if (!host) { err[r] = '⚠ 합반은 상대 반(함께 수업할 반)을 적어 주세요.'; return; }
      if (host === a.name) { err[r] = '⚠ 같은 선생님이라 합반할 필요가 없어요.'; return; }
      info[r].steps = [{ cls: ev.cls, date: ev.date, period: Number(ev.period), was: a.subject, wasT: a.name, now: '(합반)', nowT: host, pair: hostCls ? hostCls + ' 와 함께' : '' }];
      put(ev.cls, ev.date, ev.period, { name: host, subject: '', merge: 1 }, ev);
      info[r].teachers.push(host);
      info[r].lines = [{ name: host, text: slotL_(ev.date, ev.period) + ' 합반 (' + (hostCls ? hostCls + ' + ' : '') + ev.cls + ' 함께)', subj: '' }, { name: a.name, text: '이 시간 빠짐', dim: 1 }];
      info[r].desc = mdS_(ev.date) + ' ' + ev.period + '교시 ' + host + ' 선생님이 ' + (hostCls ? hostCls + ' + ' : '') + ev.cls + ' 합반 (' + a.name + ' 빠짐)';
    }
  });
  // 칸마다 최종 결과 하나로 정리. 돌고 돌아 원래대로 돌아온 칸은 변동 없음.
  var atomics = [], seq = {};
  order.forEach(function (k) {
    var t = touch[k], f = cur[k], b0 = owner(t.cls, t.date, t.period), ev = t.ev;
    if (f && b0 && f.name === b0.name && f.subject === b0.subject && !f.merge) return;
    var n = seq[ev.row] = (seq[ev.row] || 0) + 1;
    atomics.push({ date: t.date, period: t.period, cls: t.cls, type: f && f.cover ? '보강' : f && f.merge ? '합반' : t.type,
                   from: b0 ? b0.name : '', to: f ? f.name : '', subject: f ? f.subject : '', room: '', org: (f && f.org && f.org !== k) ? f.org : '',
                   row: ev.row * 10 + n - 1, eventRow: ev.row, status: ev.status, notify: ev.notify, neis: ev.neis, memo: ev.memo, ack: ev.ack || '' });
  });
  atomics.sort(function (x, y) { return x.row - y.row; });
  return { atomics: atomics, err: err, info: info };
}

/** 계산용 변동 목록 (교체 한 줄 → 두 개) */
function readChanges_() {
  return expandEvents_(readEvents_(), readBase_()).atomics;
}

/* ======================= 핵심 계산 (순수 함수) ======================= */

/** "2학년 3반", "2-3", "2 - 3", 203 → "2-3" */
function normCls(v) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) return (v.getMonth() + 1) + '-' + v.getDate();
  var s = String(v === null || v === undefined ? '' : v).trim();
  if (!s) return '';
  var m = s.match(/^(\d+)\s*학년\s*(\d+)\s*반?$/) || s.match(/^(\d+)\s*[-\/·.]\s*(\d+)$/);
  if (m) return Number(m[1]) + '-' + Number(m[2]);
  if (/^\d{3}$/.test(s)) return Number(s.charAt(0)) + '-' + Number(s.slice(1));
  return s;
}

function ymdToUtc(ymd) { var p = ymd.split('-'); return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])); }
function addDays(ymd, n) { var d = ymdToUtc(ymd); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function dowOf(ymd) { return DOWS[ymdToUtc(ymd).getUTCDay()]; }
function mondayOf(ymd) { var w = ymdToUtc(ymd).getUTCDay(); if (w === 6) return addDays(ymd, 2); if (w === 0) return addDays(ymd, 1); return addDays(ymd, 1 - w); }

/**
 * 하루치 전체 선생님 시간표 = 기본 시간표 + 그날 변동.
 * 반환: { slots: {이름: {교시: [ {cls, subject, room, status, type, row} ]}}, conflicts: {이름: {교시: true}}, rowStatus: {행: 메시지} }
 * status: normal | added | removed | room
 */
function buildDay(ymd, base, changes) {
  var dow = dowOf(ymd);
  var slots = {};
  function list(name, p) {
    if (!slots[name]) slots[name] = {};
    if (!slots[name][p]) slots[name][p] = [];
    return slots[name][p];
  }
  base.forEach(function (b) {
    if (b.dow === dow) list(b.name, b.period).push({ cls: b.cls, subject: b.subject, room: b.room, status: 'normal', type: '', row: 0 });
  });
  function baseFor(cls, p) {
    for (var i = 0; i < base.length; i++) if (base[i].dow === dow && base[i].period === p && base[i].cls === cls) return base[i];
    return null;
  }
  function findEntry(name, cls, p) {
    var l = (slots[name] && slots[name][p]) || [];
    for (var i = 0; i < l.length; i++) if (l[i].cls === cls && l[i].status !== 'removed') return l[i];
    return null;
  }
  var rowStatus = {};
  var rowTo = {};
  changes.filter(function (c) { return c.date === ymd; })
    .sort(function (a, b) { return a.row - b.row; })
    .forEach(function (c) {
      if (!c.period || !c.cls || !c.type) { rowStatus[c.row] = '⚠ 날짜·교시·반·유형을 모두 입력해 주세요.'; return; }
      if (TYPES.indexOf(c.type) < 0 && OLD_TYPES.indexOf(c.type) < 0) { rowStatus[c.row] = '⚠ 유형은 ' + TYPES.join(', ') + ' 중에서 골라 주세요.'; return; }
      var b = baseFor(c.cls, c.period);
      var from = c.from || (b ? b.name : '');
      var orig = from ? findEntry(from, c.cls, c.period) : null;
      var notes = [];

      if (c.type === '강의실 변경') {
        if (!orig) { rowStatus[c.row] = '⚠ 이 반·교시의 원래 수업을 찾지 못했어요.'; return; }
        if (!c.room) { rowStatus[c.row] = '⚠ 바뀐 강의실을 입력해 주세요.'; return; }
        orig.room = c.room; orig.status = 'room'; orig.type = c.type; orig.row = c.row;
        rowStatus[c.row] = '반영됨 · ' + from + ' 선생님 강의실 → ' + c.room;
        return;
      }

      if (orig) { orig.status = 'removed'; orig.type = c.type; orig.row = c.row; }
      else if (from) notes.push(from + ' 선생님의 원래 수업은 기본 시간표에 없어요');
      else notes.push('원래 수업이 기본 시간표에 없어요');

      if (c.type === '취소') {
        rowStatus[c.row] = '반영됨 · 수업 없음' + (notes.length ? ' (' + notes.join(', ') + ')' : '');
        return;
      }
      if (!c.to) { rowStatus[c.row] = '⚠ 들어갈 선생님을 입력해 주세요.'; if (orig) orig.status = 'normal'; return; }
      var subj = c.subject || (c.type === '자습' ? '자습 감독' : (b ? b.subject : ''));
      if (c.type === '합반' && !c.subject) {
        var host = ((slots[c.to] || {})[c.period] || []).filter(function (e) { return e.status !== 'removed'; })[0];
        if (host) subj = host.subject;
        else notes.push(c.to + ' 선생님이 이 시간에 수업이 없어 보강과 같아요');
      }
      if (c.type === '자습' && c.subject) subj = '자습 감독 (' + c.subject + ')';
      list(c.to, c.period).push({ cls: c.cls, subject: subj, room: c.room || (b ? b.room : ''), status: 'added', type: c.type, row: c.row });
      rowTo[c.row] = c.to;
      rowStatus[c.row] = '반영됨 · ' + (from ? from + ' → ' : '') + c.to + (notes.length ? ' (' + notes.join(', ') + ')' : '');
    });

  // 겹침: 같은 시간에 수업이 둘 이상이고 그중 변동으로 추가된 수업이 있을 때만.
  // (기본 시간표의 합반 수업처럼 원래 함께 있는 수업은 겹침이 아님)
  var conflicts = {};
  Object.keys(slots).forEach(function (name) {
    Object.keys(slots[name]).forEach(function (p) {
      var live = slots[name][p].filter(function (e) { return e.status !== 'removed'; });
      if (live.length > 1 && live.some(function (e) { return e.status === 'added' && e.type !== '합반'; })) {
        if (!conflicts[name]) conflicts[name] = {};
        conflicts[name][p] = true;
        live.forEach(function (e) {
          if (e.row) rowStatus[e.row] = '⚠ ' + name + ' 선생님이 ' + p + '교시에 다른 수업(' + live.filter(function (x) { return x !== e; }).map(function (x) { return x.cls; }).join(', ') + ')과 겹쳐요.';
        });
      }
    });
  });
  return { slots: slots, conflicts: conflicts, rowStatus: rowStatus };
}

/* ======================= 편집 감지 ======================= */

/** 행 삭제·삽입은 onEdit 이 오지 않아서 따로 받아 다시 계산 (변동 줄을 행째 지웠을 때) */
function onSheetChange(e) {
  var type = e && e.changeType;
  if (['REMOVE_ROW', 'INSERT_ROW', 'REMOVE_GRID', 'INSERT_GRID', 'OTHER'].indexOf(type) < 0) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    bumpVersion_();
    validateAll_();
    refreshOverview();
    if (SpreadsheetApp.getActive().getSheetByName(SH.H)) refreshHours();
  } finally { lock.releaseLock(); }
}

function onSheetEdit(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  var name = sh.getName();
  if (name === SH.W) {
    if (e.range.getRow() === 1 && e.range.getColumn() <= 2 && e.range.getLastColumn() >= 2) { refreshWeekly(); return; }
    if (e.range.getRow() >= 4 && e.range.getColumn() <= WK_NEIS && e.range.getLastColumn() >= WK_NEIS) syncWeeklyNeis_(sh, e.range);
    return;
  }
  if (name === SH.H) {
    if (e.range.getRow() === 1 && e.range.getColumn() <= 4 && e.range.getLastColumn() >= 2) refreshHours();
    return;
  }
  if (name === SH.O) {
    if (e.range.getRow() === 1 && e.range.getColumn() <= 2 && e.range.getLastColumn() >= 2) refreshOverview();
    return;
  }
  if ([SH.T, SH.B, SH.C, SH.SET, SH.BL].indexOf(name) < 0) return;
  bumpVersion_();
  if (name !== SH.C) { if (name !== SH.SET && name !== SH.BL) refreshOverview(); return; }

  var r1 = Math.max(2, e.range.getRow()), r2 = e.range.getLastRow();
  if (r2 < 2) return;
  var touchedContent = e.range.getColumn() <= COL.MEMO;
  if (touchedContent) {
    var vals = sh.getRange(r1, 1, r2 - r1 + 1, COL.DATE).getValues();
    var mailOn = String(readSettings_()['메일 알림']).trim() === '사용';
    var stamp = '대기 ' + Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm');
    var nrg = sh.getRange(r1, COL.NOTIFY, vals.length, 1), nv = nrg.getValues();
    for (var i = 0; i < vals.length; i++) {
      var has = String(vals[i][COL.TYPE - 1]).trim() || vals[i][COL.DATE - 1];
      if (has) { if (mailOn) nv[i][0] = stamp; }
      else { sh.getRange(r1 + i, COL.ORIG, 1, 3).clearContent(); nv[i][0] = ''; }
    }
    nrg.setValues(nv);
    if (sh.getMaxColumns() >= COL.ACK) sh.getRange(r1, COL.ACK, vals.length, 1).clearContent();   // 내용이 바뀌면 확인을 다시 받음
  }
  validateAll_();
  // 전체현황·시수 탭은 그 탭 날짜와 관계있는 줄을 고쳤을 때만 다시 그림 (빠르게)
  try {
    var dv = sh.getRange(r1, COL.DATE, r2 - r1 + 1, COL.DATE2 - COL.DATE + 1).getValues();
    var touched = {};
    dv.forEach(function (r) { [r[0], r[COL.DATE2 - COL.DATE]].forEach(function (v) { var y = toYmd_(v); if (y) touched[y] = 1; }); });
    var dateCol = e.range.getColumn() <= COL.DATE2 && e.range.getLastColumn() >= COL.DATE;
    var ss = SpreadsheetApp.getActive(), o = ss.getSheetByName(SH.O), hs = ss.getSheetByName(SH.H);
    if (o && (dateCol || touched[toYmd_(o.getRange('B1').getValue())])) refreshOverview();
    if (hs && (dateCol || touched[toYmd_(hs.getRange('B1').getValue())])) refreshHours();
    var ws = ss.getSheetByName(SH.W);
    if (ws) {
      var wm = mondayOf(toYmd_(ws.getRange('B1').getValue()) || '2000-01-03'), inWeek = Object.keys(touched).some(function (y) { return y >= wm && y <= addDays(wm, 4); });
      var neisCol = e.range.getColumn() <= COL.NEIS && e.range.getLastColumn() >= COL.NEIS;
      if (dateCol || inWeek || neisCol) refreshWeekly();
    }
  } catch (err) { refreshOverview(); }
}

/** 모든 변동 줄의 원래 수업·바뀐 내용·상태 칸을 다시 계산해서 적음 */
function validateAll_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.C);
  if (!sh) return;
  var events = readEvents_(), base = readBase_();
  var exp = expandEvents_(events, base);
  var dates = {};
  exp.atomics.forEach(function (a) { dates[a.date] = true; });
  var st = {};
  Object.keys(dates).forEach(function (d) {
    var day = buildDay(d, base, exp.atomics);
    exp.atomics.forEach(function (a) {
      if (a.date !== d) return;
      var m = day.rowStatus[a.row] || '';
      if (m.charAt(0) === '⚠' && !st[a.eventRow]) st[a.eventRow] = m;
    });
  });
  try {
    var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'), weekCache = {};
    events.forEach(function (ev) {
      if (exp.err[ev.row] || st[ev.row]) return;
      [ev.date, ev.date2].forEach(function (d) {
        if (!d || d < addDays(today, -7) || st[ev.row]) return;
        var mon = mondayOf(d);
        if (!weekCache[mon]) weekCache[mon] = scheduleWeek_(mon);
        var off = (weekCache[mon][d] || []).filter(function (x) { return x.off; })[0];
        if (off) st[ev.row] = '⚠ ' + mdS_(d) + '은 학사일정상 쉬는 날(' + off.n + ')이에요.';
      });
    });
  } catch (e) { }
  // 한 줄씩 쓰지 않고 한 번에 써서 빠르게
  var last = sh.getLastRow();
  if (last >= 2) {
    var rg = sh.getRange(2, COL.ORIG, last - 1, 3), out = rg.getValues(), colors = [];
    for (var i = 0; i < out.length; i++) colors.push(['#1A1C1E']);
    events.forEach(function (ev) {
      var inf = exp.info[ev.row] || {};
      var msg = exp.err[ev.row] || st[ev.row] || '반영됨';
      out[ev.row - 2] = [inf.orig || '', inf.desc || '', msg];
      if (msg.charAt(0) === '⚠') colors[ev.row - 2] = ['#B42318'];
    });
    rg.setValues(out);
    sh.getRange(2, COL.STATUS, last - 1, 1).setFontColors(colors);
  }
  bumpVersion_();   // 상태 칸이 바뀌었으니 화면용 보관본도 새로
}

function revalidateAll() {
  requireEditor_();
  bumpVersion_();
  validateAll_();
  refreshOverview();
  if (SpreadsheetApp.getActive().getSheetByName(SH.H)) refreshHours();
  SpreadsheetApp.getActive().toast('변동 상태를 다시 확인했어요.', '시간표 관리', 4);
}

/* ======================= 변동 정리하기 ======================= */
/**
 * 같은 칸들을 여러 번 교체한 줄들을 "최종 결과"만 남는 가장 적은 교체 줄로 바꿈.
 * - 서로 칸이 이어진 교체 줄끼리 한 묶음. 묶음 안이 모두 교체이고, 날짜가 모두 오늘 이후일 때만 정리.
 * - 보강·합반이 섞인 묶음, ⚠ 줄, 지난 날짜는 그대로 둠.
 * - 정리 뒤 계산 결과가 정리 전과 하나라도 다르면 아무것도 바꾸지 않음.
 * 반환: { groups:[{rows:[행], newRows:[event], text}], ok:bool }
 */
function compactPlan_(events, base, today) {
  var exp = expandEvents_(events, base);
  var par = {};
  function f(x) { while (par[x] !== x) { par[x] = par[par[x]]; x = par[x]; } return x; }
  function u(a, b) { if (!(a in par)) par[a] = a; if (!(b in par)) par[b] = b; par[f(a)] = f(b); }
  function sk(cls, d, p) { return cls + '|' + d + '|' + p; }
  var evs = events.filter(function (e) { return !exp.err[e.row]; }).sort(function (a, b) { return a.row - b.row; });
  var slotsOf = {};
  evs.forEach(function (e) {
    var l = [sk(e.cls, e.date, e.period)];
    if (e.type === '교체') l.push(sk(e.cls2 || e.cls, e.date2, e.period2));
    else if (e.type === '합반' && e.cls2) l.push(sk(e.cls2, e.date, e.period));
    slotsOf[e.row] = l;
    l.forEach(function (k) { u(l[0], k); });
  });
  var comp = {};
  evs.forEach(function (e) { var r = f(slotsOf[e.row][0]); (comp[r] = comp[r] || []).push(e); });
  var groups = [];
  Object.keys(comp).forEach(function (r) {
    var list = comp[r];
    if (list.length < 2) return;
    if (list.some(function (e) { return e.type !== '교체' || e.date < today || (e.date2 && e.date2 < today); })) return;
    // 칸마다 지금 어느 칸의 원래 수업이 와 있는지 따라가기
    var cur = {};
    function g(k) { return k in cur ? cur[k] : k; }
    list.forEach(function (e) {
      var a = slotsOf[e.row][0], b = slotsOf[e.row][1], t = g(a);
      cur[a] = g(b); cur[b] = t;
    });
    var seen = {}, swaps = [];
    Object.keys(cur).sort().forEach(function (s0) {
      if (seen[s0] || g(s0) === s0) return;
      var cyc = [s0]; seen[s0] = 1;
      var x = g(s0);
      while (x !== s0 && !seen[x]) { cyc.push(x); seen[x] = 1; x = g(x); }
      for (var i = 0; i + 1 < cyc.length; i++) swaps.push([cyc[i], cyc[i + 1]]);
    });
    if (swaps.length >= list.length) return;   // 줄 수가 줄지 않으면 그대로
    var memo = [], ack = [], neis = list.every(function (e) { return e.neis; });
    list.forEach(function (e) {
      if (e.memo && memo.indexOf(e.memo) < 0) memo.push(e.memo);
      String(e.ack || '').split(/\s*,\s*/).forEach(function (x) { if (x && ack.indexOf(x) < 0) ack.push(x); });
    });
    var newRows = swaps.map(function (pr) {
      var a = pr[0].split('|'), b = pr[1].split('|');
      if (b[1] < a[1] || (b[1] === a[1] && Number(b[2]) < Number(a[2]))) { var t = a; a = b; b = t; }
      return { type: '교체', cls: a[0], date: a[1], period: Number(a[2]), date2: b[1], period2: Number(b[2]), cls2: b[0] !== a[0] ? b[0] : '',
               teacher: '', memo: memo.join(', '), neis: neis, ack: ack.join(', ') };
    });
    groups.push({ rows: list.map(function (e) { return e.row; }), first: list[0].row, newRows: newRows });
  });
  // 검사: 정리한 결과로 다시 계산해도 같은지
  var drop = {};
  groups.forEach(function (gp) { gp.rows.forEach(function (r) { drop[r] = 1; }); });
  var after = [], seq = 0;
  events.slice().sort(function (a, b) { return a.row - b.row; }).forEach(function (e) {
    var gp = groups.filter(function (x) { return x.first === e.row; })[0];
    if (gp) gp.newRows.forEach(function (n) { after.push(Object.assign({}, n, { row: e.row + (seq++) / 1000, status: '', notify: '' })); });
    else if (!drop[e.row]) after.push(e);
  });
  function sig(at) { return at.map(function (a) { return [a.date, a.period, a.cls, a.from, a.to, a.subject, a.type].join('|'); }).sort().join('\n'); }
  var ok = sig(exp.atomics) === sig(expandEvents_(after, base).atomics);
  return { groups: groups, ok: ok };
}

function compactChanges() {
  requireEditor_();
  var ui = SpreadsheetApp.getUi();
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    var events = readEventsSheet_(), base = readBase_();
    var plan = compactPlan_(events, base, today);
    if (!plan.groups.length) { ui.alert('정리할 변동이 없어요.\n\n(오늘 이후 날짜에서, 같은 칸을 여러 번 교체한 줄만 정리해요. 보강·합반이 섞인 줄과 ⚠ 줄은 그대로 둬요.)'); return; }
    if (!plan.ok) { ui.alert('정리하면 결과가 달라지는 줄이 있어서 정리하지 않았어요. 변동 탭은 그대로예요.'); return; }
    var before = 0, after = 0, lines = [];
    plan.groups.forEach(function (g) {
      before += g.rows.length; after += g.newRows.length;
      lines.push('· ' + g.rows.join(', ') + '행 (' + g.rows.length + '줄) → ' + (g.newRows.length ? g.newRows.length + '줄' : '변동 없음 (원래대로)'));
    });
    var msg = '오늘 이후 변동 중 여러 번 바꾼 교체를 최종 결과만 남게 정리해요.\n\n' + lines.join('\n') +
              '\n\n모두 ' + before + '줄 → ' + after + '줄\n선생님들 화면의 최종 시간표는 바뀌지 않아요.\n정리 전 변동 탭은 숨김 탭 "변동 정리 전 백업"에 남겨 둬요.\n\n정리할까요?';
    if (ui.alert('변동 정리하기', msg, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SH.C);
    var old = ss.getSheetByName('변동 정리 전 백업');
    if (old) ss.deleteSheet(old);
    sh.copyTo(ss).setName('변동 정리 전 백업').hideSheet();

    var width = C_HEAD.length, last = sh.getLastRow();
    var vals = sh.getRange(2, 1, last - 1, width).getValues();
    var drop = {}, firstOf = {};
    plan.groups.forEach(function (g) { g.rows.forEach(function (r) { drop[r] = 1; }); firstOf[g.first] = g; });
    var out = [];
    for (var i = 0; i < vals.length; i++) {
      var row = i + 2;
      if (firstOf[row]) {
        firstOf[row].newRows.forEach(function (n) {
          var v = []; for (var c = 0; c < width; c++) v.push('');
          v[COL.TYPE - 1] = n.type; v[COL.CLS - 1] = n.cls; v[COL.DATE - 1] = ymdToLocalDate_(n.date); v[COL.PERIOD - 1] = n.period;
          v[COL.DATE2 - 1] = ymdToLocalDate_(n.date2); v[COL.PERIOD2 - 1] = n.period2; v[COL.CLS2 - 1] = n.cls2; v[COL.MEMO - 1] = n.memo;
          v[COL.NOTIFY - 1] = '정리됨'; v[COL.NEIS - 1] = n.neis; v[COL.ACK - 1] = n.ack;
          out.push(v);
        });
      } else if (!drop[row]) out.push(vals[i]);
    }
    sh.getRange(2, 1, vals.length, width).clearContent();
    if (out.length) {
      sh.getRange(2, COL.CLS, out.length, 1).setNumberFormat('@');
      sh.getRange(2, COL.CLS2, out.length, 1).setNumberFormat('@');
      sh.getRange(2, 1, out.length, width).setValues(out);
      sh.getRange(2, COL.DATE, out.length, 1).setNumberFormat('yyyy-mm-dd (ddd)');
      sh.getRange(2, COL.DATE2, out.length, 1).setNumberFormat('yyyy-mm-dd (ddd)');
    }
    var neisRule = sh.getRange(2, COL.NEIS).getDataValidation();
    if (neisRule) sh.getRange(2, COL.NEIS, vals.length, 1).setDataValidation(neisRule);
    bumpVersion_();
    validateAll_();
    try { refreshOverview(); if (ss.getSheetByName(SH.H)) refreshHours(); } catch (e) { }
    ss.toast(before + '줄을 ' + after + '줄로 정리했어요.', '시간표 관리', 6);
  } finally {
    lock.releaseLock();
  }
}

/* ======================= 보강 집계 · 추천 ======================= */
/** 선생님별 보강·합반·교체·빠짐 횟수 (칸별 최종 결과 기준, ⚠ 줄 제외). from·to는 'yyyy-MM-dd' (비우면 제한 없음) */
function coverCounts_(changes, from, to) {
  var c = {};
  function g(n) { return c[n] || (c[n] = { cover: 0, merge: 0, swap: 0, out: 0 }); }
  changes.forEach(function (x) {
    if (String(x.status || '').charAt(0) === '⚠') return;
    if ((from && x.date < from) || (to && x.date > to)) return;
    if (x.type === '보강' && x.to) { g(x.to).cover++; if (x.from) g(x.from).out++; }
    else if (x.type === '합반' && x.to) { g(x.to).merge++; if (x.from) g(x.from).out++; }
    else if (x.type === '교체' && x.to) g(x.to).swap++;
  });
  return c;
}
/** 보강 후보 정렬용 정보: 이번 달·학기 보강+합반 수, 관리자 여부, 이 반을 가르치는지 */
function coverInfo_(changes, base, date, cls) {
  var s = readSettings_(), month = date.slice(0, 7);
  var m = coverCounts_(changes, month + '-01', month + '-31'), all = coverCounts_(changes, '', '');
  var knows = {};
  if (cls) base.forEach(function (b) { if (b.cls === cls) knows[b.name] = 1; });
  return {
    month: function (n) { var x = m[n]; return x ? x.cover + x.merge : 0; },
    term: function (n) { var x = all[n]; return x ? x.cover + x.merge : 0; },
    admin: function (t) { return isAdminTeacher_(t, s); },
    knows: function (n) { return !!knows[n]; }
  };
}
/** 추천 순서: 관리자는 맨 뒤 → 이번 달 적은 순 → 학기 누계 적은 순 → 그날 수업 적은 순 → 이 반 수업/같은 과목 먼저 */
function coverSort_(a, b) {
  return ((a.admin ? 1 : 0) - (b.admin ? 1 : 0)) || (a.month - b.month) || (a.term - b.term) || (a.load - b.load) ||
         ((b.knows ? 1 : 0) - (a.knows ? 1 : 0)) || ((b.same ? 1 : 0) - (a.same ? 1 : 0)) || (a.name < b.name ? -1 : 1);
}
function markRec_(list) { var k = 0; list.forEach(function (x) { if (!x.admin && k < 3) { x.rec = true; k++; } }); return list; }

/** 집계 창 */
function openCoverStats() {
  requireEditor_();
  var html = HtmlService.createHtmlOutput(coverHtml_()).setWidth(960).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, '보강·교체 횟수 집계');
}
/** 기간별 선생님별 집계 + 상세 목록. onlyPast면 오늘까지(이미 한 수업)만 */
function adminCoverStats(from, to, onlyPast) {
  requireEditor_();
  var ok = /^\d{4}-\d{2}-\d{2}$/;
  from = ok.test(String(from || '')) ? from : '';
  to = ok.test(String(to || '')) ? to : '';
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  if (onlyPast && (!to || to > today)) to = today;
  var s = readSettings_(), teachers = readTeachers_(), changes = readChanges_(), base = readBase_();
  var cnt = coverCounts_(changes, from, to), rows = [], seen = {};
  var subjOf = {};
  base.forEach(function (b) { var k = b.cls + '|' + b.dow + '|' + b.period; if (!subjOf[k]) subjOf[k] = b.subject; });
  function list(name) {
    var l = [];
    changes.forEach(function (x) {
      if (String(x.status || '').charAt(0) === '⚠') return;
      if ((from && x.date < from) || (to && x.date > to)) return;
      var role = '';
      if (x.to === name && (x.type === '보강' || x.type === '합반' || x.type === '교체')) role = x.type === '교체' ? 'swap' : 'in';
      else if (x.from === name && (x.type === '보강' || x.type === '합반')) role = 'out';
      if (!role) return;
      l.push({ date: x.date, dow: dowOf(x.date), p: x.period, cls: x.cls, type: x.type, role: role,
               subject: x.subject || subjOf[x.cls + '|' + dowOf(x.date) + '|' + x.period] || '',
               other: role === 'out' ? x.to : x.from, memo: x.memo || '' });
    });
    l.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.p - b.p; });
    return l;
  }
  teachers.forEach(function (t) {
    if (seen[t.name]) return; seen[t.name] = 1;
    var c = cnt[t.name] || { cover: 0, merge: 0, swap: 0, out: 0 };
    rows.push({ name: t.name, subject: t.subject, admin: isAdminTeacher_(t, s), cover: c.cover, merge: c.merge, swap: c.swap, out: c.out, list: list(t.name) });
  });
  Object.keys(cnt).forEach(function (n) { if (!seen[n]) { var c = cnt[n]; rows.push({ name: n, subject: '', admin: false, cover: c.cover, merge: c.merge, swap: c.swap, out: c.out, list: list(n) }); } });
  var dates = changes.map(function (x) { return x.date; }).sort();
  var tot = { cover: 0, merge: 0, swap: 0, out: 0 };
  rows.forEach(function (r) { tot.cover += r.cover; tot.merge += r.merge; tot.swap += r.swap; tot.out += r.out; });
  return { from: from || dates[0] || '', to: to || dates[dates.length - 1] || '', today: today, school: String(s['학교 이름'] || ''), rows: rows, total: tot };
}
/** 집계를 파일로: xlsx | pdf | sheet (선생님별 탭 + 목록 탭) */
function adminCoverFile(from, to, onlyPast, fmt) {
  requireEditor_();
  var d = adminCoverStats(from, to, onlyPast);
  var title = '보강 교체 집계 ' + d.from + '~' + d.to;
  var tmp = SpreadsheetApp.create(title), sh = tmp.getSheets()[0];
  sh.setName('선생님별');
  var head = ['선생님', '과목', '보강', '합반', '보강+합반', '교체(옮긴 수업)', '빠짐(내 수업에 보강)'];
  var rows = d.rows.filter(function (r) { return r.cover + r.merge + r.swap + r.out > 0; })
    .sort(function (a, b) { return (b.cover + b.merge) - (a.cover + a.merge) || b.swap - a.swap || (a.name < b.name ? -1 : 1); });
  var vals = rows.map(function (r) { return [r.name, r.subject, r.cover, r.merge, r.cover + r.merge, r.swap, r.out]; });
  sh.getRange(1, 1).setValue(d.school + ' 보강·교체 집계 (' + d.from + ' ~ ' + d.to + ')').setFontWeight('bold').setFontSize(13);
  sh.getRange(2, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1A1C1E').setFontColor('#FFFFFF').setHorizontalAlignment('center');
  if (vals.length) {
    sh.getRange(3, 1, vals.length, head.length).setValues(vals).setBorder(true, true, true, true, true, true, '#BBBBBB', SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(3, 3, vals.length, 5).setHorizontalAlignment('center').setNumberFormat('0');
    sh.getRange(3 + vals.length, 1, 1, head.length).setValues([['합계', '', d.total.cover, d.total.merge, d.total.cover + d.total.merge, d.total.swap, d.total.out]])
      .setFontWeight('bold').setBackground('#F1F1EE').setHorizontalAlignment('center');
  }
  [90, 110, 60, 60, 80, 110, 140].forEach(function (px, i) { sh.setColumnWidth(i + 1, px); });
  sh.setFrozenRows(2);
  var sh2 = tmp.insertSheet('목록');
  var head2 = ['날짜', '요일', '교시', '반', '과목', '유형', '원래 선생님', '들어간 선생님', '메모'];
  var seen = {}, all = [];
  d.rows.forEach(function (r) { r.list.forEach(function (x) {
    if (x.role === 'out') return;
    var k = x.date + '|' + x.p + '|' + x.cls; if (seen[k]) return; seen[k] = 1;
    all.push([x.date, x.dow, x.p, x.cls, x.subject, x.type, x.other || '', r.name, x.memo]);
  }); });
  all.sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a[2] - b[2]; });
  sh2.getRange(1, 1, 1, head2.length).setValues([head2]).setFontWeight('bold').setBackground('#1A1C1E').setFontColor('#FFFFFF');
  if (all.length) sh2.getRange(2, 1, all.length, head2.length).setNumberFormat('@').setValues(all.map(function (v) { return v.map(String); }));
  [90, 40, 40, 60, 130, 50, 90, 90, 140].forEach(function (px, i) { sh2.setColumnWidth(i + 1, px); });
  sh2.setFrozenRows(1);
  SpreadsheetApp.flush();
  var id = tmp.getId(), file = DriveApp.getFileById(id);
  if (fmt === 'sheet') {
    var folders = DriveApp.getFoldersByName('시간표 내보내기'), folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('시간표 내보내기');
    file.moveTo(folder);
    return { url: tmp.getUrl(), name: title };
  }
  var url = 'https://docs.google.com/spreadsheets/d/' + id + '/export?' + (fmt === 'pdf'
    ? 'format=pdf&size=A4&portrait=true&fitw=true&gridlines=false&sheetnames=true&printtitle=false&pagenumbers=true&top_margin=0.5&bottom_margin=0.5&left_margin=0.5&right_margin=0.5'
    : 'format=xlsx');
  try {
    var blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob();
    return { name: 'cover-stats_' + d.from + '_' + d.to + (fmt === 'pdf' ? '.pdf' : '.xlsx'),
             mime: fmt === 'pdf' ? 'application/pdf' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
             b64: Utilities.base64Encode(blob.getBytes()) };
  } finally {
    try { file.setTrashed(true); } catch (e) { }
  }
}

function coverHtml_() {
  return String.raw`<!doctype html><html lang="ko"><head><meta charset="utf-8">
<style>
:root{--bg:#F6F6F3;--surface:#FFFFFF;--line:#E2E2DD;--line-soft:#EDEDE8;--fg:#1A1C1E;--muted:#5F6368;--faint:#8A8F94;--accent:#E8590C;--chg-bg:#FFF1E7;--chg-fg:#9A3412;--ok-bg:#E6F4EA;--ok-fg:#14532D;--bad-bg:#FBE4E6;--bad-fg:#9F1239;--sw:#1E3A8A;--sw-bg:#E6EEFF}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:"Noto Sans KR","Malgun Gothic",system-ui,sans-serif;font-size:14px}
button,select,input{font-family:inherit;font-size:14px;color:inherit}
.wrap{display:flex;flex-direction:column;gap:10px;padding:12px;height:100vh}
.top{display:flex;flex-wrap:wrap;gap:8px;align-items:center;background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:10px 12px}
.btn,select,input{min-height:36px;border:1px solid var(--line);border-radius:9px;background:var(--surface);padding:0 12px}
.btn{cursor:pointer}.btn.primary{background:var(--fg);color:var(--bg);border-color:var(--fg);font-weight:700}.btn:disabled{opacity:.5}
.sp{flex:1}.chips{display:flex;gap:6px;flex-wrap:wrap}.chip{border-radius:99px;padding:4px 10px;font-size:13px;background:var(--line-soft)}.chip b{font-size:15px}
.chip.cv{background:var(--chg-bg);color:var(--chg-fg)}.chip.sw{background:var(--sw-bg);color:var(--sw)}
.box{flex:1;overflow:auto;background:var(--surface);border:1px solid var(--line);border-radius:12px}
table{border-collapse:collapse;width:100%}th{position:sticky;top:0;background:var(--fg);color:var(--bg);font-size:12.5px;font-weight:700;padding:8px 6px;text-align:center;cursor:pointer;white-space:nowrap}
th.l{text-align:left}td{padding:7px 6px;border-bottom:1px solid var(--line-soft);text-align:center}td.l{text-align:left}
tr.r{cursor:pointer}tr.r:hover td{background:#FAFAF7}tr.zero td{color:var(--faint)}tr.adm td.l b::after{content:" 관리자";font-size:11px;color:var(--faint);font-weight:400}
.n{font-weight:800;font-size:15px}.n.cv{color:var(--chg-fg)}.n.sw{color:var(--sw)}
.bar{display:flex;align-items:center;gap:6px}.bar i{display:block;height:10px;border-radius:5px;background:var(--accent);min-width:2px}
tr.dt td{background:#FBFAF6;text-align:left;padding:6px 14px 10px}
.it{display:grid;grid-template-columns:120px 90px 110px 1fr;gap:4px 10px;font-size:13px;padding:2px 0}.it .t{font-weight:700}.it.in .t{color:var(--chg-fg)}.it.swap .t{color:var(--sw)}.it.out .t{color:var(--muted)}
.msg{border-radius:10px;padding:9px 12px}.msg.ok{background:var(--ok-bg);color:var(--ok-fg)}.msg.bad{background:var(--bad-bg);color:var(--bad-fg)}
.hint{color:var(--muted);font-size:12.5px}
</style></head><body><div class="wrap">
<div class="top">
 <select id="rng" onchange="rng()"><option value="m0">이번 달</option><option value="m1">지난 달</option><option value="all">이번 학기 전체</option><option value="custom">직접 고르기</option></select>
 <input type="date" id="f" onchange="load()" style="display:none"><span id="tilde" style="display:none">~</span><input type="date" id="t" onchange="load()" style="display:none">
 <label style="white-space:nowrap"><input type="checkbox" id="past" onchange="load()"> 오늘까지만 (이미 한 수업)</label>
 <span class="sp"></span>
 <button class="btn primary" onclick="file('xlsx')">엑셀로 받기</button><button class="btn" onclick="file('pdf')">PDF</button><button class="btn" onclick="csv()">CSV</button><button class="btn" onclick="file('sheet')">구글 시트로 저장</button>
</div>
<div class="top" style="padding:8px 12px"><div class="chips" id="chips"></div><span class="sp"></span><span class="hint">줄을 누르면 날짜별 목록이 열려요 · 제목을 누르면 정렬돼요</span></div>
<div id="msg"></div>
<div class="box" id="box"><p style="padding:30px;text-align:center;color:var(--muted)">불러오는 중이에요…</p></div>
</div>
<script>
var D=null,SORT='sum',OPEN={};
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function md(y){return y?(+y.slice(5,7))+'/'+(+y.slice(8)):'';}
function ymd(d){return d.getFullYear()+'-'+('0'+(d.getMonth()+1)).slice(-2)+'-'+('0'+d.getDate()).slice(-2);}
function msg(k,h){document.getElementById('msg').innerHTML=h?'<div class="msg '+k+'">'+h+'</div>':'';}
function range(){var v=document.getElementById('rng').value,n=new Date();
 if(v==='m0')return [ymd(new Date(n.getFullYear(),n.getMonth(),1)),ymd(new Date(n.getFullYear(),n.getMonth()+1,0))];
 if(v==='m1')return [ymd(new Date(n.getFullYear(),n.getMonth()-1,1)),ymd(new Date(n.getFullYear(),n.getMonth(),0))];
 if(v==='all')return ['',''];
 return [document.getElementById('f').value,document.getElementById('t').value];}
function rng(){var c=document.getElementById('rng').value==='custom';['f','tilde','t'].forEach(function(i){document.getElementById(i).style.display=c?'':'none';});
 if(c&&!document.getElementById('f').value){var r=[ymd(new Date(new Date().getFullYear(),new Date().getMonth(),1)),ymd(new Date())];document.getElementById('f').value=r[0];document.getElementById('t').value=r[1];}load();}
function load(){var r=range();document.getElementById('box').innerHTML='<p style="padding:30px;text-align:center;color:var(--muted)">불러오는 중이에요…</p>';
 google.script.run.withSuccessHandler(function(d){D=d;OPEN={};draw();}).withFailureHandler(function(e){msg('bad',esc(e.message));}).adminCoverStats(r[0],r[1],document.getElementById('past').checked);}
function sorted(){var r=D.rows.slice();var f={sum:function(x){return -(x.cover+x.merge);},cover:function(x){return -x.cover;},merge:function(x){return -x.merge;},swap:function(x){return -x.swap;},out:function(x){return -x.out;},name:function(){return 0;}}[SORT];
 r.sort(function(a,b){return (f(a)-f(b))||(SORT!=='name'&&((a.admin?1:0)-(b.admin?1:0)))||(a.name<b.name?-1:1);});return r;}
function setSort(k){SORT=k;draw();}
function draw(){var t=D.total,max=1;D.rows.forEach(function(r){max=Math.max(max,r.cover+r.merge);});
 document.getElementById('chips').innerHTML='<span class="chip">'+(D.from?md(D.from)+' ~ '+md(D.to):'기록 없음')+'</span><span class="chip cv">보강 <b>'+t.cover+'</b></span><span class="chip cv">합반 <b>'+t.merge+'</b></span><span class="chip sw">교체 <b>'+t.swap+'</b></span><span class="chip">맡은 선생님 <b>'+D.rows.filter(function(r){return r.cover+r.merge>0;}).length+'</b>명</span>';
 var h='<table><tr><th style="width:44px">#</th><th class="l" onclick="setSort(\'name\')">선생님</th><th class="l">과목</th><th onclick="setSort(\'cover\')">보강</th><th onclick="setSort(\'merge\')">합반</th><th onclick="setSort(\'sum\')" style="width:220px">보강+합반 ▾</th><th onclick="setSort(\'swap\')">교체</th><th onclick="setSort(\'out\')">빠짐</th></tr>';
 sorted().forEach(function(r,i){var s=r.cover+r.merge,z=!(s+r.swap+r.out);
  h+='<tr class="r'+(z?' zero':'')+(r.admin?' adm':'')+'" onclick="tog(\''+esc(r.name)+'\')"><td>'+(i+1)+'</td><td class="l"><b>'+esc(r.name)+'</b></td><td class="l">'+esc(r.subject)+'</td><td><span class="n cv">'+(r.cover||'')+'</span></td><td><span class="n cv">'+(r.merge||'')+'</span></td>'+
   '<td><div class="bar"><i style="width:'+Math.round(s*150/max)+'px'+(s?'':';background:var(--line)')+'"></i><span class="n">'+s+'</span></div></td><td><span class="n sw">'+(r.swap||'')+'</span></td><td>'+(r.out||'')+'</td></tr>';
  if(OPEN[r.name]){h+='<tr class="dt"><td></td><td colspan="7">'+(r.list.length?r.list.map(function(x){
   var t=x.role==='in'?x.type+' 들어감':x.role==='swap'?'교체':'빠짐',o=x.role==='out'?(x.other?'→ '+x.other+' 선생님이 '+x.type:''):(x.other?'← '+x.other+' 선생님 수업':'');
   return '<div class="it '+x.role+'"><span>'+md(x.date)+'('+x.dow+') '+x.p+'교시</span><span class="t">'+t+'</span><span>'+esc(x.cls)+'</span><span>'+esc(x.subject)+' '+esc(o)+(x.memo?' · '+esc(x.memo):'')+'</span></div>';}).join(''):'<span class="hint">이 기간에는 기록이 없어요.</span>')+'</td></tr>';}
 });
 document.getElementById('box').innerHTML=h+'</table>';}
function tog(n){OPEN[n]=!OPEN[n];draw();}
function save(name,mime,b64){var bin=atob(b64),a=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)a[i]=bin.charCodeAt(i);
 var url=URL.createObjectURL(new Blob([a],{type:mime}));var l=document.createElement('a');l.href=url;l.download=name;document.body.appendChild(l);l.click();setTimeout(function(){URL.revokeObjectURL(url);l.remove();},2000);}
function file(fmt){if(!D)return;var r=range();msg('',fmt==='sheet'?'구글 시트로 저장하는 중이에요…':'파일을 만드는 중이에요… (5~10초)');
 google.script.run.withSuccessHandler(function(x){if(x.url){msg('ok','드라이브 "시간표 내보내기" 폴더에 저장했어요. <a href="'+x.url+'" target="_blank">열기</a>');return;}
  save(x.name,x.mime,x.b64);msg('ok','"'+esc(x.name)+'" 파일을 받았어요. 다운로드 폴더를 확인해 주세요.');})
 .withFailureHandler(function(e){msg('bad','파일을 만들지 못했어요: '+esc(e.message)+'<br>[CSV]나 [구글 시트로 저장]을 써 주세요.');}).adminCoverFile(r[0],r[1],document.getElementById('past').checked,fmt);}
function csv(){if(!D)return;var head=['선생님','과목','보강','합반','보강+합반','교체(옮긴 수업)','빠짐(내 수업에 보강)'];
 var lines=[head].concat(sorted().map(function(r){return [r.name,r.subject,r.cover,r.merge,r.cover+r.merge,r.swap,r.out];}))
  .map(function(r){return r.map(function(v){v=String(v==null?'':v);return /[",\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v;}).join(',');}).join('\r\n');
 var b64=btoa(unescape(encodeURIComponent('﻿'+lines)));save('cover-stats_'+(D.from||'all')+'_'+(D.to||'')+'.csv','text/csv;charset=utf-8',b64);msg('ok','CSV 파일을 받았어요. 엑셀에서 바로 열려요.');}
load();
</script></body></html>`;
}

/* ======================= 나이스 입력 도우미 ======================= */
function openNeisHelper() {
  requireEditor_();
  var html = HtmlService.createHtmlOutput(neisHtml_()).setWidth(900).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, '나이스 입력 도우미');
}
/** from~to(월~금) 범위의 변동을 날짜 → 반 카드로. 카드마다 그 반 그 날 1~N교시 전체(바뀐 교시 표시) */
function adminNeis(fromYmd, toYmd) {
  requireEditor_();
  var ok = /^\d{4}-\d{2}-\d{2}$/;
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var from = ok.test(String(fromYmd || '')) ? mondayOf(fromYmd) : mondayOf(today);
  var to = ok.test(String(toYmd || '')) ? toYmd : addDays(from, 4);
  var base = readBase_(), periods = Number(readSettings_()['하루 교시 수']) || 7;
  var cards = [], seen = {};
  for (var d = from; d <= to; d = addDays(d, 7)) {
    var w = weeklyRows_(d);
    w.rows.forEach(function (r) {
      if (r.date < from || r.date > to) return;
      var k = r.date + '|' + r.cls, c = seen[k];
      if (!c) {
        c = seen[k] = { date: r.date, dow: r.dow, cls: r.cls, cells: [], evRows: [], neis: true };
        var dow = r.dow;
        for (var p = 1; p <= periods; p++) {
          var bs = base.filter(function (b) { return b.dow === dow && b.period === p && b.cls === r.cls; });
          c.cells.push({ p: p, s: bs.map(function (b) { return b.subject; }).join(', '), t: bs.map(function (b) { return b.name; }).join(', '), chg: false });
        }
        cards.push(c);
      }
      var cell = c.cells[r.p - 1];
      if (!cell) { cell = { p: r.p, s: '', t: '', chg: false }; c.cells[r.p - 1] = cell; }
      cell.chg = true; cell.was = r.was; cell.wasT = r.wasT; cell.now = r.now; cell.nowT = r.nowT; cell.type = r.type; cell.memo = r.memo; cell.evRow = r.evRow; cell.neis = !!r.neis; cell.pair = r.pair || ''; cell.via = r.via || [];
      if (r.evRow && c.evRows.indexOf(r.evRow) < 0) c.evRows.push(r.evRow);
      if (!r.neis) c.neis = false;
    });
  }
  cards.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : clsSort_(a.cls, b.cls); });
  return { from: from, to: to, today: today, school: String(readSettings_()['학교 이름'] || ''), cards: cards };
}
/** 카드(반·날짜)의 변동 줄 전부를 나이스 반영 체크/해제 */
function adminNeisDone(evRows, checked) {
  requireEditor_();
  var c = SpreadsheetApp.getActive().getSheetByName(SH.C);
  if (!c) throw new Error('변동 탭이 없어요.');
  var last = c.getLastRow();
  (evRows || []).forEach(function (r) { r = Number(r); if (r >= 2 && r <= last) c.getRange(r, COL.NEIS).setValue(!!checked); });
  bumpVersion_();
  return { ok: true };
}
function neisHtml_() {
  return String.raw`<!doctype html><html lang="ko"><head><meta charset="utf-8">
<style>
:root{--bg:#F6F6F3;--surface:#FFFFFF;--line:#E2E2DD;--line-soft:#EDEDE8;--fg:#1A1C1E;--muted:#5F6368;--faint:#8A8F94;--accent:#E8590C;--chg-bg:#FFF1E7;--chg-fg:#9A3412;--ok-bg:#E6F4EA;--ok-fg:#14532D;--bad-bg:#FBE4E6;--bad-fg:#9F1239;--cur:#2563EB}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:"Noto Sans KR","Malgun Gothic",system-ui,sans-serif;font-size:14px}
button,select,input{font-family:inherit;font-size:14px;color:inherit}
.wrap{display:flex;flex-direction:column;gap:10px;padding:12px;height:100vh}
.top{display:flex;flex-wrap:wrap;gap:8px;align-items:center;background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:10px 12px}
.btn,select,input{min-height:36px;border:1px solid var(--line);border-radius:9px;background:var(--surface);padding:0 12px;cursor:pointer}
.btn.primary{background:var(--fg);color:var(--bg);border-color:var(--fg);font-weight:700}.btn.go{background:var(--accent);border-color:var(--accent);color:#fff;font-weight:700}
.sp{flex:1}.sum{color:var(--muted);font-size:13px}.sum b{color:var(--fg)}
.bar{height:6px;background:var(--line-soft);border-radius:3px;overflow:hidden;width:100%}.bar i{display:block;height:100%;background:var(--ok-fg)}
.box{flex:1;overflow:auto;padding:2px 2px 40px}
.day{position:sticky;top:0;background:var(--bg);padding:8px 4px 6px;font-weight:800;font-size:15px;z-index:1;border-bottom:1px solid var(--line)}
.card{background:var(--surface);border:1.5px solid var(--line);border-radius:12px;padding:10px 12px;margin:8px 0}
.card.cur{border-color:var(--cur);box-shadow:0 0 0 3px #DBEAFE}.card.done{opacity:.55}
.hd{display:flex;align-items:center;gap:10px;margin-bottom:8px}.hd .cls{font-size:18px;font-weight:800}.hd .n{font-size:12.5px;color:var(--muted)}
.row{display:grid;grid-template-columns:repeat(var(--n,7),1fr);gap:5px}
.cell{border:1px solid var(--line-soft);border-radius:8px;padding:6px 7px;min-height:56px;font-size:12.5px;color:var(--muted);line-height:1.35}
.cell .p{font-weight:700;color:var(--faint);font-size:11.5px}.cell.chg{background:var(--chg-bg);border:1.5px solid var(--accent);color:var(--fg)}
.cell.chg .was{text-decoration:line-through;color:var(--muted);margin:2px 0}.cell.chg .now{font-weight:800;color:var(--chg-fg);font-size:13.5px}
.cell .tag{display:inline-block;font-size:10.5px;font-weight:700;color:#fff;background:var(--accent);border-radius:5px;padding:1px 5px;margin-left:3px;vertical-align:1px}
.cell .memo{color:var(--muted);font-size:11.5px}.cell .pair{color:#1E3A8A;font-weight:700;font-size:12px;margin-top:2px}
.ft{display:flex;gap:8px;align-items:center;margin-top:8px}.ft .ok{color:var(--ok-fg);font-weight:700;font-size:13px}
.empty{padding:40px;text-align:center;color:var(--muted)}
kbd{border:1px solid var(--line);border-bottom-width:2px;border-radius:5px;padding:0 5px;font-size:12px;background:var(--surface)}
</style></head><body><div class="wrap">
<div class="top">
 <select id="range" onchange="load()"><option value="this">이번 주</option><option value="next">다음 주</option><option value="prev">지난 주</option><option value="two">이번 주 + 다음 주</option></select>
 <label><input type="checkbox" id="todo" checked onchange="draw()"> 안 넣은 것만 보기</label>
 <span class="sp"></span><span class="sum" id="sum"></span>
 <button class="btn" onclick="load()">새로고침</button>
</div>
<div class="bar"><i id="bar" style="width:0"></i></div>
<div class="sum">나이스에서 그 날·그 반 시간표 변경 화면을 열고, 파란 테두리 카드의 주황 칸을 그대로 넣은 뒤 <b>[나이스에 넣었어요]</b> (또는 <kbd>Enter</kbd>) 를 누르면 다음 카드로 넘어가요.</div>
<div class="box" id="box"><div class="empty">불러오는 중이에요…</div></div>
</div>
<script>
var D=null,CUR='';
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function md(y){return (+y.slice(5,7))+'/'+(+y.slice(8));}
function addDays(ymd,n){var p=ymd.split('-');return new Date(Date.UTC(+p[0],+p[1]-1,+p[2]+n)).toISOString().slice(0,10);}
function run(fn,args,ok){var r=google.script.run.withSuccessHandler(ok).withFailureHandler(function(e){alert(e.message||e);});r[fn].apply(r,args);}
function range(){var t=new Date(),y=t.getFullYear()+'-'+('0'+(t.getMonth()+1)).slice(-2)+'-'+('0'+t.getDate()).slice(-2);var v=document.getElementById('range').value;
 var mon=(function(d){var w=new Date(d+'T00:00:00Z').getUTCDay();return addDays(d,w===0?1:w===6?2:1-w);})(y);
 if(v==='next')mon=addDays(mon,7);if(v==='prev')mon=addDays(mon,-7);return [mon,addDays(mon,v==='two'?11:4)];}
function load(){var r=range();document.getElementById('box').innerHTML='<div class="empty">불러오는 중이에요…</div>';run('adminNeis',[r[0],r[1]],function(d){D=d;CUR='';draw();});}
function key(c){return c.date+'|'+c.cls;}
function draw(){
 var todo=document.getElementById('todo').checked,all=D.cards,done=all.filter(function(c){return c.neis;}).length;
 document.getElementById('sum').innerHTML=md(D.from)+'~'+md(D.to)+' · 반·날짜 <b>'+all.length+'</b>건 중 넣음 <b>'+done+'</b> · 남음 <b>'+(all.length-done)+'</b>';
 document.getElementById('bar').style.width=(all.length?Math.round(done*100/all.length):0)+'%';
 var list=todo?all.filter(function(c){return !c.neis;}):all;
 if(!CUR||!list.some(function(c){return key(c)===CUR&&!c.neis;})){var f=list.filter(function(c){return !c.neis;})[0];CUR=f?key(f):'';}
 if(!list.length){document.getElementById('box').innerHTML='<div class="empty">'+(all.length?'이 기간 변동은 모두 나이스에 넣었어요. 🎉':'이 기간에는 변동이 없어요.')+'</div>';return;}
 var h='',day='';
 list.forEach(function(c){
  if(c.date!==day){day=c.date;h+='<div class="day">'+md(c.date)+' ('+c.dow+')'+(c.date===D.today?' · 오늘':'')+'</div>';}
  var n=c.cells.filter(function(x){return x.chg;}).length;
  h+='<div class="card'+(c.neis?' done':'')+(key(c)===CUR?' cur':'')+'" id="c_'+esc(key(c))+'" onclick="CUR=\''+esc(key(c))+'\';draw(false)">'+
   '<div class="hd"><span class="cls">'+esc(c.cls)+'</span><span class="n">바뀐 교시 '+n+'개</span></div><div class="row" style="--n:'+c.cells.length+'">';
  c.cells.forEach(function(x){
   if(!x.chg){h+='<div class="cell"><div class="p">'+x.p+'교시</div>'+(x.s?esc(x.s)+'<br>'+esc(x.t):'<span style="color:var(--faint)">—</span>')+'</div>';return;}
   h+='<div class="cell chg"><div class="p">'+x.p+'교시<span class="tag">'+esc(x.type||'')+'</span></div><div class="was">'+esc(x.was||'(없음)')+(x.wasT?'<br>'+esc(x.wasT):'')+'</div><div class="now">'+esc(x.now)+(x.nowT?'<br>'+esc(x.nowT):'')+'</div>'+(x.via&&x.via.length?'<div class="memo">거쳐 감: '+esc(x.via.join(' → '))+'</div>':'')+(x.pair?'<div class="pair">← '+esc(x.pair)+' 수업</div>':'')+(x.memo?'<div class="memo">'+esc(x.memo)+'</div>':'')+'</div>';
  });
  h+='</div><div class="ft">'+(c.neis?'<span class="ok">✓ 나이스에 넣음</span><button class="btn" onclick="event.stopPropagation();mark(\''+esc(key(c))+'\',false)">되돌리기</button>':'<button class="btn go" onclick="event.stopPropagation();mark(\''+esc(key(c))+'\',true)">나이스에 넣었어요</button>')+'</div></div>';
 });
 document.getElementById('box').innerHTML=h;
 if(arguments[0]!==false){var el=document.getElementById('c_'+CUR);if(el)el.scrollIntoView({block:'center',behavior:'smooth'});}
}
function mark(k,v){var c=D.cards.filter(function(x){return key(x)===k;})[0];if(!c)return;
 c.neis=v;c.cells.forEach(function(x){if(x.chg)x.neis=v;});
 if(v&&k===CUR){var all=D.cards,i=all.indexOf(c),nx=all.slice(i+1).concat(all.slice(0,i)).filter(function(x){return !x.neis;})[0];CUR=nx?key(nx):'';}
 draw();
 run('adminNeisDone',[c.evRows,v],function(){});
}
document.addEventListener('keydown',function(e){if(e.key==='Enter'&&CUR&&e.target.tagName!=='SELECT'){e.preventDefault();var c=D.cards.filter(function(x){return key(x)===CUR;})[0];if(c&&!c.neis)mark(CUR,true);}});
load();
</script></body></html>`;
}

/* ======================= 전체 현황 ======================= */

/* ======================= 날짜별 선생님 시수 (모의고사 감독 배정용) ======================= */
/** 메뉴: 시수 탭을 만들거나 열고 다시 계산 */
function openHours() {
  requireEditor_();
  var ss = SpreadsheetApp.getActive(), h = ss.getSheetByName(SH.H);
  if (!h) {
    h = ss.insertSheet(SH.H);
    var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'), d = today;
    while (dowOf(d) === '토' || dowOf(d) === '일') d = addDays(d, 1);
    h.getRange('B1').setValue(ymdToLocalDate_(d));
  }
  ensureHoursHeader_(h);
  ss.setActiveSheet(h);
  refreshHours();
}
/** 시수 탭 맨 윗줄: 날짜 · 모의고사 대상 (예전에 만든 탭도 맞춰 줌) */
function ensureHoursHeader_(h) {
  h.getRange('A1').setValue('날짜').setFontWeight('bold');
  h.getRange('B1').setNumberFormat('yyyy-mm-dd (ddd)').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build())
    .setBackground('#FFF7E6').setFontWeight('bold');
  h.getRange('C1').setValue('모의고사 대상').setFontWeight('bold').setFontColor('#1A1C1E').setHorizontalAlignment('right');
  var d1 = h.getRange('D1'), v = String(d1.getValue()).trim();
  if (['전체 학년', '3학년만', '1·2학년만'].indexOf(v) < 0) d1.setValue('전체 학년');
  d1.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['전체 학년', '3학년만', '1·2학년만'], true).build())
    .setBackground('#FFF7E6').setFontWeight('bold');
  h.getRange('E1').setValue('← 날짜나 모의고사 대상을 바꾸면 다시 계산돼요. (변동 반영 · 교장·교감 제외)').setFontColor('#5F6368');
  h.setColumnWidth(1, 44); h.setColumnWidth(2, 130);
}
function gradeOf_(cls) { var m = String(cls || '').match(/^(\d)/); return m ? m[1] : ''; }
/**
 * 시수 탭 다시 계산 (모의고사 감독 배정용).
 * 감독 기준 시수 = 시험 보는 학년의 그날 수업 시수. 전체 학년이면 그날 전체 시수, 3학년만이면 3학년 수업 시수.
 * 정렬: 감독 기준 시수 많은 순 → 이름.
 */
function refreshHours() {
  var ss = SpreadsheetApp.getActive(), h = ss.getSheetByName(SH.H);
  if (!h) return;
  if (String(h.getRange('C1').getValue()).trim() !== '모의고사 대상') ensureHoursHeader_(h);
  var ymd = toYmd_(h.getRange('B1').getValue()) || Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var mode = String(h.getRange('D1').getValue()).trim() || '전체 학년';
  var exam = mode === '3학년만' ? ['3'] : mode === '1·2학년만' ? ['1', '2'] : ['1', '2', '3'];   // 시험 보는 학년
  var s = readSettings_(), periods = Number(s['하루 교시 수']) || 7;
  var teachers = readTeachers_().filter(function (t) { return !isAdminSubject_(t.subject); });
  var base = readBase_(), changes = readChanges_();
  var dow = dowOf(ymd), mon = mondayOf(ymd), bells = bellsFor_(ymd, s).bells;
  var day = buildDay(ymd, base, changes);
  var weekDays = [];
  for (var i = 0; i < 5; i++) weekDays.push(buildDay(addDays(mon, i), base, changes));
  var month = ymd.slice(0, 7), cover = {};
  changes.forEach(function (c) { if (c.date.slice(0, 7) === month && c.to && (c.type === '보강' || c.type === '합반')) cover[c.to] = (cover[c.to] || 0) + 1; });
  function liveAt(d, n, p) { return (((d.slots[n] || {})[p]) || []).filter(function (e) { return e.status !== 'removed'; }); }

  var rows = [];
  teachers.forEach(function (t) {
    var cells = [], kinds = [], g12 = 0, g3 = 0, keep = 0, free = [];
    for (var p = 1; p <= periods; p++) {
      var L = liveAt(day, t.name, p);
      if (!L.length) { cells.push(''); kinds.push('free'); continue; }
      var gs = L.map(function (e) { return gradeOf_(e.cls); });
      if (gs.some(function (g) { return g === '3'; })) g3++;
      if (gs.some(function (g) { return g !== '3'; })) g12++;
      var inExam = gs.some(function (g) { return exam.indexOf(g) >= 0; });   // 시험 보는 학년 수업 → 감독 시간
      if (inExam) { keep++; free.push(p); }
      var added = L.some(function (e) { return e.status === 'added'; });
      cells.push(L.map(function (e) { return (e.status === 'added' ? '*' : '') + e.cls; }).join(', '));
      kinds.push(mode !== '전체 학년' && !inExam ? 'other' : added ? 'added' : gs.indexOf('3') >= 0 ? 'g3' : 'g12');
    }
    var wk = 0;
    weekDays.forEach(function (d) { for (var p = 1; p <= periods; p++) if (liveAt(d, t.name, p).length) wk++; });
    rows.push({ name: t.name, subject: t.subject, keep: keep, g12: g12, g3: g3, cells: cells, kinds: kinds, free: free, wk: wk, cover: cover[t.name] || 0 });
  });
  rows.sort(function (a, b) { return (b.keep - a.keep) || (a.name < b.name ? -1 : 1); });

  var header = ['순', '이름', '담당 과목', mode === '전체 학년' ? '그날 시수\n(감독 기준)' : (mode === '3학년만' ? '3학년' : '1·2학년') + ' 시수\n(감독 기준)', '1·2학년\n시수', '3학년\n시수'];
  for (var p = 1; p <= periods; p++) header.push(p + '교시' + (bells[p - 1] ? '\n' + bells[p - 1].s : ''));
  header.push(mode === '전체 학년' ? '수업 교시' : (mode === '3학년만' ? '3학년' : '1·2학년') + ' 수업 교시', '그 주 시수', '이번 달\n보강·합반');
  var width = header.length;
  var last = Math.max(h.getLastRow(), 3);
  var old = h.getRange(2, 1, last, Math.max(h.getLastColumn(), width));
  old.clear(); old.setNumberFormat('General');
  var weekday = ['월', '화', '수', '목', '금'].indexOf(dow) >= 0;
  var total = rows.reduce(function (a, r) { return a + r.keep; }, 0);
  var gl = mode === '전체 학년' ? '전체' : mode === '3학년만' ? '3학년' : '1·2학년';
  var withLes = rows.filter(function (r) { return r.keep > 0; }).length;
  var desc = mode + ' 모의고사 · 감독 기준 = 그날 ' + gl + ' 수업 시수 (많은 순)';
  h.getRange('A2').setValue(weekday ? dow + '요일 · ' + desc + ' · ' + gl + ' 수업 있는 선생님 ' + withLes + '명 · 합계 ' + total + '시간' : '주말이에요. 평일 날짜를 골라 주세요.').setFontColor('#5F6368');
  var vals = rows.map(function (r, i) { return [i + 1, r.name, r.subject, r.keep, r.g12, r.g3].concat(r.cells).concat([r.free.join(', '), r.wk, r.cover]); });
  h.getRange(3, 1, 1, width).setValues([header]).setFontWeight('bold').setBackground('#1A1C1E').setFontColor('#FFFFFF')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  if (vals.length) {
    var body = h.getRange(4, 1, vals.length, width);
    // 서식을 먼저 정해 둠: 숫자 칸은 숫자, 나머지는 글자. ("1-2" 같은 반 이름이 날짜로, 시수가 12-30 같은 날짜로 바뀌지 않게)
    var fmts = vals.map(function () {
      var f = [];
      for (var c = 1; c <= width; c++) f.push((c === 1 || (c >= 4 && c <= 6) || c === width - 1 || c === width) ? '0' : '@');
      return f;
    });
    body.setNumberFormats(fmts);
    body.setValues(vals).setVerticalAlignment('middle').setBorder(true, true, true, true, true, true, '#E2E2DD', SpreadsheetApp.BorderStyle.SOLID);
    h.getRange(4, 1, vals.length, 1).setHorizontalAlignment('center').setFontColor('#8A8F94');
    h.getRange(4, 2, vals.length, 1).setFontWeight('bold');
    h.getRange(4, 4, vals.length, 3).setHorizontalAlignment('center');
    h.getRange(4, 4, vals.length, 1).setFontWeight('bold');
    h.getRange(4, 7, vals.length, periods).setHorizontalAlignment('center');
    h.getRange(4, 7 + periods + 1, vals.length, 2).setHorizontalAlignment('center');
    var COLOR = { free: ['#FFFFFF', '#1A1C1E'], g12: ['#EEF3FF', '#1E3A8A'], g3: ['#F3E8FF', '#5B21B6'], added: ['#FFE7D6', '#9A3412'], other: ['#F6F6F3', '#A3A3A0'] };
    var bgs = [], fgs = [];
    rows.forEach(function (r) {
      var b = ['#FFFFFF', '#FFFFFF', '#FFFFFF', r.keep > 0 ? '#FFF7E6' : '#FFFFFF', '#FFFFFF', '#FFFFFF'];
      var f = ['#8A8F94', '#1A1C1E', '#1A1C1E', '#1A1C1E', '#5F6368', '#5F6368'];
      r.kinds.forEach(function (k) { b.push(COLOR[k][0]); f.push(COLOR[k][1]); });
      bgs.push(b.concat(['#FFFFFF', '#FFFFFF', '#FFFFFF'])); fgs.push(f.concat(['#1A1C1E', '#1A1C1E', '#1A1C1E']));
    });
    body.setBackgrounds(bgs).setFontColors(fgs);
  }
  for (var c = 7; c < 7 + periods; c++) h.setColumnWidth(c, 64);
  h.setColumnWidth(3, 110); h.setColumnWidth(4, 80); h.setColumnWidth(5, 56); h.setColumnWidth(6, 56);
  h.setColumnWidth(7 + periods, 120); h.setColumnWidth(8 + periods, 70); h.setColumnWidth(9 + periods, 76);
  h.setFrozenRows(3); h.setFrozenColumns(2);
  var r = 4 + vals.length + 1;
  h.getRange(r, 1).setValue('색: 보라 = 3학년 수업 · 파랑 = 1·2학년 수업 · 주황 = 변동으로 들어간 수업(*) · 옅은 회색 = 시험 안 보는 학년 수업(감독 기준에서 빠짐) · 흰색 = 빈 시간').setFontColor('#5F6368');
}

/* ======================= 주간 변동 내역 (나이스 입력용) ======================= */
var WK_HEAD = ['날짜', '요일', '반', '교시', '원래 과목', '원래 선생님', '→', '바뀐 과목', '바뀐 선생님', '유형', '나이스 반영', '메모', '변동 탭 행'];
var WK_NEIS = 11, WK_ROW = 13;
/** 메뉴: 주간 변동 탭 열기 */
function openWeekly() {
  requireEditor_();
  var ss = SpreadsheetApp.getActive(), w = ss.getSheetByName(SH.W);
  if (!w) {
    w = ss.insertSheet(SH.W);
    var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'), d = today;
    while (dowOf(d) === '토' || dowOf(d) === '일') d = addDays(d, 1);
    w.getRange('B1').setValue(ymdToLocalDate_(d));
  }
  w.getRange('A1').setValue('주').setFontWeight('bold');
  w.getRange('B1').setNumberFormat('yyyy-mm-dd (ddd)').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build())
    .setBackground('#FFF7E6').setFontWeight('bold');
  w.getRange('C1').setValue('← 그 주 아무 날짜나 넣으면 월~금 변동이 반별로 정리돼요. 나이스 반영 칸을 체크하면 변동 탭에도 같이 체크돼요.').setFontColor('#5F6368');
  ss.setActiveSheet(w);
  refreshWeekly();
}
/** 주간 변동 다시 계산: 날짜 → 반 → 교시 순 (나이스 학급별 시간표 수정 순서) */
function refreshWeekly() {
  var ss = SpreadsheetApp.getActive(), w = ss.getSheetByName(SH.W);
  if (!w) return;
  var ymd = toYmd_(w.getRange('B1').getValue()) || Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var wr = weeklyRows_(ymd), mon = wr.mon, rows = wr.rows;
  renderWeeklySheet_(w, mon, rows);
}
/** 그 주(월~금) 변동을 등록 순서(단계)대로: 각 줄의 '원래'는 그 단계 직전 상태. 날짜 → 반 → 교시 → 등록 순 */
function weeklyStepRows_(ymd) {
  var mon = mondayOf(ymd), fri = addDays(mon, 4), base = readBase_(), events = readEvents_(), exp = expandEvents_(events, base);
  var rows = [];
  events.slice().sort(function (a, b) { return a.row - b.row; }).forEach(function (ev) {
    var inf = exp.info[ev.row]; if (!inf || !inf.steps || exp.err[ev.row]) return;
    inf.steps.forEach(function (st) {
      if (st.date < mon || st.date > fri) return;
      rows.push({ date: st.date, dow: dowOf(st.date), cls: st.cls, p: st.period, was: st.was, wasT: st.wasT, now: st.now, nowT: st.nowT,
        type: ev.type, pair: st.pair, neis: ev.neis, memo: ev.memo, evRow: ev.row, seq: ev.row });
    });
  });
  rows.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (clsSort_(a.cls, b.cls) || a.p - b.p || a.seq - b.seq); });
  return { mon: mon, rows: rows };
}
/** 그 주(월~금) 바뀐 칸 목록(최종 결과): 날짜 → 반 → 교시 순 */
function weeklyRows_(ymd) {
  var mon = mondayOf(ymd), base = readBase_(), events = readEvents_(), exp = expandEvents_(events, base);
  var evByRow = {}, atByRow = {}, chain = {};
  events.forEach(function (ev) { evByRow[ev.row] = ev; });
  exp.atomics.forEach(function (a) { atByRow[a.row] = a; });
  events.slice().sort(function (a, b) { return a.row - b.row; }).forEach(function (ev) {
    var inf = exp.info[ev.row]; if (!inf || !inf.steps || exp.err[ev.row]) return;
    inf.steps.forEach(function (st) { var k = st.cls + '|' + st.date + '|' + st.period; (chain[k] = chain[k] || [st.wasT]).push(st.nowT); });
  });
  var periods = Number(readSettings_()['하루 교시 수']) || 7;
  var rows = [];
  for (var i = 0; i < 5; i++) {
    var d = addDays(mon, i), day = buildDay(d, base, exp.atomics), byCls = {};
    Object.keys(day.slots).forEach(function (n) {
      Object.keys(day.slots[n]).forEach(function (p) {
        day.slots[n][p].forEach(function (e) {
          if (e.status !== 'added' && e.status !== 'removed') return;
          var k = e.cls + '|' + p, c = byCls[k] = byCls[k] || { cls: e.cls, p: Number(p), add: [], gone: [] };
          (e.status === 'added' ? c.add : c.gone).push({ s: e.subject, n: n, t: e.type, row: e.row });
        });
      });
    });
    Object.keys(byCls).forEach(function (k) {
      var c = byCls[k], a = c.add[0], at = a ? atByRow[a.row] : null, ev = at ? evByRow[at.eventRow] : null;
      if (!ev && c.gone[0]) { var at2 = atByRow[c.gone[0].row]; ev = at2 ? evByRow[at2.eventRow] : null; }
      rows.push({ date: d, cls: c.cls, p: c.p,
        was: c.gone.map(function (x) { return x.s; }).join(', '), wasT: c.gone.map(function (x) { return x.n; }).join(', '),
        now: c.add.map(function (x) { return x.s; }).join(', ') || '(수업 없음)', nowT: c.add.map(function (x) { return x.n; }).join(', '),
        type: a ? a.t : (ev ? ev.type : ''), neis: ev ? ev.neis : false, memo: ev ? ev.memo : '', evRow: ev ? ev.row : '',
        pair: at && at.org ? orgLabel_(at.org, c.cls) : '', via: (chain[c.cls + '|' + d + '|' + c.p] || []).slice(1, -1) });
    });
  }
  rows.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (clsSort_(a.cls, b.cls) || a.p - b.p); });
  rows.forEach(function (r) { r.dow = dowOf(r.date); });
  return { mon: mon, rows: rows };
}
/** 들어온 수업이 기본 시간표에서 원래 있던 자리: 'cls|ymd|p' → '11/6(금) 2교시' (반이 다르면 '2-3 11/6(금) 2교시') */
function orgLabel_(org, cls) {
  var q = String(org).split('|');
  if (q.length < 3) return '';
  return (q[0] !== cls ? q[0] + ' ' : '') + mdS_(q[1]) + '(' + dowOf(q[1]) + ') ' + q[2] + '교시';
}
function renderWeeklySheet_(w, mon, rows) {
  var last = Math.max(w.getLastRow(), 3), width = WK_HEAD.length;
  var old = w.getRange(2, 1, last, Math.max(w.getLastColumn(), width));
  old.clear(); old.clearDataValidations(); old.setNumberFormat('General');
  var todo = rows.filter(function (r) { return !r.neis; }).length;
  w.getRange('A2').setValue(mdS_(mon) + ' ~ ' + mdS_(addDays(mon, 4)) + ' · 바뀐 수업 ' + rows.length + '칸 · 나이스 미반영 ' + todo + '칸' +
    (rows.length ? '' : ' · 이 주에는 변동이 없어요.')).setFontColor('#5F6368');
  w.getRange(3, 1, 1, width).setValues([WK_HEAD]).setFontWeight('bold').setBackground('#1A1C1E').setFontColor('#FFFFFF').setHorizontalAlignment('center');
  if (rows.length) {
    var vals = rows.map(function (r) {
      return [r.date, dowOf(r.date), r.cls, r.p, r.was, r.wasT, '→', r.now, r.nowT, r.type, !!r.neis, r.memo, r.evRow];
    });
    var body = w.getRange(4, 1, vals.length, width);
    var fmts = vals.map(function () { return ['@', '@', '@', '0', '@', '@', '@', '@', '@', '@', 'General', '@', '0']; });
    body.setNumberFormats(fmts).setValues(vals).setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#E2E2DD', SpreadsheetApp.BorderStyle.SOLID);
    w.getRange(4, WK_NEIS, vals.length, 1).insertCheckboxes();
    w.getRange(4, 1, vals.length, 4).setHorizontalAlignment('center');
    w.getRange(4, 3, vals.length, 1).setFontWeight('bold');
    w.getRange(4, 7, vals.length, 1).setHorizontalAlignment('center').setFontColor('#8A8F94');
    w.getRange(4, 8, vals.length, 2).setFontColor('#9A3412').setFontWeight('bold');
    w.getRange(4, 10, vals.length, 2).setHorizontalAlignment('center');
    w.getRange(4, WK_ROW, vals.length, 1).setHorizontalAlignment('center').setFontColor('#8A8F94');
    // 날짜가 바뀌는 줄마다 굵은 위 테두리, 미반영 줄은 옅은 주황
    var bg = rows.map(function (r) { var c = r.neis ? '#FFFFFF' : '#FFF7E6'; var a = []; for (var j = 0; j < width; j++) a.push(c); return a; });
    body.setBackgrounds(bg);
    for (var k = 1; k < rows.length; k++) if (rows[k].date !== rows[k - 1].date)
      w.getRange(4 + k, 1, 1, width).setBorder(true, null, null, null, null, null, '#1A1C1E', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }
  var widths = [92, 44, 56, 44, 130, 90, 28, 130, 90, 56, 80, 160, 70];
  widths.forEach(function (px, i) { w.setColumnWidth(i + 1, px); });
  w.setFrozenRows(3);
  var r2 = 4 + rows.length + 1;
  w.getRange(r2, 1).setValue('교체는 두 칸(양쪽 반·교시)이 함께 나와요. 나이스 반영을 체크하면 변동 탭의 같은 줄도 체크돼요. 인쇄: 파일 → 인쇄 → 가로 방향.').setFontColor('#5F6368');
}
/** 메뉴: 주간 변동 내역 내보내기 창 */
function openWeeklyExport() {
  requireEditor_();
  var html = HtmlService.createHtmlOutput(weeklyHtml_()).setWidth(980).setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, '주간 변동 내역 내보내기 (나이스 입력용)');
}
function adminWeekly(ymd, mode) {
  requireEditor_();
  ymd = /^\d{4}-\d{2}-\d{2}$/.test(String(ymd || '')) ? ymd : Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var r = mode === 'final' ? weeklyRows_(ymd) : weeklyStepRows_(ymd);
  return { mon: r.mon, fri: addDays(r.mon, 4), school: String(readSettings_()['학교 이름'] || ''), rows: r.rows, mode: mode === 'final' ? 'final' : 'steps' };
}
/** 창에서 나이스 반영 체크 → 변동 탭 그 줄 */
function adminWeeklyNeis(evRow, checked) {
  requireEditor_();
  var c = SpreadsheetApp.getActive().getSheetByName(SH.C), row = Number(evRow);
  if (!c || !(row >= 2 && row <= c.getLastRow())) throw new Error('변동 탭에서 그 줄을 찾지 못했어요.');
  c.getRange(row, COL.NEIS).setValue(!!checked);
  bumpVersion_();
  return { ok: true };
}
/**
 * 엑셀(xlsx)·PDF 파일 만들기: 잠깐 쓸 구글 시트를 만들어 표를 넣고, 파일로 받은 뒤 그 시트는 휴지통으로.
 * fmt: 'xlsx' | 'pdf' → { name, mime, b64 }  /  'sheet' → 드라이브에 구글 시트로 남기고 { url }
 */
function adminWeeklyFile(ymd, fmt, mode) {
  requireEditor_();
  var d = adminWeekly(ymd, mode), title = '시간표 변동 ' + d.mon + '~' + d.fri.slice(5);
  var tmp = SpreadsheetApp.create(title), sh = tmp.getSheets()[0];
  sh.setName('주간 변동');
  var head = ['날짜', '요일', '반', '교시', '원래 과목', '원래 선생님', '바뀐 과목', '바뀐 선생님', '유형', d.mode === 'final' ? '바뀐 수업의 원래 자리' : '맞바꾼 수업', '나이스 반영', '메모'];
  var vals = d.rows.map(function (r) { return [r.date, r.dow, r.cls, r.p, r.was, r.wasT, r.now, r.nowT, r.type, r.pair || '', r.neis ? '반영' : '', r.memo]; });
  sh.getRange(1, 1).setValue(d.school + ' 시간표 변동 (' + mdS_(d.mon) + ' ~ ' + mdS_(d.fri) + ') · ' + vals.length + '칸').setFontWeight('bold').setFontSize(13);
  sh.getRange(2, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1A1C1E').setFontColor('#FFFFFF').setHorizontalAlignment('center');
  if (vals.length) {
    sh.getRange(3, 1, vals.length, head.length).setNumberFormat('@').setValues(vals.map(function (v) { return v.map(String); }))
      .setBorder(true, true, true, true, true, true, '#BBBBBB', SpreadsheetApp.BorderStyle.SOLID).setVerticalAlignment('middle');
    sh.getRange(3, 1, vals.length, 4).setHorizontalAlignment('center');
    sh.getRange(3, 9, vals.length, 2).setHorizontalAlignment('center');
    for (var k = 1; k < d.rows.length; k++) if (d.rows[k].date !== d.rows[k - 1].date)
      sh.getRange(3 + k, 1, 1, head.length).setBorder(true, null, null, null, null, null, '#1A1C1E', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }
  [90, 40, 50, 40, 130, 80, 130, 80, 50, 70, 160].forEach(function (px, i) { sh.setColumnWidth(i + 1, px); });
  sh.setFrozenRows(2);
  SpreadsheetApp.flush();
  var id = tmp.getId(), file = DriveApp.getFileById(id);
  if (fmt === 'sheet') {
    var folders = DriveApp.getFoldersByName('시간표 내보내기'), folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('시간표 내보내기');
    file.moveTo(folder);
    return { url: tmp.getUrl(), name: title };
  }
  var url = 'https://docs.google.com/spreadsheets/d/' + id + '/export?' + (fmt === 'pdf'
    ? 'format=pdf&size=A4&portrait=false&fitw=true&gridlines=false&sheetnames=false&printtitle=false&pagenumbers=true&top_margin=0.4&bottom_margin=0.4&left_margin=0.4&right_margin=0.4'
    : 'format=xlsx');
  try {
    var blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob();
    // 파일 이름은 영문 (일부 브라우저에서 한글 이름이 깨지지 않게)
    return { name: 'timetable-changes_' + d.mon + (fmt === 'pdf' ? '.pdf' : '.xlsx'),
             mime: fmt === 'pdf' ? 'application/pdf' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
             b64: Utilities.base64Encode(blob.getBytes()) };
  } finally {
    try { file.setTrashed(true); } catch (e) { }
  }
}

function weeklyHtml_() {
  return String.raw`<!doctype html><html lang="ko"><head><meta charset="utf-8">
<style>
:root{--bg:#F6F6F3;--surface:#FFFFFF;--line:#E2E2DD;--line-soft:#EDEDE8;--fg:#1A1C1E;--muted:#5F6368;--faint:#8A8F94;--accent:#E8590C;--chg-bg:#FFF1E7;--chg-fg:#9A3412;--todo:#FFF7E6;--ok-bg:#E6F4EA;--ok-fg:#14532D;--bad-bg:#FBE4E6;--bad-fg:#9F1239}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:"Noto Sans KR","Malgun Gothic",system-ui,sans-serif;font-size:14px}
button,input{font-family:inherit;font-size:14px;color:inherit}
.wrap{display:flex;flex-direction:column;gap:10px;padding:12px;height:100vh}
.top{display:flex;flex-wrap:wrap;gap:8px;align-items:center;background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:10px 12px}
.btn,input{min-height:36px;border:1px solid var(--line);border-radius:9px;background:var(--surface);padding:0 12px;cursor:pointer}
.btn.primary{background:var(--fg);color:var(--bg);border-color:var(--fg);font-weight:700}.btn:disabled{opacity:.5;cursor:default}
.sp{flex:1}.sum{color:var(--muted);font-size:13px}
.box{flex:1;overflow:auto;background:var(--surface);border:1px solid var(--line);border-radius:12px}
table{border-collapse:collapse;width:100%}th{position:sticky;top:0;background:var(--fg);color:var(--bg);font-size:12.5px;padding:7px 6px;text-align:center;white-space:nowrap}
td{padding:6px;border-bottom:1px solid var(--line-soft);font-size:13.5px;text-align:center}td.l{text-align:left}td.c{font-weight:700}
td.now{color:var(--chg-fg);font-weight:700;text-align:left}td.pair{white-space:nowrap;color:#1E3A8A;font-weight:700}td .via{font-size:11.5px;color:var(--muted);font-weight:400}
.seg .btn{border-radius:0}.seg .btn:first-child{border-radius:9px 0 0 9px}.seg .btn:last-child{border-radius:0 9px 9px 0;margin-left:-1px}.seg .btn.on{background:var(--fg);color:var(--bg);border-color:var(--fg)}tr.todo td{background:var(--todo)}tr.newday td{border-top:2px solid var(--fg)}
.msg{padding:8px 12px;border-radius:9px;font-size:13.5px}.msg.ok{background:var(--ok-bg);color:var(--ok-fg)}.msg.bad{background:var(--bad-bg);color:var(--bad-fg)}
.empty{padding:30px;text-align:center;color:var(--muted)}
input[type=checkbox]{width:18px;height:18px;min-height:0;cursor:pointer}
</style></head><body><div class="wrap">
<div class="top"><button class="btn" onclick="move(-7)">◀ 지난주</button><input type="date" id="d" onchange="load(this.value)"><button class="btn" onclick="move(7)">다음주 ▶</button>
<span class="seg"><button class="btn on" id="m_steps" onclick="setMode('steps')">등록 순서대로</button><button class="btn" id="m_final" onclick="setMode('final')">최종 결과만</button></span>
<span class="sum" id="sum"></span><span class="sp"></span>
<button class="btn primary" onclick="file('xlsx')">엑셀로 받기</button><button class="btn" onclick="file('pdf')">PDF로 받기</button><button class="btn" onclick="csv()">CSV</button><button class="btn" onclick="file('sheet')">구글 시트로 저장</button></div>
<div id="msg"></div>
<div class="box" id="box"><div class="empty">불러오는 중이에요…</div></div>
</div>
<script>
var D=null,MODE='steps';
function setMode(m){MODE=m;document.getElementById('m_steps').classList.toggle('on',m==='steps');document.getElementById('m_final').classList.toggle('on',m==='final');load(D?D.mon:'');}
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function md(y){return (+y.slice(5,7))+'/'+(+y.slice(8));}
function addDays(y,n){var p=y.split('-');return new Date(Date.UTC(+p[0],+p[1]-1,+p[2]+n)).toISOString().slice(0,10);}
function msg(k,h){document.getElementById('msg').innerHTML=h?'<div class="msg '+k+'">'+h+'</div>':'';}
function busy(on){document.querySelectorAll('.top .btn').forEach(function(b){b.disabled=on;});}
function load(y){msg('','');document.getElementById('box').innerHTML='<div class="empty">불러오는 중이에요…</div>';
 google.script.run.withSuccessHandler(function(d){D=d;document.getElementById('d').value=d.mon;draw();}).withFailureHandler(function(e){msg('bad',esc(e.message));}).adminWeekly(y||'',MODE);}
function move(n){load(addDays(D?D.mon:new Date().toISOString().slice(0,10),n));}
function draw(){var r=D.rows,todo=r.filter(function(x){return !x.neis;}).length;
 document.getElementById('sum').textContent=md(D.mon)+' ~ '+md(D.fri)+' · 바뀐 수업 '+r.length+'칸 · 나이스 미반영 '+todo+'칸';
 if(!r.length){document.getElementById('box').innerHTML='<div class="empty">이 주에는 변동이 없어요.</div>';return;}
 var h='<table><tr><th>날짜</th><th>요일</th><th>반</th><th>교시</th><th>원래 과목</th><th>원래 선생님</th><th></th><th>바뀐 과목</th><th>바뀐 선생님</th><th>유형</th><th>'+(D.mode==='final'?'바뀐 수업의 원래 자리':'맞바꾼 수업')+'</th><th>나이스 반영</th><th>메모</th></tr>';
 r.forEach(function(x,i){var nd=i>0&&x.date!==r[i-1].date;
  h+='<tr class="'+(x.neis?'':'todo')+(nd?' newday':'')+'"><td>'+md(x.date)+'</td><td>'+x.dow+'</td><td class="c">'+esc(x.cls)+'</td><td>'+x.p+'</td><td class="l">'+esc(x.was)+'</td><td class="l">'+esc(x.wasT)+'</td><td>→</td><td class="now">'+esc(x.now)+'</td><td class="now">'+esc(x.nowT)+(x.via&&x.via.length?'<div class="via">거쳐 감: '+esc(x.via.join(' → '))+'</div>':'')+'</td><td>'+esc(x.type)+'</td><td class="pair">'+(x.pair?(D.mode==='final'?'← ':'↔ ')+esc(x.pair):'')+'</td>'+
   '<td>'+(x.evRow?'<input type="checkbox" '+(x.neis?'checked':'')+' onchange="neis('+x.evRow+',this)">':'')+'</td><td class="l">'+esc(x.memo)+'</td></tr>';});
 document.getElementById('box').innerHTML=h+'</table>';}
function neis(row,cb){cb.disabled=true;google.script.run.withSuccessHandler(function(){D.rows.forEach(function(x){if(x.evRow===row)x.neis=cb.checked;});draw();})
 .withFailureHandler(function(e){cb.disabled=false;cb.checked=!cb.checked;msg('bad',esc(e.message));}).adminWeeklyNeis(row,cb.checked);}
function save(name,mime,b64){var bin=atob(b64),a=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)a[i]=bin.charCodeAt(i);
 var url=URL.createObjectURL(new Blob([a],{type:mime}));var l=document.createElement('a');l.href=url;l.download=name;document.body.appendChild(l);l.click();setTimeout(function(){URL.revokeObjectURL(url);l.remove();},2000);}
function file(fmt){if(!D)return;busy(true);msg('',fmt==='sheet'?'구글 시트로 저장하는 중이에요…':'파일을 만드는 중이에요… (5~10초)');
 google.script.run.withSuccessHandler(function(r){busy(false);
  if(r.url){msg('ok','드라이브 "시간표 내보내기" 폴더에 저장했어요. <a href="'+r.url+'" target="_blank">열기</a>');return;}
  save(r.name,r.mime,r.b64);msg('ok','"'+esc(r.name)+'" 파일을 받았어요. 다운로드 폴더를 확인해 주세요.');})
 .withFailureHandler(function(e){busy(false);msg('bad','파일을 만들지 못했어요: '+esc(e.message)+'<br>[구글 시트로 저장]이나 [CSV]를 써 주세요.');}).adminWeeklyFile(D.mon,fmt,MODE);}
function csv(){if(!D)return;var head=['날짜','요일','반','교시','원래 과목','원래 선생님','바뀐 과목','바뀐 선생님','유형',D.mode==='final'?'바뀐 수업의 원래 자리':'맞바꾼 수업','나이스 반영','메모'];
 var lines=[head].concat(D.rows.map(function(x){return [x.date,x.dow,x.cls,x.p,x.was,x.wasT,x.now,x.nowT,x.type,x.pair||'',x.neis?'반영':'',x.memo];}))
  .map(function(r){return r.map(function(v){v=String(v==null?'':v);return /[",\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v;}).join(',');}).join('\r\n');
 var b64=btoa(unescape(encodeURIComponent('﻿'+lines)));save('timetable-changes_'+D.mon+'.csv','text/csv;charset=utf-8',b64);msg('ok','CSV 파일을 받았어요. 엑셀에서 바로 열려요.');}
load('');
</script></body></html>`;
}

/** 주간 변동 탭에서 나이스 반영 체크 → 변동 탭 같은 줄에도 반영 */
function syncWeeklyNeis_(w, range) {
  var r1 = Math.max(range.getRow(), 4), r2 = range.getLastRow();
  if (r2 < r1) return;
  var vals = w.getRange(r1, 1, r2 - r1 + 1, WK_HEAD.length).getValues();
  var c = SpreadsheetApp.getActive().getSheetByName(SH.C), done = {};
  vals.forEach(function (v) {
    var row = Number(v[WK_ROW - 1]);
    if (!row || done[row] || !c) return;
    done[row] = 1;
    c.getRange(row, COL.NEIS).setValue(v[WK_NEIS - 1] === true);
  });
  bumpVersion_();
  refreshWeekly();   // 교체 양쪽 칸도 같이 체크되도록 다시 그림
}

function refreshOverview() {
  var ss = SpreadsheetApp.getActive();
  var o = ss.getSheetByName(SH.O);
  if (!o) return;
  var ymd = toYmd_(o.getRange('B1').getValue()) || Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var s = readSettings_();
  var periods = Number(s['하루 교시 수']) || 7;
  var teachers = readTeachers_();
  var base = readBase_(), changes = readChanges_();
  var day = buildDay(ymd, base, changes);

  var names = teachers.map(function (t) { return t.name; });
  Object.keys(day.slots).forEach(function (n) { if (names.indexOf(n) < 0) names.push(n); });

  var last = Math.max(o.getLastRow(), 3);
  o.getRange(3, 1, last, Math.max(o.getLastColumn(), periods + 1)).clear();
  if (!names.length) {
    o.getRange('A3').setValue('교사 탭과 기본시간표 탭을 채우면 여기에 전체 선생님 시간표가 나와요.').setFontColor('#5F6368');
    return;
  }

  var header = ['선생님'];
  for (var p = 1; p <= periods; p++) header.push(p + '교시');
  var rows = [], bgs = [], fgs = [];
  var free = [];
  for (p = 1; p <= periods; p++) free.push([]);
  var dow = dowOf(ymd);
  var isWeekday = ['월', '화', '수', '목', '금'].indexOf(dow) >= 0;

  names.forEach(function (n) {
    var row = [n], bg = ['#FFFFFF'], fg = ['#1A1C1E'];
    for (var p = 1; p <= periods; p++) {
      var l = (day.slots[n] && day.slots[n][p]) || [];
      var live = l.filter(function (e) { return e.status !== 'removed'; });
      var gone = l.filter(function (e) { return e.status === 'removed'; });
      var parts = live.map(function (e) {
        var t = e.cls + ' ' + e.subject;
        if (e.status === 'added') t = '[' + e.type + '] ' + t;
        if (e.room) t += ' · ' + e.room;
        return t;
      });
      gone.forEach(function (e) { parts.push('(빠짐) ' + e.cls); });
      row.push(parts.join('\n'));
      var conflict = day.conflicts[n] && day.conflicts[n][p];
      if (conflict) { bg.push('#F8D7DA'); fg.push('#842029'); }
      else if (live.some(function (e) { return e.status === 'added'; })) { bg.push('#FFE7D6'); fg.push('#9A3412'); }
      else if (live.some(function (e) { return e.status === 'room'; })) { bg.push('#E3EBFF'); fg.push('#1E3A8A'); }
      else if (gone.length && !live.length) { bg.push('#EFEFEA'); fg.push('#8A8F94'); }
      else { bg.push('#FFFFFF'); fg.push('#1A1C1E'); }
      if (!live.length && isWeekday) free[p - 1].push(n);
    }
    rows.push(row); bgs.push(bg); fgs.push(fg);
  });

  o.getRange(3, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#1A1C1E').setFontColor('#FFFFFF').setHorizontalAlignment('center');
  var body = o.getRange(4, 1, rows.length, header.length);
  body.setValues(rows).setBackgrounds(bgs).setFontColors(fgs).setWrap(true).setVerticalAlignment('middle');
  o.getRange(4, 2, rows.length, periods).setHorizontalAlignment('center');
  o.getRange(4, 1, rows.length, 1).setFontWeight('bold');
  body.setBorder(true, true, true, true, true, true, '#E2E2DD', SpreadsheetApp.BorderStyle.SOLID);
  o.setFrozenRows(3);
  o.setFrozenColumns(1);

  var r = 4 + rows.length + 1;
  o.getRange(r, 1).setValue(dow + '요일 빈 시간 선생님 (보강 배정용)').setFontWeight('bold');
  var freeRows = [];
  for (p = 1; p <= periods; p++) freeRows.push([p + '교시', free[p - 1].length + '명', free[p - 1].join(', ')]);
  o.getRange(r + 1, 1, freeRows.length, 3).setValues(freeRows).setVerticalAlignment('top');
  o.getRange(r + 1, 3, freeRows.length, 1).setWrap(false);

  var legendRow = r + periods + 2;
  o.getRange(legendRow, 1, 1, 5).setValues([['색 안내', '추가된 수업', '빠진 수업', '강의실 변경', '겹침(확인 필요)']]);
  o.getRange(legendRow, 2, 1, 4).setBackgrounds([['#FFE7D6', '#EFEFEA', '#E3EBFF', '#F8D7DA']]).setFontColors([['#9A3412', '#8A8F94', '#1E3A8A', '#842029']]);
  o.getRange('C1').setValue('← 날짜를 바꾸면 다시 그려져요 · 마지막 갱신 ' + Utilities.formatDate(new Date(), tz_(), 'HH:mm'));
}

/* ======================= 메일 알림 ======================= */

/** 다음 수업일 (금요일이면 월요일) */
function nextSchoolDay_(ymd) {
  var d = addDays(ymd, 1);
  while (dowOf(d) === '토' || dowOf(d) === '일') d = addDays(d, 1);
  return d;
}
/** 매일 오후 4시쯤 (트리거): 설정 "전날 메일 알림"이 사용이면, 다음 수업일 변동을 관련 선생님께 한 번 더 메일로. 하루 한 번만 */
function dailyDigest() {
  var s = readSettings_();
  if (String(s['전날 메일 알림'] || '').trim() !== '사용') return;
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  if (dowOf(today) === '토' || dowOf(today) === '일') return;
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('digestDay') === today) return;
  props.setProperty('digestDay', today);
  var next = nextSchoolDay_(today);
  var emails = {};
  readTeachers_().forEach(function (t) { if (t.email) emails[t.name] = t.email; });
  var events = readEventsSheet_(), exp = expandEvents_(events, readBase_());
  var per = {};
  events.forEach(function (ev) {
    if (ev.date !== next && ev.date2 !== next) return;
    var st = exp.err[ev.row] || ev.status || '';
    if (st.charAt(0) === '⚠') return;
    var inf = exp.info[ev.row] || { teachers: [] };
    inf.teachers.forEach(function (n) {
      if (!emails[n]) return;
      (per[n] = per[n] || []).push('· ' + (inf.desc || (mdS_(ev.date) + ' ' + ev.period + '교시 ' + ev.cls + ' ' + ev.type)));
    });
  });
  var school = String(s['학교 이름'] || '');
  Object.keys(per).forEach(function (n) {
    MailApp.sendEmail({
      to: emails[n],
      subject: '[시간표 변동] ' + mdS_(next) + '(' + dowOf(next) + ') 바뀐 수업 ' + per[n].length + '건',
      body: '[' + school + '] ' + n + ' 선생님, ' + mdS_(next) + '(' + dowOf(next) + ') 바뀐 수업을 다시 알려 드려요.\n\n' +
        per[n].join('\n') + '\n\n이 메일은 수업계 시간표 시트에서 자동으로 보냈어요.'
    });
  });
}

function processNotifications() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    var s = readSettings_();
    if (String(s['메일 알림']).trim() !== '사용') return;
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.C);
    var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
    var nowMs = Date.now();
    var emails = {};
    readTeachers_().forEach(function (t) { if (t.email) emails[t.name] = t.email; });
    var school = String(s['학교 이름'] || '');
    var events = readEventsSheet_();
    var exp = expandEvents_(events, readBase_());
    var sentAny = false;

    events.forEach(function (ev) {
      var m = ev.notify.match(/^대기 (\d{4}-\d{2}-\d{2}) (\d{2}):(\d{2})/);
      if (!m) return;
      var last = ev.date2 && ev.date2 > ev.date ? ev.date2 : ev.date;
      if (last < today) { sh.getRange(ev.row, COL.NOTIFY).setValue('지난 날짜라 보내지 않음'); return; }
      if (!ev.status || ev.status.charAt(0) === '⚠') return;
      var waited = nowMs - new Date(m[1] + 'T' + m[2] + ':' + m[3] + ':00+09:00').getTime();
      if (waited < 2 * 60 * 1000) return;   // 입력 중일 수 있어 2분 기다림
      var inf = exp.info[ev.row] || { teachers: [] };
      var to = [];
      inf.teachers.forEach(function (n) { if (emails[n] && to.indexOf(emails[n]) < 0) to.push(emails[n]); });
      if (!to.length) { sh.getRange(ev.row, COL.NOTIFY).setValue('받을 메일 없음'); return; }
      var when = mdS_(ev.date) + '(' + dowOf(ev.date) + ') ' + ev.period + '교시 ' + ev.cls;
      var body = [
        '[' + school + '] 시간표 변동 안내', '',
        '유형: ' + ev.type,
        '원래 수업: ' + (inf.orig || ''),
        '바뀐 내용: ' + (inf.desc || ''),
        ev.memo ? '메모: ' + ev.memo : '',
        '', '내 시간표 화면에도 곧 반영돼요. 이 메일은 수업계 시간표 시트에서 자동으로 보냈어요.'
      ].filter(function (x, i, a) { return x !== '' || (i > 0 && a[i - 1] !== ''); }).join('\n');
      MailApp.sendEmail({ to: to.join(','), subject: '[시간표 변동] ' + when + ' ' + ev.type, body: body });
      sh.getRange(ev.row, COL.NOTIFY).setValue('보냄 ' + Utilities.formatDate(new Date(), tz_(), 'MM/dd HH:mm'));
      sentAny = true;
    });
    if (sentAny) bumpVersion_();
  } finally {
    lock.releaseLock();
  }
}

/* ======================= 선생님 PC 프로그램용 읽기 주소 ======================= */

/**
 * GET ?key=읽기키                       → 이번 주(월~금) 전체
 *     &teacher=이름                     → 그 선생님 것만
 *     &from=yyyy-MM-dd&days=5           → 기간 지정 (최대 14일)
 *     ?key=…&list=teachers              → 선생님 이름 목록
 */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.key || p.list || p.code) return apiGet_(e);
  if (p.api === 'class' || p.api === 'classes') return apiClass_(p);   // 모바일 앱 학생 모드 (이름 없음)
  if (p.view === 'class') {                          // 학생용 반 시간표 (선생님 이름 없음)
    var cinit = null;
    try { cinit = getClassView(String(p.cls || ''), 0); } catch (err) { }
    var chtml = classPageHtml_().replace('/*INIT*/null', function () { return JSON.stringify(cinit).replace(/</g, '\\u003c'); });
    return HtmlService.createHtmlOutput(chtml).setTitle('반 시간표')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
  }           // PC 프로그램용 데이터
  var init = null, bw = null;
  try { init = getView('', 0); } catch (err) { }
  try { if (init && (init.name || init.isAdmin)) bw = getBrowseWeek(0); } catch (err) { }   // 전체 보기용 이번 주 전체 시간표도 같이
  var html = teacherPageHtml_()
    .replace('/*TAB*/\'\'', function () { return JSON.stringify(p.tab === 'school' ? 'school' : ''); })
    .replace('/*INIT*/null', function () { return JSON.stringify(init).replace(/</g, '\\u003c'); })
    .replace('/*BW*/null', function () { return JSON.stringify(bw).replace(/</g, '\\u003c'); });
  return HtmlService.createHtmlOutput(html)   // 선생님용 "내 시간표" 화면 (첫 화면 데이터를 같이 실어 보냄)
    .setTitle('내 시간표')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function apiGet_(e) {
  var p = (e && e.parameter) || {};
  var s = settingsFast_();
  var codeName = '', codeAdmin = false;
  if (p.code) {
    // 선생님 PC 앱: 개인 코드로 본인을 확인하고, 그 선생님 시간표만 돌려줌
    var code = String(p.code).trim().toUpperCase();
    var me = teachersFast_().filter(function (t) { return t.code && t.code.toUpperCase() === code; })[0];
    if (!code || !me) return json_({ ok: false, error: '개인 코드가 맞지 않아요. 수업계에 확인해 주세요.' });
    codeName = me.name;
    var codeAdmin = isAdminTeacher_(me, s);
    if (p.ack) {
      try { return json_(ackFor_(codeName, p.ack)); } catch (err) { return json_({ ok: false, error: err.message }); }
    }
    if (p.school) {   // 모바일 앱 관리자: 전체 반 시간표 (관리자만)
      if (!codeAdmin) return json_({ ok: false, error: '학교 전체 시간표는 관리자만 볼 수 있어요.' });
      try {
        var tday = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
        var sfrom = /^\d{4}-\d{2}-\d{2}$/.test(p.from || '') ? p.from : mondayOf(tday);
        return json_(schoolGrid_(sfrom, Math.min(Math.max(Number(p.days) || 12, 1), 14)));
      } catch (err) { return json_({ ok: false, error: err.message }); }
    }
  } else if (!p.key || String(p.key) !== String(s['읽기 키'])) {
    return json_({ ok: false, error: '개인 코드가 필요해요.' });
  }

  var cache = CacheService.getScriptCache();
  var ver = getVersion_();
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');

  if (p.list === 'teachers' && !codeName) {
    var lk = 'L|' + ver;
    var lc = cache.get(lk);
    if (lc) return text_(lc);
    var ls = JSON.stringify({ ok: true, school: s['학교 이름'], teachers: teachersFast_().map(function (t) { return { name: t.name, subject: t.subject, homeroom: t.homeroom }; }) });
    try { cache.put(lk, ls, 600); } catch (err) { }
    return text_(ls);
  }

  var from = /^\d{4}-\d{2}-\d{2}$/.test(p.from || '') ? p.from : mondayOf(today);
  var days = Math.min(Math.max(Number(p.days) || 5, 1), 14);
  var who = codeName || String(p.teacher || '').trim();
  var ck = ['W', ver, from, days, who].join('|');
  var hit = cache.get(ck);
  if (hit) {
    if (!codeAdmin) return text_(hit);
    var ho = JSON.parse(hit);
    try { ho.admin = adminSummary_(today); } catch (err) { }
    return text_(JSON.stringify(ho));
  }

  var base = readBase_(), changes = readChanges_();
  var out = { ok: true, name: who, school: s['학교 이름'], office: s['교육청 코드'], schoolCode: String(s['학교 코드']),
              periods: Number(s['하루 교시 수']) || 7, from: from, generatedAt: new Date().toISOString(), days: [], changes: [],
              bells: bellsFor_(today, s).bells, sched: {} };
  try { out.sched = scheduleFor_(from, days); } catch (err) { }
  out.meals = mealsFor_(from, days, s);
  for (var i = 0; i < days; i++) {
    var d = addDays(from, i);
    var w = dowOf(d);
    if (w === '토' || w === '일') continue;
    var day = buildDay(d, base, changes);
    var slots = {};
    Object.keys(day.slots).forEach(function (n) {
      if (who && n !== who) return;
      slots[n] = {};
      Object.keys(day.slots[n]).forEach(function (pp) {
        slots[n][pp] = day.slots[n][pp].map(function (x) { return [x.cls, x.subject, x.room, x.status, x.type]; });
      });
    });
    var bf = bellsFor_(d, s);
    out.days.push({ date: d, dow: w, slots: slots, conflicts: who ? (day.conflicts[who] || {}) : day.conflicts, bells: bf.bells, bellNote: bf.note });
  }
  var end = addDays(from, days - 1);
  changes.forEach(function (c) {
    if (c.date < from || c.date > end) return;
    if (who && c.from !== who && c.to !== who) {
      var b = base.filter(function (x) { return x.dow === dowOf(c.date) && x.period === c.period && x.cls === c.cls; })[0];
      if (!(b && b.name === who && !c.from)) return;
    }
    out.changes.push({ date: c.date, period: c.period, cls: c.cls, type: c.type, from: c.from, to: c.to, subject: c.subject, room: c.room, status: c.status, neis: c.neis,
                       row: c.eventRow, acked: who && c.to === who ? ackHas_(c.ack, who) : null });
  });
  if (who) out.mine = mineItems_(changes, who, base).filter(function (x) { return (x.date >= from && x.date <= end) || (x.oldDate && x.oldDate >= from && x.oldDate <= end); });
  // 담임 반: 그 반의 바뀐 수업 (담임 아침 요약용)
  var meT = codeName ? teachersFast_().filter(function (x) { return x.name === codeName; })[0] : null;
  if (meT && meT.homeroom) {
    out.homeroom = meT.homeroom; out.homeChanges = [];
    changes.forEach(function (c) {
      if (c.cls !== meT.homeroom || c.date < from || c.date > end || !c.type) return;
      var b = base.filter(function (x) { return x.dow === dowOf(c.date) && x.period === c.period && x.cls === c.cls; })[0];
      var st = String(c.status || '');
      out.homeChanges.push({ date: c.date, period: c.period, type: c.type, was: b ? b.subject : '', now: c.subject || (b ? b.subject : ''), from: c.from || (b ? b.name : ''), to: c.to || '',
                             warn: st.charAt(0) === '⚠' });
    });
    out.homeChanges.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.period - b.period; });
  }
  var str = JSON.stringify(out);
  try { cache.put(ck, str, 300); } catch (err) { }
  if (codeAdmin) {
    try { out.admin = adminSummary_(today); } catch (err) { }
    return text_(JSON.stringify(out));
  }
  return text_(str);
}

function json_(o) { return text_(JSON.stringify(o)); }
function text_(s) { return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON); }

/* ======================= 학기 마감 ======================= */

function semesterLabel_() {
  var now = new Date();
  var y = Number(Utilities.formatDate(now, tz_(), 'yyyy')), m = Number(Utilities.formatDate(now, tz_(), 'M'));
  if (m >= 3 && m <= 8) return y + '-1학기';
  if (m >= 9) return y + '-2학기';
  return (y - 1) + '-2학기';   // 1~2월에 마감하면 지난해 2학기
}

/**
 * 지금 시트를 통째로 복사해 '시간표 변동 기록 ○○학기' 보관 파일을 같은 폴더에 만들고,
 * 이 시트의 변동 탭을 비웁니다. 주소·교사 메일·설정은 그대로 남아요.
 */
function closeSemester() {
  requireEditor_();
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var c = ss.getSheetByName(SH.C);
  if (!c) { ui.alert('먼저 [처음 설정하기]를 실행해 주세요.'); return; }
  var count = Math.max(c.getLastRow() - 1, 0);
  var def = '시간표 변동 기록 ' + semesterLabel_();
  var r = ui.prompt('학기 마감',
    '지금 시트 전체(기본 시간표, 변동 ' + count + '줄, 전체현황)를 복사해 보관 파일을 만들고,\n' +
    '이 시트의 변동 탭을 비워요. 선생님들이 쓰는 주소와 교사 탭의 메일·담임 반은 그대로 남아요.\n\n' +
    '보관 파일 이름:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var name = String(r.getResponseText() || '').trim() || def;

  // 1) 보관 파일 만들기 (원본과 같은 폴더)
  var file = DriveApp.getFileById(ss.getId());
  var folder = null;
  try { var it = file.getParents(); if (it.hasNext()) folder = it.next(); } catch (e) { }
  var copy = folder ? file.makeCopy(name, folder) : file.makeCopy(name);

  // 2) 보관 파일 정리: 읽기 키 지우고 보관본 표시
  try {
    var arch = SpreadsheetApp.openById(copy.getId());
    var as = arch.getSheetByName(SH.SET);
    if (as) {
      var v = as.getRange(1, 1, as.getLastRow(), 2).getValues();
      for (var i = 0; i < v.length; i++) if (v[i][0] === '읽기 키') as.getRange(i + 1, 2).setValue('(보관본이라 지웠어요)');
      as.getRange(1, 4).setValue('이 파일은 ' + Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd') + '에 만든 보관용 기록이에요. 여기서 고쳐도 선생님 화면에는 반영되지 않아요.')
        .setFontColor('#B42318').setFontWeight('bold');
    }
  } catch (e) { }

  // 3) 이 시트의 변동 탭 비우기 (입력 규칙과 체크박스는 유지)
  if (count > 0) {
    c.getRange(2, 1, count, C_HEAD.length).clearContent();
    c.getRange(2, COL.STATUS, count, 1).setFontColor('#1A1C1E');
  }
  bumpVersion_();
  refreshOverview();

  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;font-size:14px;line-height:1.7">' +
    '<p><b>학기 마감을 마쳤어요.</b></p>' +
    '<p>보관 파일: <a href="' + copy.getUrl() + '" target="_blank">' + name.replace(/</g, '&lt;') + '</a><br>' +
    '변동 ' + count + '줄을 보관하고 이 시트의 변동 탭을 비웠어요.</p>' +
    '<p>다음 할 일<br>1. 새 학기 나이스 "학기별 전체 교사 시간표"를 받아 파일 → 가져오기(새 시트 삽입)<br>' +
    '2. 시간표 관리 → 나이스 교사 시간표 가져오기<br>3. 교사 탭에 새로 오신 선생님의 학교 메일·담임 반 채우기</p></div>'
  ).setWidth(460).setHeight(300);
  ui.showModalDialog(html, '학기 마감');
}

/* ======================= 나이스 '학기별 전체 교사 시간표' 가져오기 ======================= */

/**
 * 나이스에서 받은 엑셀을 [파일 → 가져오기 → 업로드 → 새 시트 삽입]으로 올린 뒤 실행합니다.
 * 교사 탭(이름·담당 과목)과 기본시간표 탭을 채우고, 나이스 아이디가 든 원본 시트는 지울 수 있게 안내합니다.
 */
function importNeisTeacherTable() {
  requireEditor_();
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var t = ss.getSheetByName(SH.T), b = ss.getSheetByName(SH.B);
  if (!t || !b) { ui.alert('먼저 [처음 설정하기]를 실행해 주세요.'); return; }
  var src = findNeisSheet_(ss);
  if (!src) {
    ui.alert('나이스 교사 시간표 가져오기',
      '나이스에서 받은 "학기별 전체 교사 시간표" 엑셀 파일을 먼저 이 시트에 올려 주세요.\n\n' +
      '파일 → 가져오기 → 업로드 → 파일 선택 → 가져오기 위치: "새 시트 삽입"\n\n그다음 이 메뉴를 다시 눌러 주세요.', ui.ButtonSet.OK);
    return;
  }
  var parsed = parseNeisTeacherTable(src.getDataRange().getDisplayValues());
  if (!parsed.lessons.length) {
    ui.alert('수업을 찾지 못했어요. "' + src.getName() + '" 시트가 나이스의 학기별 전체 교사 시간표가 맞는지 확인해 주세요.');
    return;
  }
  var msg = '"' + src.getName() + '" 시트에서 선생님 ' + parsed.teachers.length + '명, 수업 ' + parsed.lessons.length + '개를 찾았어요.\n\n' +
    '기본시간표 탭을 이 내용으로 바꿀까요?\n교사 탭은 새 선생님만 추가하고, 이미 적어 둔 메일·담임 반은 그대로 둬요.';
  if (parsed.skipped.length) msg += '\n\n읽지 못한 칸 ' + parsed.skipped.length + '개: ' + parsed.skipped.slice(0, 3).join(' / ');
  if (parsed.duplicates.length) msg += '\n\n이름이 같은 선생님이 있어 뒤에 A, B를 붙였어요: ' + parsed.duplicates.join(', ');
  if (ui.alert('나이스 교사 시간표 가져오기', msg, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  // 교사 탭: 기존 줄은 유지, 담당 과목이 비어 있으면 채우고, 새 선생님은 아래에 추가
  var existing = t.getLastRow() > 1 ? t.getRange(2, 1, t.getLastRow() - 1, 4).getValues() : [];
  var idx = {};
  existing.forEach(function (r, i) { if (String(r[0]).trim()) idx[String(r[0]).trim()] = i; });
  var added = [];
  parsed.teachers.forEach(function (x) {
    if (idx.hasOwnProperty(x.name)) {
      if (!String(existing[idx[x.name]][1]).trim()) t.getRange(idx[x.name] + 2, 2).setValue(x.subject);
    } else added.push([x.name, x.subject, '', '']);
  });
  if (added.length) t.getRange(t.getLastRow() + 1, 1, added.length, 4).setValues(added);

  // 기본시간표 탭: 통째로 바꿈
  if (b.getLastRow() > 1) b.getRange(2, 1, b.getLastRow() - 1, 6).clearContent();
  b.getRange(2, 4, Math.max(parsed.lessons.length, MAX_ROWS), 1).setNumberFormat('@');
  b.getRange(2, 1, parsed.lessons.length, 6).setValues(parsed.lessons);

  // 하루 교시 수
  var set = ss.getSheetByName(SH.SET);
  var sv = set.getRange(1, 1, set.getLastRow(), 2).getValues();
  for (var i = 0; i < sv.length; i++) {
    if (sv[i][0] === '하루 교시 수' && Number(sv[i][1]) < parsed.maxPeriod) set.getRange(i + 1, 2).setValue(parsed.maxPeriod);
  }

  ensureTeacherCodes_();
  bumpVersion_();
  revalidateAll();

  var del = ui.alert('원본 시트 지우기',
    '가져오기를 마쳤어요. 선생님 ' + parsed.teachers.length + '명(새로 추가 ' + added.length + '명), 수업 ' + parsed.lessons.length + '개.\n\n' +
    '원본 "' + src.getName() + '" 시트에는 선생님들의 나이스 아이디가 들어 있어요. 이제 필요 없으니 지울까요? (권장)', ui.ButtonSet.YES_NO);
  if (del === ui.Button.YES) ss.deleteSheet(src);
  ss.setActiveSheet(ss.getSheetByName(SH.O));
}

function findNeisSheet_(ss) {
  var mine = [SH.SET, SH.T, SH.B, SH.C, SH.O];
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    if (mine.indexOf(sh.getName()) >= 0) continue;
    var top = sh.getRange(1, 1, Math.min(6, Math.max(sh.getLastRow(), 1)), Math.min(6, Math.max(sh.getLastColumn(), 1))).getDisplayValues();
    var flat = top.map(function (r) { return r.join(' '); }).join(' ');
    if (flat.indexOf('교사성명') >= 0 || flat.indexOf('교사 시간표') >= 0) return sh;
  }
  return null;
}

/** 나이스 '학기별 전체 교사 시간표' 값 배열 → 교사 목록과 기본시간표 줄 (순수 함수) */
function parseNeisTeacherTable(v) {
  var out = { teachers: [], lessons: [], skipped: [], duplicates: [], maxPeriod: 0 };
  var hr = -1, nameCol = -1;
  for (var i = 0; i < Math.min(12, v.length); i++) {
    for (var c = 0; c < v[i].length; c++) {
      if (String(v[i][c]).replace(/\s/g, '') === '교사성명') { hr = i; nameCol = c; break; }
    }
    if (hr >= 0) break;
  }
  if (hr < 0 || hr + 1 >= v.length) return out;
  var dayRow = v[hr], perRow = v[hr + 1];
  var dayAt = [], cur = '';
  for (c = nameCol + 1; c < dayRow.length; c++) {
    var dv = String(dayRow[c] || '').trim();
    if (/^[월화수목금토일]/.test(dv)) cur = dv.charAt(0);
    dayAt[c] = cur;
  }
  function blank(x) { return x === null || x === undefined || String(x).trim() === ''; }

  // 글자가 길어 다음 줄로 넘어간 칸 합치기.
  // 순번 칸이 있으면 순번이 빈 줄을, 없으면 이름 칸이 빈 줄을 윗줄의 이어짐으로 봅니다. (이름도 넘어갈 수 있음)
  var seqCol = (nameCol > 0 && String(dayRow[nameCol - 1]).replace(/\s/g, '') === '순번') ? nameCol - 1 : -1;
  var recs = [];
  for (var r = hr + 2; r < v.length; r++) {
    var row = v[r];
    var isNew = seqCol >= 0 ? !blank(row[seqCol]) : !blank(row[nameCol]);
    if (isNew) recs.push(row.map(function (x) { return blank(x) ? '' : String(x); }));
    else if (recs.length) {
      for (c = nameCol; c < row.length; c++) if (!blank(row[c])) recs[recs.length - 1][c] = (recs[recs.length - 1][c] || '') + String(row[c]);
    }
  }

  var seen = {};
  var subjCount = {};
  recs.forEach(function (row) {
    var raw = String(row[nameCol]).trim();
    var k = raw.lastIndexOf('(');
    var name = (k >= 0 ? raw.slice(k + 1) : raw).replace(/\)\s*$/, '').trim();   // "아이디(이름)" → 이름 (아이디는 버림)
    if (!name) return;
    if (seen[name]) {
      seen[name]++;
      if (out.duplicates.indexOf(name) < 0) out.duplicates.push(name);
      name = name + String.fromCharCode(64 + seen[name]);
    } else seen[name] = 1;
    subjCount[name] = {};
    for (var c = nameCol + 1; c < row.length; c++) {
      var cell = String(row[c] || '').replace(/\s*\n\s*/g, '').trim();
      if (!cell) continue;
      var dow = dayAt[c];
      var p = parseInt(perRow[c], 10);
      if (['월', '화', '수', '목', '금'].indexOf(dow) < 0 || !p) continue;
      cell.split(/,\s*(?=\d\s*학년)/).forEach(function (part) {
        var m = part.match(/^\s*(\d)\s*학년\s*(.+?)\((.+)\)\s*$/);
        if (!m) { out.skipped.push(dow + p + ' ' + part); return; }
        var grade = m[1], subj = m[2].trim(), inner = m[3].trim();
        var cls = /^\d+$/.test(inner) ? grade + '-' + Number(inner) : grade + '학년 ' + inner;  // 숫자면 반, 아니면 이동수업 강의실
        out.lessons.push([name, dow, p, cls, subj, /^\d+$/.test(inner) ? '' : inner]);
        if (p > out.maxPeriod) out.maxPeriod = p;
        if (!/활동|자치|동아리/.test(subj)) subjCount[name][subj] = (subjCount[name][subj] || 0) + 1;
      });
    }
  });
  Object.keys(subjCount).forEach(function (n) {
    var best = '', cnt = 0;
    Object.keys(subjCount[n]).forEach(function (s) { if (subjCount[n][s] > cnt) { best = s; cnt = subjCount[n][s]; } });
    out.teachers.push({ name: n, subject: best });
  });
  return out;
}

/* ======================= 예시 데이터 ======================= */

function fillSample() {
  requireEditor_();
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var t = ss.getSheetByName(SH.T), b = ss.getSheetByName(SH.B), c = ss.getSheetByName(SH.C);
  if (!t || !b || !c) { ui.alert('먼저 [처음 설정하기]를 실행해 주세요.'); return; }
  if (t.getLastRow() > 1 || b.getLastRow() > 1) {
    var r = ui.alert('예시 데이터', '교사나 기본시간표 탭에 이미 내용이 있어요. 그 아래에 예시를 덧붙일까요?', ui.ButtonSet.YES_NO);
    if (r !== ui.Button.YES) return;
  }
  var T = [
    ['예시 김선생', '확률과 통계', '', '2-3'], ['예시 이선생', '영어Ⅱ', '', ''], ['예시 박선생', '문학', '', ''],
    ['예시 최선생', '화학 반응의 세계', '', ''], ['예시 정선생', '데이터 과학', '', '2-1'], ['예시 한선생', '음악 연주와 창작', '', '']
  ];
  t.getRange(t.getLastRow() + 1, 1, T.length, 4).setValues(T);
  // 심인고 2학년 3반 실제 나이스 시간표(10/19~23)를 예시 선생님께 나눠 배정
  var who = { '확률과 통계': '예시 김선생', '미적분Ⅱ': '예시 김선생', '영어Ⅱ': '예시 이선생', '문학': '예시 박선생',
              '화학 반응의 세계': '예시 최선생', '전자기와 양자': '예시 최선생', '데이터 과학': '예시 정선생', '한국지리 탐구': '예시 정선생',
              '음악 연주와 창작': '예시 한선생', '스포츠 생활2': '예시 한선생', '동아리활동': '예시 김선생' };
  var week = {
    '월': ['스포츠 생활2', '영어Ⅱ', '화학 반응의 세계', '한국지리 탐구', '음악 연주와 창작'],
    '화': ['문학', '화학 반응의 세계', '영어Ⅱ', '미적분Ⅱ', '데이터 과학'],
    '수': ['한국지리 탐구', '전자기와 양자', '확률과 통계', '미적분Ⅱ', '', '', '동아리활동'],
    '목': ['데이터 과학', '데이터 과학', '음악 연주와 창작', '영어Ⅱ', '스포츠 생활2'],
    '금': ['전자기와 양자', '문학', '확률과 통계', '한국지리 탐구', '영어Ⅱ']
  };
  var rows = [];
  Object.keys(week).forEach(function (d) {
    week[d].forEach(function (subj, i) { if (subj) rows.push([who[subj], d, i + 1, '2-3', subj, '']); });
  });
  rows.push(['예시 김선생', '월', 6, '2-1', '확률과 통계', '']);
  rows.push(['예시 이선생', '수', 5, '2-5', '영어Ⅱ', '어학실']);
  rows.push(['예시 박선생', '수', 6, '2-1', '문학', '']);
  b.getRange(b.getLastRow() + 1, 1, rows.length, 6).setValues(rows);

  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var mon = mondayOf(today);
  var thu = ymdToUtc(addDays(mon, 3));
  var thuLocal = new Date(thu.getUTCFullYear(), thu.getUTCMonth(), thu.getUTCDate());
  var start = c.getLastRow() + 1;
  c.getRange(start, COL.CLS, 1, 1).setNumberFormat('@');
  c.getRange(start, 1, 1, 9).setValues([['교체', '2-3', thuLocal, 3, thuLocal, 4, '', '', '예시: 3·4교시 맞바꿈']]);
  bumpVersion_();
  validateAll_();
  refreshOverview();
  ss.toast('예시 데이터를 넣었어요. 전체현황 탭 날짜를 이번 주 목요일로 바꿔 보세요.', '시간표 관리', 8);
}

/* ======================= 선생님용 "내 시간표" 화면 ======================= */

/** 지금 접속한 사람: 학교 계정 메일 → 교사 탭 이름. 관리자는 다른 선생님 화면을 미리 볼 수 있음 */
function whoAmI_() {
  var email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
  var owner = '';
  try { owner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
  var s = settingsFast_();
  var admins = String(s['관리자 메일'] || '').toLowerCase().split(/[,\s]+/).filter(String);
  var isAdmin = !!email && (email === owner || admins.indexOf(email) >= 0);
  var me = teachersFast_().filter(function (t) { return t.email && t.email.toLowerCase() === email; })[0];
  if (me && isAdminSubject_(me.subject)) isAdmin = true;
  return { email: email, name: me ? me.name : '', isAdmin: isAdmin };
}
/** 교사 탭 담당 과목이 교장·교감이면 관리자 */
function isAdminSubject_(subject) { return /교장|교감/.test(String(subject || '')); }
/** 개인 코드로 들어온 선생님이 관리자인지 (관리자 메일·시트 주인·교장/교감) */
function isAdminTeacher_(t, s) {
  if (!t) return false;
  if (isAdminSubject_(t.subject)) return true;
  var email = String(t.email || '').toLowerCase();
  if (!email) return false;
  var owner = '';
  try { owner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { }
  var admins = String(s['관리자 메일'] || '').toLowerCase().split(/[,\s]+/).filter(String);
  return email === owner || admins.indexOf(email) >= 0;
}
/**
 * 모바일 앱 관리자용: 날짜별 전체 반 시간표. 반마다 교시별 [과목, 종류, 유형, 수업 선생님(바뀐 칸은 들어간 선생님), 원래 선생님, 미확인]
 * 종류: n 그대로 · c 바뀜 · x 수업 없음 · m 선택(이동) 수업
 */
function schoolGrid_(from, days) {
  var cache = CacheService.getScriptCache(), ck = ['SG', getVersion_(), from, days].join('|');
  try { var hit = cache.get(ck); if (hit) return JSON.parse(hit); } catch (e) { }
  var s = settingsFast_(), base = readBase_(), atomics = expandEvents_(readEvents_(), base).atomics;
  var byRow = {};
  atomics.forEach(function (a) { byRow[a.row] = a; });
  var classes = allClasses_(base), isRoom = {};
  classes.forEach(function (c) { if (!/^\d+-\d+$/.test(c)) isRoom[c] = 1; });
  var periods = Number(s['하루 교시 수']) || 7;
  var out = { ok: true, from: from, periods: periods, classes: classes, days: [] };
  for (var i = 0; i < days; i++) {
    var d = addDays(from, i), dow = dowOf(d);
    if (dow === '토' || dow === '일') continue;
    var day = buildDay(d, base, atomics), grid = {};
    classes.forEach(function (c) { grid[c] = {}; });
    var mv = {};   // 학년별 이동 수업 있는 교시
    Object.keys(day.slots).forEach(function (n) {
      Object.keys(day.slots[n]).forEach(function (p) {
        day.slots[n][p].forEach(function (e) {
          if (isRoom[e.cls] && e.status !== 'removed') mv[gradeOf_(e.cls) + '|' + p] = 1;
          if (!grid[e.cls]) return;
          var cell = grid[e.cls][p] = grid[e.cls][p] || { live: [], gone: [] };
          (e.status === 'removed' ? cell.gone : cell.live).push({ s: e.subject, n: n, st: e.status, t: e.type, row: e.row });
        });
      });
    });
    var rows = {};
    classes.forEach(function (c) {
      var r = [], g = gradeOf_(c);
      for (var p = 1; p <= periods; p++) {
        var cell = grid[c][p];
        if (!cell) { r.push(!isRoom[c] && mv[g + '|' + p] ? ['선택', 'm'] : null); continue; }
        var add = cell.live.filter(function (x) { return x.st === 'added'; });
        if (add.length) {
          var a = add[0], at = byRow[a.row] || {};
          r.push([cell.live.map(function (x) { return x.s; }).join(', '), 'c', a.t, a.n,
                  cell.gone.map(function (x) { return x.n; }).join(', '), at.ack !== undefined && !ackHas_(at.ack, a.n) ? 1 : 0]);
        } else if (cell.live.length) r.push([cell.live.map(function (x) { return x.s; }).join(', '), 'n', '', cell.live.map(function (x) { return x.n; }).join(', ')]);
        else r.push([cell.gone.map(function (x) { return x.s; }).join(', '), 'x', '', '', cell.gone.map(function (x) { return x.n; }).join(', ')]);
      }
      rows[c] = r;
    });
    out.days.push({ date: d, dow: dow, rows: rows });
  }
  try { cache.put(ck, JSON.stringify(out), 300); } catch (e) { }
  return out;
}

/** PC 앱 관리자용 학교 요약 (오늘 변동 목록 + 이번 주 건수). 모든 관리자가 같은 캐시를 씀 */
function adminSummary_(today) {
  var cache = CacheService.getScriptCache(), ck = ['AS', getVersion_(), today].join('|');
  try { var hit = cache.get(ck); if (hit) return JSON.parse(hit); } catch (e) { }
  var events = readEvents_(), exp = expandEvents_(events, readBase_());
  var mon = mondayOf(today), fri = addDays(mon, 4);
  var out = { date: today, todayCount: 0, week: 0, unacked: 0, warn: 0, neisTodo: 0, today: [] };
  events.forEach(function (ev) {
    var inWeek = (ev.date >= mon && ev.date <= fri) || (ev.date2 && ev.date2 >= mon && ev.date2 <= fri);
    if (!inWeek) return;
    var st = exp.err[ev.row] || ev.status || '';
    var warn = st.charAt(0) === '⚠';
    out.week++;
    if (warn) out.warn++;
    if (!ev.neis) out.neisTodo++;
    var need = ackNeed_(exp.atomics, ev.row);
    var miss = need.filter(function (n) { return !ackHas_(ev.ack, n); });
    var last = ev.date2 && ev.date2 > ev.date ? ev.date2 : ev.date;
    if (!warn && miss.length && last >= today) out.unacked++;
    if (ev.date === today || ev.date2 === today) {
      out.todayCount++;
      var inf = exp.info[ev.row] || {};
      out.today.push({ period: ev.period, cls: ev.cls, type: ev.type, desc: inf.desc || '', warn: warn, miss: miss });
    }
  });
  out.today.sort(function (a, b) { return a.period - b.period; });
  try { cache.put(ck, JSON.stringify(out), 300); } catch (e) { }
  return out;
}

/** 여러 주를 한 번에 (미리 받아 두기용). offsets 예: [-1, 1] */
function getViews(offsets) {
  var out = {};
  (offsets || []).slice(0, 3).forEach(function (o) {
    o = Math.max(-30, Math.min(30, Number(o) || 0));
    out[o] = getView('', o);
  });
  return out;
}

/** 화면에서 google.script.run 으로 부르는 함수 */
function getView(asName, offset) {
  var who = whoAmI_();
  var s = settingsFast_();
  var teachers = teachersFast_();
  var name = who.name;
  // 다른 선생님 화면 미리보기는 없앴어요. 누구든 자기 시간표만 볼 수 있어요.
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var mon = addDays(mondayOf(today), 7 * (Number(offset) || 0));
  var cache = CacheService.getScriptCache();
  var vk = ['V', getVersion_(), today, mon, name, who.isAdmin ? 'a' : 'u'].join('|');
  if (name) {
    var hit = cache.get(vk);
    if (hit) { var hv = JSON.parse(hit); hv.now = Utilities.formatDate(new Date(), tz_(), 'HH:mm'); hv.email = who.email; hv.myName = who.name; return hv; }
  }
  var res = {
    ok: true, school: String(s['학교 이름'] || ''), periods: Number(s['하루 교시 수']) || 7,
    email: who.email, isAdmin: who.isAdmin, myName: who.name, name: name,
    teachers: [],
    today: today, mon: mon, now: Utilities.formatDate(new Date(), tz_(), 'HH:mm'),
    subject: '', homeroom: '', days: [], changes: [], homeChanges: [],
    bells: bellsFor_(today, s).bells, sched: {}
  };
  try { res.sched = scheduleFor_(mon, 5); } catch (e) { }
  if (!name) return res;
  var t = teachers.filter(function (x) { return x.name === name; })[0];
  if (t) { res.subject = t.subject; res.homeroom = t.homeroom; }

  var base = readBase_(), changes = readChanges_();
  for (var i = 0; i < 5; i++) {
    var d = addDays(mon, i);
    var day = buildDay(d, base, changes);
    var mine = day.slots[name] || {};
    var slots = {};
    Object.keys(mine).forEach(function (p) {
      slots[p] = mine[p].map(function (x) { return { cls: x.cls, subject: x.subject, room: x.room, status: x.status, type: x.type }; });
    });
    var bf = bellsFor_(d, s);
    res.days.push({ date: d, dow: dowOf(d), slots: slots, conflicts: day.conflicts[name] || {}, bells: bf.bells, bellNote: bf.note });
  }
  var end = addDays(mon, 4);
  changes.forEach(function (c) {
    if (c.date < mon || c.date > end || !c.type) return;
    var owner = c.from;
    if (!owner) {
      var b = base.filter(function (x) { return x.dow === dowOf(c.date) && x.period === c.period && x.cls === c.cls; })[0];
      owner = b ? b.name : '';
    }
    var item = { date: c.date, dow: dowOf(c.date), period: c.period, cls: c.cls, type: c.type, from: owner, to: c.to,
                 subject: c.subject, room: c.room, warn: c.status.charAt(0) === '⚠', row: c.eventRow,
                 acked: c.to === name ? ackHas_(c.ack, name) : null };
    if (owner === name || c.to === name) res.changes.push(item);
    if (res.homeroom && c.cls === res.homeroom) res.homeChanges.push(item);
  });
  var sortFn = function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.period - b.period; };
  res.changes.sort(sortFn); res.homeChanges.sort(sortFn);
  res.mine = mineItems_(changes, name, base).filter(function (x) { return (x.date >= mon && x.date <= end) || (x.oldDate && x.oldDate >= mon && x.oldDate <= end); });
  res.mine.forEach(function (x) { x.dow = dowOf(x.date); });
  try { cache.put(vk, JSON.stringify(res), 300); } catch (e) { }
  return res;
}

/** 여러 날의 급식 (모바일 앱 아래쪽 급식 카드용) */
function mealsFor_(from, days, s) {
  var out = {}, seen = {};
  for (var i = 0; i < days; i++) {
    var d = addDays(from, i), mon = mondayOf(d);
    if (dowOf(d) === '토' || dowOf(d) === '일' || seen[mon]) continue;
    seen[mon] = 1;
    try { var w = getMealsWeek_(mon, s); Object.keys(w).forEach(function (k) { out[k] = w[k]; }); } catch (e) { }
  }
  return out;
}

/** 나이스 급식(중식) 한 주. 6시간 캐시 */
function getMealsWeek_(mon, s) {
  var office = String(s['교육청 코드'] || ''), school = String(s['학교 코드'] || '');
  if (!office || !school) return {};
  var cache = CacheService.getScriptCache();
  var ck = 'M|' + office + school + mon;
  var hit = cache.get(ck);
  if (hit) return JSON.parse(hit);
  var q = ['Type=json', 'ATPT_OFCDC_SC_CODE=' + office, 'SD_SCHUL_CODE=' + school, 'MMEAL_SC_CODE=2',
           'MLSV_FROM_YMD=' + mon.replace(/-/g, ''), 'MLSV_TO_YMD=' + addDays(mon, 4).replace(/-/g, '')];
  var key = String(s['나이스 인증키'] || '').trim();
  if (key) q.push('KEY=' + encodeURIComponent(key), 'pSize=100');
  var r = UrlFetchApp.fetch('https://open.neis.go.kr/hub/mealServiceDietInfo?' + q.join('&'), { muteHttpExceptions: true });
  var j = JSON.parse(r.getContentText());
  var out = {};
  if (j.mealServiceDietInfo) {
    (j.mealServiceDietInfo[1].row || []).forEach(function (row) {
      var d = String(row.MLSV_YMD);
      var ymd = d.slice(0, 4) + '-' + d.slice(4, 6) + '-' + d.slice(6, 8);
      out[ymd] = {
        cal: String(row.CAL_INFO || ''),
        dishes: String(row.DDISH_NM || '').split(/<br\s*\/?>/).map(function (x) {
          x = x.trim();
          var m = x.match(/^(.*?)\s*\(([\d.]+)\)\s*$/);
          return m ? [m[1].trim(), m[2].replace(/\.$/, '').split('.').join('·')] : [x, ''];
        }).filter(function (x) { return x[0]; })
      };
    });
  }
  try { cache.put(ck, JSON.stringify(out), 6 * 3600); } catch (e) { }
  return out;
}

/** 관리자(교장·교감·수업계)용 학교 전체 보기. 설정 탭 "관리자 메일"에 적힌 계정만 */
function getSchoolView(date) {
  var who = whoAmI_();
  if (!who.isAdmin) throw new Error('학교 전체 보기는 관리자만 볼 수 있어요.');
  var s = settingsFast_();
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var d = /^\d{4}-\d{2}-\d{2}$/.test(String(date || '')) ? String(date) : today;
  if (dowOf(d) === '토') d = addDays(d, 2);
  if (dowOf(d) === '일') d = addDays(d, 1);
  var mon = mondayOf(d), fri = addDays(mon, 4);
  var cache = CacheService.getScriptCache();
  var ck = ['S', getVersion_(), d, today].join('|');
  var hit = cache.get(ck);
  if (hit) { var hv = JSON.parse(hit); hv.now = Utilities.formatDate(new Date(), tz_(), 'HH:mm'); return hv; }

  var teachers = teachersFast_(), base = readBase_(), events = readEvents_();
  var exp = expandEvents_(events, base);
  var periods = Number(s['하루 교시 수']) || 7;
  var list = [], cnt = { total: 0, swap: 0, cover: 0, merge: 0, warn: 0, neisTodo: 0, unacked: 0 };
  events.forEach(function (ev) {
    var inWeek = (ev.date >= mon && ev.date <= fri) || (ev.date2 && ev.date2 >= mon && ev.date2 <= fri);
    if (!inWeek) return;
    var inf = exp.info[ev.row] || {};
    var st = exp.err[ev.row] || ev.status || '';
    var warn = st.charAt(0) === '⚠';
    var need = ackNeed_(exp.atomics, ev.row);
    var ack = need.map(function (n) { return { name: n, ok: ackHas_(ev.ack, n) }; });
    list.push({ date: ev.date, dow: dowOf(ev.date), period: ev.period, cls: ev.cls, type: ev.type,
                orig: inf.orig || '', desc: inf.desc || '', memo: ev.memo, neis: ev.neis, warn: warn, status: st, ack: ack,
                lines: (inf.lines || []).map(function (l) { var a = ack.filter(function (k) { return k.name === l.name; })[0]; return { name: l.name, text: l.text, subj: l.subj || '', dim: !!l.dim, ok: a ? a.ok : null }; }) });
    if (!warn && ack.some(function (a) { return !a.ok; })) cnt.unacked++;
    cnt.total++;
    if (ev.type === '교체') cnt.swap++; else if (ev.type === '보강') cnt.cover++; else if (ev.type === '합반') cnt.merge++;
    if (warn) cnt.warn++;
    if (!ev.neis) cnt.neisTodo++;
  });
  list.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.period - b.period; });

  var day = buildDay(d, base, exp.atomics);
  var names = teachers.map(function (x) { return x.name; });
  Object.keys(day.slots).forEach(function (n) { if (names.indexOf(n) < 0) names.push(n); });
  var rows = names.map(function (n) {
    var cells = [], changed = false;
    for (var p = 1; p <= periods; p++) {
      var l = ((day.slots[n] || {})[p]) || [];
      cells.push(l.map(function (e) { return { cls: e.cls, subject: e.subject, status: e.status, type: e.type }; }));
      if (l.some(function (e) { return e.status !== 'normal'; })) changed = true;
    }
    return { name: n, cells: cells, changed: changed, conflicts: day.conflicts[n] || {} };
  });
  var month = d.slice(0, 7), mc = {};
  exp.atomics.forEach(function (a) {
    if (a.date.slice(0, 7) === month && a.to && (a.type === '보강' || a.type === '합반')) mc[a.to] = (mc[a.to] || 0) + 1;
  });
  var monthList = Object.keys(mc).map(function (n) { return { name: n, count: mc[n] }; })
    .sort(function (a, b) { return b.count - a.count || (a.name < b.name ? -1 : 1); });
  var sched = {};
  try { sched = scheduleFor_(mon, 5); } catch (e) { }
  var res = { ok: true, school: String(s['학교 이름'] || ''), date: d, dow: dowOf(d), today: today, mon: mon, periods: periods, sched: sched,
              counts: cnt, list: list, rows: rows, month: month, monthList: monthList,
              now: Utilities.formatDate(new Date(), tz_(), 'HH:mm') };
  try { cache.put(ck, JSON.stringify(res), 300); } catch (e) { }
  return res;
}

/* ======================= 학생용 반 시간표 ======================= */
/** 반 시간표 + 그 주 변동. 선생님 이름은 넣지 않음 (누구나 볼 수 있는 화면) */
function getClassView(cls, offset) {
  var s = settingsFast_(), base = readBase_();
  var classes = [];
  base.forEach(function (b) { if (/^\d+-\d+$/.test(b.cls) && classes.indexOf(b.cls) < 0) classes.push(b.cls); });
  classes.sort(clsSort_);
  cls = normCls(cls || '');
  if (classes.indexOf(cls) < 0) cls = '';
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var mon = addDays(mondayOf(today), 7 * Math.max(-20, Math.min(20, Number(offset) || 0)));
  var periods = Number(s['하루 교시 수']) || 7;
  var res = { ok: true, school: String(s['학교 이름'] || ''), classes: classes, cls: cls, today: today, mon: mon, periods: periods,
              bells: bellsFor_(today, s).bells, days: [], changes: [], sched: {}, now: Utilities.formatDate(new Date(), tz_(), 'HH:mm') };
  if (!cls) return res;
  var cache = CacheService.getScriptCache(), ck = ['CV', getVersion_(), cls, mon, today].join('|');
  try { var hit = cache.get(ck); if (hit) { var hv = JSON.parse(hit); hv.now = res.now; return hv; } } catch (e) { }
  var atomics = expandEvents_(readEvents_(), base).atomics;
  var grade = cls.split('-')[0];
  for (var i = 0; i < 5; i++) {
    var d = addDays(mon, i), dow = dowOf(d), day = buildDay(d, base, atomics), slots = {};
    for (var p = 1; p <= periods; p++) {
      var live = [], gone = [];
      Object.keys(day.slots).forEach(function (n) {
        ((day.slots[n] || {})[p] || []).forEach(function (e) {
          if (e.cls !== cls) return;
          (e.status === 'removed' ? gone : live).push(e);
        });
      });
      var items = [], seen = {};
      live.forEach(function (e) {
        var k = e.status === 'added' ? 'c' : 'n', key = k + e.subject;
        if (seen[key]) return; seen[key] = 1;
        items.push({ s: e.subject, r: e.room || '', k: k, t: k === 'c' ? e.type : '' });
      });
      var was = gone.map(function (e) { return e.subject; }).filter(function (x, j, a) { return a.indexOf(x) === j; }).join(', ');
      if (!items.length && gone.length) items.push({ s: was, r: '', k: 'x', t: '' });
      if (!items.length) {
        var mv = base.some(function (b) { return b.dow === dow && b.period === p && b.cls.indexOf(grade + '학년') === 0; });
        if (mv) items.push({ s: '선택 과목', r: '', k: 'm', t: '' });
      }
      slots[p] = { items: items, was: was };
      var ch = items.filter(function (x) { return x.k === 'c'; });
      if (ch.length || (items.length && items[0].k === 'x'))
        res.changes.push({ date: d, dow: dow, period: p, type: ch.length ? ch[0].t : '', now: ch.map(function (x) { return x.s; }).join(', '), was: was });
    }
    var bf = bellsFor_(d, s);
    res.days.push({ date: d, dow: dow, slots: slots, bells: bf.bells, bellNote: bf.note });
  }
  try { res.sched = scheduleFor_(mon, 5); } catch (e) { }
  try { cache.put(ck, JSON.stringify(res), 300); } catch (e) { }
  return res;
}
/** 모바일 앱 학생 모드용 JSON: ?api=classes → 반 목록, ?api=class&cls=2-3 → 이번 주+다음 주 */
function apiClass_(p) {
  try {
    var a = getClassView(String(p.cls || ''), 0);
    if (p.api === 'classes' || !a.cls) return json_({ ok: true, school: a.school, classes: a.classes, cls: a.cls });
    var b = getClassView(a.cls, 1);
    var sched = {};
    Object.keys(a.sched || {}).forEach(function (k) { sched[k] = a.sched[k]; });
    Object.keys(b.sched || {}).forEach(function (k) { sched[k] = b.sched[k]; });
    return json_({ ok: true, school: a.school, cls: a.cls, classes: a.classes, today: a.today, mon: a.mon, periods: a.periods,
                   bells: a.bells, days: a.days.concat(b.days), changes: a.changes.concat(b.changes), sched: sched,
                   meals: mealsFor_(a.mon, 12, settingsFast_()), generatedAt: new Date().toISOString() });
  } catch (err) { return json_({ ok: false, error: err.message }); }
}
function getClassViews(cls, offsets) {
  var out = {};
  (offsets || []).slice(0, 3).forEach(function (o) { o = Math.max(-20, Math.min(20, Number(o) || 0)); out[o] = getClassView(cls, o); });
  return out;
}
/** 메뉴: 학생용 반 시간표 주소 */
function showClassUrl() {
  requireEditor_();
  var url = String(readSettings_()['PC 앱 주소'] || '').trim();
  if (!url) { try { url = ScriptApp.getService().getUrl(); } catch (e) { } }
  var ui = SpreadsheetApp.getUi();
  if (!url) { ui.alert('설정 탭 "PC 앱 주소"(액세스: 모든 사용자인 배포 주소)를 먼저 넣어 주세요.'); return; }
  url = url.replace(/\?.*$/, '');
  ui.alert('학생용 반 시간표 주소',
    '모든 반:\n' + url + '?view=class\n\n특정 반으로 바로 열기 (예: 2-3):\n' + url + '?view=class&cls=2-3\n\n' +
    '선생님 이름, 메모 같은 개인정보는 나오지 않아요. 반별 시간표와 바뀐 과목, 학사일정만 보여요.\n' +
    'QR 코드로 만들어 교실에 붙이거나 학급 단톡방에 올리면 돼요.', ui.ButtonSet.OK);
}

function classPageHtml_() {
  return String.raw`<!doctype html><html lang="ko"><head><meta charset="utf-8">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;700&display=swap">
<style>
:root{--bg:#F6F6F3;--surface:#FFFFFF;--line:#E2E2DD;--line-soft:#EDEDE8;--fg:#1A1C1E;--muted:#5F6368;--faint:#8A8F94;
--accent:#E8590C;--chg-bg:#FFF1E7;--chg-fg:#9A3412;--info-bg:#E3EBFF;--info-fg:#1E3A8A;--info-line:#3B6FD8;--today-bg:#EEF3FF;
--off-bg:#F1F1EC;--off-line:#A3A3A0;--bad-bg:#FBE4E6;--bad-fg:#9F1239}
@media (prefers-color-scheme: dark){:root{--bg:#121314;--surface:#1C1E20;--line:#2E3134;--line-soft:#26292C;--fg:#ECEDEE;--muted:#A2A7AC;--faint:#80858A;
--accent:#FF7A33;--chg-bg:#33200F;--chg-fg:#FFB48A;--info-bg:#1E2A44;--info-fg:#A9C1FF;--info-line:#6E93E8;--today-bg:#1A2233;--off-bg:#232527;--off-line:#5C6064;--bad-bg:#3A1620;--bad-fg:#FDA4AF;color-scheme:dark}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:"Noto Sans KR","Malgun Gothic",system-ui,sans-serif;font-size:15px;line-height:1.5}
button,select{font-family:inherit;color:inherit}
.wrap{max-width:980px;margin:0 auto;padding:16px 16px 40px}
header{display:flex;flex-wrap:wrap;align-items:flex-end;justify-content:space-between;gap:10px;margin-bottom:12px}
h1{margin:0;font-size:24px;letter-spacing:-.02em}.sub{font-size:13px;color:var(--muted)}
.tools{display:flex;flex-wrap:wrap;gap:6px;align-items:center}
.btn,select{min-height:40px;border:1px solid var(--line);background:var(--surface);border-radius:10px;padding:0 12px;font-size:14px;cursor:pointer}
.grid2{display:grid;grid-template-columns:minmax(0,5fr) minmax(0,7fr);gap:14px;align-items:start}
@media (max-width:820px){.grid2{grid-template-columns:minmax(0,1fr)}}
.stack{display:flex;flex-direction:column;gap:14px;min-width:0}
.card{background:var(--surface);border:1px solid var(--line);border-radius:18px;padding:14px 16px;display:flex;flex-direction:column;gap:8px;min-width:0}
.head{display:flex;align-items:center;gap:8px;flex-wrap:wrap}.title{font-size:16px;font-weight:700}.right{margin-left:auto}
.count{font-size:12px;font-weight:700;color:#fff;background:var(--accent);border-radius:999px;padding:1px 9px}
.nav{min-width:34px;min-height:32px;border:1px solid var(--line);background:var(--surface);border-radius:9px;cursor:pointer;font-size:13px;padding:0 8px}
.chg{display:flex;gap:10px;align-items:center;padding:10px 12px;border-radius:14px;background:var(--chg-bg);border:1.5px solid var(--accent)}
.chg .m{font-weight:700}.chg .s{font-size:13px;color:var(--chg-fg)}
.tag{flex:none;font-size:11px;font-weight:700;border-radius:6px;padding:3px 8px;color:#fff;background:var(--accent)}
.row{display:flex;align-items:center;gap:10px;min-height:44px;padding:2px 8px;border-radius:10px}
.row .p{width:48px;flex:none;font-size:13px;font-weight:700;color:var(--muted)}.row .p small{display:block;font-size:10.5px;font-weight:400;color:var(--faint);line-height:1.1}
.row .t{flex:1;min-width:0}.row .t small{color:var(--muted);margin-left:6px}
.row.c{background:var(--chg-bg)}.row.c .t{font-weight:700;color:var(--chg-fg)}.row.c .t s{font-weight:400;color:var(--faint);margin-right:6px}
.row.m .t,.off{color:var(--faint)}.row.now{outline:2px solid var(--info-line);outline-offset:-2px;background:var(--info-bg)}
.next{line-height:1.6;padding:9px 12px;border-radius:12px;background:var(--info-bg);color:var(--info-fg);font-size:14px}
.band{display:flex;flex-wrap:wrap;gap:6px}.band span{font-size:12.5px;font-weight:700;border-radius:8px;padding:3px 9px;background:var(--today-bg);color:var(--info-fg)}.band span.off{background:var(--bad-bg);color:var(--bad-fg)}
.scroll{overflow-x:auto}
table.g{border-collapse:separate;border-spacing:4px;width:100%;table-layout:fixed}
table.g th{font-size:13px;color:var(--muted);font-weight:700;padding:4px 0;border-radius:9px;cursor:pointer}table.g th.today{background:var(--fg);color:var(--bg)}table.g th.sel{box-shadow:inset 0 -3px 0 var(--accent)}
table.g th.plh{width:26px;cursor:default}
.evm{display:block;font-size:10.5px;color:var(--info-fg);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.evm.off{color:var(--bad-fg)}th.today .evm{color:inherit}
table.g td{height:54px;border-radius:9px;border:1px solid var(--line-soft);text-align:center;vertical-align:middle;font-size:12.5px;line-height:1.3;padding:3px;word-break:keep-all}
td.pl{border:0!important;color:var(--muted);font-weight:700}td.empty{border-style:dashed!important}td.m{color:var(--faint);border-style:dashed!important}
td.c{background:var(--chg-bg);border:1.5px solid var(--accent)!important;color:var(--chg-fg);font-weight:700}td.c small{display:block;font-size:10px;font-weight:400}
@media (max-width:520px){table.g{border-spacing:2px}table.g td{height:50px;font-size:11.5px;padding:2px 1px}th.plh{width:16px}}
.empty-note{color:var(--muted);margin:0}.status{font-size:12px;color:var(--muted);margin-top:14px}
.notice{padding:18px;border-radius:16px;background:var(--surface);border:1px solid var(--line);line-height:1.7}
.pick{display:flex;flex-wrap:wrap;gap:6px}.pick button{min-width:64px;min-height:44px;border:1px solid var(--line);background:var(--surface);border-radius:12px;font-size:15px;font-weight:700;cursor:pointer}
.pick h3{width:100%;margin:10px 0 2px;font-size:14px;color:var(--muted)}
</style></head><body><div class="wrap" id="app"><p class="sub">불러오는 중이에요...</p></div>
<script>
var S={cls:'',offset:0,dsel:'',wk:{},data:null,busy:0};var FRESH=300000;
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function md(y){return y.slice(5).replace('-','/');}
function addDays(ymd,n){var p=ymd.split('-');return new Date(Date.UTC(+p[0],+p[1]-1,+p[2]+n)).toISOString().slice(0,10);}
function now(){return Date.now();}
function store(k,v){try{if(v==null)localStorage.removeItem(k);else localStorage.setItem(k,v);}catch(e){}}
function stored(k){try{return localStorage.getItem(k)||'';}catch(e){return '';}}
function fail(e){document.getElementById('app').innerHTML='<div class="notice">불러오지 못했어요. 잠시 뒤 다시 열어 주세요.<br><span class="sub">'+esc(e&&e.message)+'</span></div>';}
function key(c,o){return c+'|'+o;}
function show(d){S.data=d;render();}
function load(){var c=S.cls,o=S.offset,k=key(c,o),x=S.wk[k];
 if(x&&now()-x.t<FRESH){show(x.d);prefetch();return;}
 if(x)show(x.d);S.busy=1;busy();
 google.script.run.withSuccessHandler(function(d){S.wk[k]={d:d,t:now()};S.busy=0;busy();if(S.cls===c&&S.offset===o)show(d);prefetch();}).withFailureHandler(function(e){S.busy=0;busy();if(!S.data)fail(e);}).getClassView(c,o);}
function prefetch(){if(!S.cls)return;var c=S.cls,need=[S.offset-1,S.offset+1].filter(function(o){var x=S.wk[key(c,o)];return !x||now()-x.t>=FRESH;});if(!need.length)return;
 google.script.run.withSuccessHandler(function(m){Object.keys(m).forEach(function(o){S.wk[key(c,o)]={d:m[o],t:now()};});}).withFailureHandler(function(){}).getClassViews(c,need);}
function busy(){var b=document.getElementById('busy');if(b)b.style.visibility=S.busy?'visible':'hidden';}
function pickCls(c){S.cls=c;S.offset=0;S.dsel='';store('tt-cls',c);load();}
function changeCls(){S.cls='';store('tt-cls',null);render();}
function go(n){S.offset=n===0?0:S.offset+n;load();}
function hm(s){var a=String(s).split(':');return (+a[0])*60+(+a[1]);}
function nowP(b){if(!b||!b.length)return null;var n=new Date(),m=n.getHours()*60+n.getMinutes();for(var i=0;i<b.length;i++)if(m>=hm(b[i].s)&&m<hm(b[i].e))return b[i];return null;}
function its(day,p){return ((day.slots[p]||{}).items)||[];}
function label(L){return L.map(function(x){return esc(x.s);}).join(', ');}
function nextLine(day,d){var b=day.bells||d.bells||[];if(!b.length)return '';var n=new Date(),m=n.getHours()*60+n.getMinutes(),cur=nowP(b),h='';
 if(cur){var L=its(day,cur.p);h='지금 <b>'+cur.p+'교시</b> · '+(L.length?label(L):'수업 없음')+' ('+cur.e+'까지)';}
 for(var i=0;i<b.length;i++){if(hm(b[i].s)>m&&its(day,b[i].p).length){var l=hm(b[i].s)-m;var s2='다음 <b>'+b[i].p+'교시 '+label(its(day,b[i].p))+'</b> · '+b[i].s+' ('+(l>=60?Math.floor(l/60)+'시간 '+(l%60)+'분':l+'분')+' 뒤)';h=h?h+'<br>'+s2:s2;break;}}
 if(!h&&m>hm(b[b.length-1].e))h='오늘 수업이 모두 끝났어요.';
 return h?'<div class="next">'+h+'</div>':'';}
function band(sc,date){var L=(sc||{})[date];if(!L||!L.length)return '';return '<div class="band">'+L.map(function(x){return '<span class="'+(x.off?'off':'')+'">'+esc(x.n)+(x.g?' ('+esc(x.g)+')':'')+'</span>';}).join('')+'</div>';}
function mini(sc,date){var L=(sc||{})[date];if(!L||!L.length)return '';var off=L.some(function(x){return x.off;});return '<span class="evm'+(off?' off':'')+'">'+esc(L[0].n)+'</span>';}
function dmove(n){var d=S.data,si=0;d.days.forEach(function(x,i){if(x.date===S.dsel)si=i;});var ni=si+n;
 if(ni>=0&&ni<d.days.length){S.dsel=d.days[ni].date;render();return;}
 if(ni>=d.days.length){S.dsel=addDays(d.mon,7);go(1);}else{S.dsel=addDays(d.mon,-3);go(-1);}}
function dpick(y){S.dsel=y;render();}
function dtoday(){S.dsel=S.data.today;go(0);}
function render(){var d=S.data,h='';if(!d)return;
 if(!S.cls||!d.cls){h+='<header><div><div class="sub">'+esc(d.school)+'</div><h1>반 시간표</h1></div></header><div class="card"><div class="title">우리 반을 골라 주세요</div><div class="pick">';
  var g='';d.classes.forEach(function(c){var gg=c.split('-')[0];if(gg!==g){g=gg;h+='<h3>'+g+'학년</h3>';}h+='<button onclick="pickCls(\''+c+'\')">'+esc(c)+'</button>';});
  h+='</div><p class="sub">한 번 고르면 다음부터 바로 우리 반이 열려요.</p></div>';document.getElementById('app').innerHTML=h;return;}
 var ti=-1;d.days.forEach(function(x,i){if(x.date===d.today)ti=i;});
 var si=-1;d.days.forEach(function(x,i){if(x.date===S.dsel)si=i;});if(si<0)si=ti>=0?ti:0;S.dsel=d.days[si].date;
 h+='<header><div><div class="sub">'+esc(d.school)+' · <a href="javascript:changeCls()" style="color:inherit">반 바꾸기</a></div><h1>'+esc(d.cls)+' 시간표</h1></div>';
 h+='<div class="tools"><button class="btn" onclick="go(-1)">◀ 지난주</button><button class="btn" onclick="go(0)">이번 주</button><button class="btn" onclick="go(1)">다음주 ▶</button><span id="busy" class="sub" style="visibility:'+(S.busy?'visible':'hidden')+'">불러오는 중…</span></div></header>';
 h+='<div class="grid2"><div class="stack"><section class="card"><div class="head"><span class="title">바뀐 수업</span>'+(d.changes.length?'<span class="count">'+d.changes.length+'건</span>':'')+'<span class="right sub">'+md(d.mon)+' 주</span></div>';
 if(!d.changes.length)h+='<p class="empty-note">이번 주에는 바뀐 수업이 없어요.</p>';
 d.changes.forEach(function(c){h+='<div class="chg">'+(c.type?'<span class="tag">'+esc(c.type)+'</span>':'')+'<div><div class="m">'+md(c.date)+'('+c.dow+') '+c.period+'교시</div><div class="s">'+(c.was&&c.was!==c.now?esc(c.was)+' → ':'')+esc(c.now||'수업 없음')+'</div></div></div>';});
 h+='</section>';
 var day=d.days[si],isT=day.date===d.today,cur=isT?nowP(day.bells||d.bells):null;
 h+='<section class="card"><div class="head"><button class="nav" onclick="dmove(-1)" aria-label="전날">◀</button><span class="title">'+(isT?'오늘 수업':md(day.date)+' ('+day.dow+') 수업')+'</span><button class="nav" onclick="dmove(1)" aria-label="다음날">▶</button>'+(isT?'<span class="right sub">'+md(day.date)+' ('+day.dow+')</span>':'<button class="nav right" onclick="dtoday()">오늘로</button>')+'</div>';
 h+=band(d.sched,day.date);if(day.bellNote)h+='<div class="band"><span>⏰ '+esc(day.bellNote)+'</span></div>';if(isT)h+=nextLine(day,d);
 for(var p=1;p<=d.periods;p++){var L=its(day,p),sl=day.slots[p]||{},rc='row',t='';
  if(!L.length)t='<span class="off">수업 없음</span>';
  else if(L.some(function(x){return x.k==='c';})){rc+=' c';var nowS=L.map(function(x){return x.s;}).join(', ');t=(sl.was&&sl.was!==nowS?'<s>'+esc(sl.was)+'</s>':'')+L.map(function(x){return esc(x.s)+(x.t?' ['+esc(x.t)+']':'')+(x.r?'<small>'+esc(x.r)+'</small>':'');}).join(', ');}
  else if(L[0].k==='m'){rc+=' m';t='선택 과목 (각자 교실)';}
  else if(L[0].k==='x'){rc+=' m';t='<s>'+esc(L[0].s)+'</s> 수업 없음';}
  else t=L.map(function(x){return esc(x.s)+(x.r?'<small>'+esc(x.r)+'</small>':'');}).join(', ');
  if(cur&&cur.p===p)rc+=' now';var bl=(day.bells||d.bells||[])[p-1];
  h+='<div class="'+rc+'"><span class="p">'+p+'교시'+(bl?'<small>'+bl.s+'</small>':'')+'</span><span class="t">'+t+'</span></div>';}
 h+='</section></div><div class="stack"><section class="card"><div class="head"><span class="title">'+(ti>=0?'이번 주':md(d.mon)+' 주')+' 시간표</span><span class="right sub">색칠된 칸이 바뀐 수업</span></div><div class="scroll"><table class="g"><tr><th class="plh"></th>';
 d.days.forEach(function(x,i){var k=[];if(i===ti)k.push('today');if(i===si)k.push('sel');h+='<th class="'+k.join(' ')+'" onclick="dpick(\''+x.date+'\')">'+x.dow+' '+md(x.date)+mini(d.sched,x.date)+'</th>';});h+='</tr>';
 for(var q=1;q<=d.periods;q++){h+='<tr><td class="pl">'+q+'</td>';d.days.forEach(function(x){var L=its(x,q),c='',t='';
  if(!L.length)c='empty';else if(L.some(function(y){return y.k==='c';})){c='c';t=L.map(function(y){return esc(y.s)+(y.t?'<small>'+esc(y.t)+'</small>':'');}).join('');}
  else if(L[0].k==='m'){c='m';t='선택';}else if(L[0].k==='x'){c='m';t='-';}else t=L.map(function(y){return esc(y.s);}).join('<br>');
  h+='<td'+(c?' class="'+c+'"':'')+'>'+t+'</td>';});h+='</tr>';}
 h+='</table></div></section></div></div><p class="status">마지막 확인 '+esc(d.now)+' · 선생님 이름 같은 개인정보는 보여 주지 않아요.</p>';
 document.getElementById('app').innerHTML=h;}
setInterval(function(){if(S.data&&S.cls&&S.dsel===S.data.today&&!document.hidden)render();},60000);
setInterval(function(){if(!document.hidden&&S.cls){S.wk={};load();}},600000);
var INIT=/*INIT*/null;
(function(){var want=INIT&&INIT.cls?INIT.cls:stored('tt-cls');
 if(INIT&&INIT.ok){S.data=INIT;if(INIT.cls){S.cls=INIT.cls;store('tt-cls',INIT.cls);S.wk[key(INIT.cls,0)]={d:INIT,t:now()};render();prefetch();return;}
  if(want&&INIT.classes.indexOf(want)>=0){S.cls=want;load();return;}render();return;}
 S.cls=want;load();})();
</script></body></html>`;
}

/* ======================= 전체 보기 (선생님끼리) ======================= */
/**
 * 학교 계정 선생님이 다른 선생님·다른 반 시간표를 보는 화면용.
 * kind: 'teacher' | 'class'. 메모·사유·메일은 넣지 않음.
 */
function getBrowse(kind, key, offset) {
  var who = whoAmI_();
  if (!who.name && !who.isAdmin) throw new Error('학교 계정으로 로그인한 선생님만 볼 수 있어요.');
  var s = settingsFast_(), base = readBase_(), teachers = teachersFast_();
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var mon = addDays(mondayOf(today), 7 * Math.max(-30, Math.min(30, Number(offset) || 0)));
  var periods = Number(s['하루 교시 수']) || 7;
  kind = kind === 'class' ? 'class' : 'teacher';
  key = kind === 'class' ? normCls(key || '') : String(key || '').trim();
  var cache = CacheService.getScriptCache(), ck = ['BR', getVersion_(), kind, key, mon, today].join('|');
  try { var hit = cache.get(ck); if (hit) return JSON.parse(hit); } catch (e) { }
  var classes = allClasses_(base);
  var names = teachers.map(function (x) { return x.name; });
  base.forEach(function (b) { if (names.indexOf(b.name) < 0) names.push(b.name); });
  var subj = {};
  teachers.forEach(function (x) { subj[x.name] = x.subject; });
  var res = { ok: true, kind: kind, key: key, mon: mon, today: today, periods: periods, days: [], sched: {},
              classes: classes, teachers: names.map(function (n) { return { name: n, subject: subj[n] || '' }; }), subject: subj[key] || '' };
  var atomics = expandEvents_(readEvents_(), base).atomics;
  var grade = kind === 'class' ? key.split('-')[0] : '';
  for (var i = 0; i < 5; i++) {
    var d = addDays(mon, i), dow = dowOf(d), day = buildDay(d, base, atomics), slots = {};
    for (var p = 1; p <= periods; p++) {
      var items = [];
      if (kind === 'teacher') {
        (((day.slots[key] || {})[p]) || []).forEach(function (e) {
          items.push({ c: e.cls, s: e.subject, k: e.status === 'added' ? 'c' : e.status === 'removed' ? 'x' : 'n', t: e.status === 'added' ? e.type : '' });
        });
        if ((day.conflicts[key] || {})[p]) items.forEach(function (x) { x.bad = 1; });
      } else {
        var gone = [];
        Object.keys(day.slots).forEach(function (n) {
          ((day.slots[n] || {})[p] || []).forEach(function (e) {
            if (e.cls !== key) return;
            if (e.status === 'removed') { gone.push(e.subject); return; }
            items.push({ s: e.subject, r: e.room || '', n: n, k: e.status === 'added' ? 'c' : 'n', t: e.status === 'added' ? e.type : '' });
          });
        });
        if (!items.length && gone.length) items.push({ s: gone[0], k: 'x', n: '' });
        if (!items.length && base.some(function (b) { return b.dow === dow && b.period === p && b.cls.indexOf(grade + '학년') === 0; }))
          items.push({ s: '선택', k: 'm', n: '' });
      }
      slots[p] = items;
    }
    res.days.push({ date: d, dow: dow, slots: slots });
  }
  try { res.sched = scheduleFor_(mon, 5); } catch (e) { }
  try { cache.put(ck, JSON.stringify(res), 300); } catch (e) { }
  return res;
}

/** 전체 보기용: 한 주의 모든 선생님 수업을 한 번에 (화면에서 반·선생님 전환을 바로 하려고). 모든 선생님이 같은 캐시를 씀 */
function getBrowseWeek(offset) {
  var who = whoAmI_();
  if (!who.name && !who.isAdmin) throw new Error('학교 계정으로 로그인한 선생님만 볼 수 있어요.');
  var s = settingsFast_(), base = readBase_(), teachers = teachersFast_();
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  var mon = addDays(mondayOf(today), 7 * Math.max(-30, Math.min(30, Number(offset) || 0)));
  var cache = CacheService.getScriptCache(), ck = ['BW', getVersion_(), mon, today].join('|');
  try { var hit = cache.get(ck); if (hit) return JSON.parse(hit); } catch (e) { }
  var classes = allClasses_(base);
  var names = teachers.map(function (x) { return x.name; });
  base.forEach(function (b) { if (names.indexOf(b.name) < 0) names.push(b.name); });
  var subj = {};
  teachers.forEach(function (x) { subj[x.name] = x.subject; });
  var atomics = expandEvents_(readEvents_(), base).atomics;
  var res = { ok: true, mon: mon, today: today, periods: Number(s['하루 교시 수']) || 7, sched: {}, classes: classes,
              teachers: names.map(function (n) { return [n, subj[n] || '']; }), days: [] };
  for (var i = 0; i < 5; i++) {
    var d = addDays(mon, i), day = buildDay(d, base, atomics), sl = {};
    Object.keys(day.slots).forEach(function (n) {
      var per = {};
      Object.keys(day.slots[n]).forEach(function (p) {
        var bad = (day.conflicts[n] || {})[p] ? 1 : 0;
        per[p] = day.slots[n][p].map(function (e) {
          return [e.cls, e.subject, e.status === 'added' ? 'c' : e.status === 'removed' ? 'x' : 'n', e.status === 'added' ? e.type : '', bad, e.room || ''];
        });
      });
      sl[n] = per;
    });
    res.days.push({ date: d, dow: dowOf(d), s: sl });
  }
  try { res.sched = scheduleFor_(mon, 5); } catch (e) { }
  try { cache.put(ck, JSON.stringify(res), 300); } catch (e) { }
  return res;
}

function teacherPageHtml_() {
  return String.raw`<!doctype html><html lang="ko"><head><meta charset="utf-8">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;700&display=swap">
<style>
:root{--bg:#F6F6F3;--surface:#FFFFFF;--line:#E2E2DD;--line-soft:#EDEDE8;--fg:#1A1C1E;--muted:#5F6368;--faint:#8A8F94;
--accent:#E8590C;--chg-bg:#FFF1E7;--chg-fg:#9A3412;--info-bg:#E3EBFF;--info-fg:#1E3A8A;--info-line:#3B6FD8;
--today-bg:#EEF3FF;--off-bg:#F1F1EC;--off-line:#A3A3A0;--bad-bg:#FBE4E6;--bad-fg:#9F1239;--ok-bg:#E6F4EA;--ok-fg:#14532D}
@media (prefers-color-scheme: dark){:root{--bg:#121314;--surface:#1C1E20;--line:#2E3134;--line-soft:#26292C;--fg:#ECEDEE;--muted:#A2A7AC;--faint:#80858A;
--accent:#FF7A33;--chg-bg:#33200F;--chg-fg:#FFB48A;--info-bg:#1E2A44;--info-fg:#A9C1FF;--info-line:#6E93E8;
--today-bg:#1A2233;--off-bg:#232527;--off-line:#5C6064;--bad-bg:#3A1620;--bad-fg:#FDA4AF;--ok-bg:#163322;--ok-fg:#A7E3BC;color-scheme:dark}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:"Noto Sans KR","Malgun Gothic",system-ui,sans-serif;font-size:15px;line-height:1.5}
button,select,input{font-family:inherit;color:inherit}
.wrap{max-width:1180px;margin:0 auto;padding:16px max(16px,env(safe-area-inset-left)) 40px}
header{display:flex;flex-wrap:wrap;align-items:flex-end;justify-content:space-between;gap:12px;margin-bottom:14px}
h1{margin:0;font-size:24px;font-weight:700;letter-spacing:-.02em}.sub{font-size:13px;color:var(--muted)}
.tools{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.btn,select,input[type=date]{min-height:40px;border:1px solid var(--line);background:var(--surface);border-radius:10px;padding:0 12px;font-size:14px;cursor:pointer}
.tabs{display:inline-flex;border:1px solid var(--line);border-radius:12px;overflow:hidden;margin-bottom:14px;background:var(--surface)}
.tabs button{border:0;background:transparent;padding:9px 18px;font-size:14px;cursor:pointer}.tabs button.on{background:var(--fg);color:var(--bg);font-weight:700}
.sz{display:flex;align-items:center;gap:6px;font-size:13px;color:var(--muted)}
.cols{display:grid;grid-template-columns:minmax(0,5fr) minmax(0,7fr);gap:16px;align-items:start}
.cols.school{grid-template-columns:minmax(0,7fr) minmax(0,3fr)}
@media (max-width:860px){.cols,.cols.school{grid-template-columns:minmax(0,1fr)}}
.stack{display:flex;flex-direction:column;gap:14px;min-width:0}
.card{background:var(--surface);border:1px solid var(--line);border-radius:18px;padding:14px 16px;display:flex;flex-direction:column;gap:8px;min-width:0}
.head{display:flex;align-items:center;gap:8px;flex-wrap:wrap}.title{font-size:16px;font-weight:700}.right{margin-left:auto}
.count{font-size:12px;font-weight:700;color:#fff;background:var(--accent);border-radius:999px;padding:1px 9px}
.chg{display:flex;align-items:center;gap:12px;padding:10px 12px;border-radius:14px;border:1px solid var(--line)}
.chg.add{background:var(--chg-bg);border:1.5px solid var(--accent)}.chg.warn{border-color:var(--bad-fg)}
.chg .w{flex:1;min-width:0}.chg .m{font-weight:700}.chg .s{font-size:13px;color:var(--muted)}
.tag{flex:none;font-size:11px;font-weight:700;border-radius:6px;padding:3px 8px;white-space:nowrap}
.tag.add{color:#fff;background:var(--accent)}.tag.drop{color:var(--muted);background:var(--off-bg)}.tag.bad{color:var(--bad-fg);background:var(--bad-bg)}
.tag.ok{color:var(--ok-fg);background:var(--ok-bg)}.tag.todo{color:var(--chg-fg);background:var(--chg-bg)}
.chg .k{font-size:12.5px;font-weight:700;margin-bottom:3px}.chg.mv .k{color:var(--accent)}.chg.out .k{color:var(--muted)}
.chg .mvl{font-size:15px}.chg .mvl s{color:var(--muted);font-weight:400}.chg .mvl .ar{color:var(--accent);font-weight:800;margin:0 6px}.chg .mvl b{font-weight:800}
.chg.out .mvl s{font-weight:600}
.wl{display:grid;grid-template-columns:auto 1fr auto;gap:2px 10px;align-items:baseline}.wl .nm{font-weight:700;white-space:nowrap}.wl .tx{min-width:0}.wl .sj{color:var(--muted);font-size:12px;margin-left:4px}
.wl .dim{color:var(--muted);font-weight:400}.wl .y{color:var(--ok-fg);font-size:12px;white-space:nowrap}.wl .n{color:var(--chg-fg);font-size:12px;font-weight:700;white-space:nowrap}.wl .ar{color:var(--accent);font-weight:700}
.row{display:flex;align-items:center;gap:10px;min-height:42px;padding:2px 8px;border-radius:10px}
.row .p{width:44px;flex:none;font-size:13px;font-weight:700;color:var(--muted)}.row .t{flex:1;min-width:0}
.row.add{background:var(--chg-bg)}.row.add .t{font-weight:700;color:var(--chg-fg)}.row.drop .t{color:var(--faint);text-decoration:line-through}
.off{color:var(--faint)}
.scroll{overflow-x:auto}
table.g{border-collapse:separate;border-spacing:4px;width:100%;table-layout:fixed}
table.g th{font-size:13px;color:var(--muted);font-weight:700;padding:4px 0}table.g th.today{background:var(--fg);color:var(--bg);border-radius:9px}
.bwrap{display:grid;grid-template-columns:minmax(0,1fr);gap:10px}
@media (min-width:1000px){.bwrap{grid-template-columns:minmax(0,1fr) minmax(0,1fr)}}
.card.cp{padding:10px 12px;gap:6px;border-radius:14px}.card.cp .title{font-size:15px}
table.g.cp{border-spacing:2px}table.g.cp th{font-size:12px;padding:2px 0}table.g.cp th.plh{width:18px}
table.g.cp td{height:36px;padding:1px 2px;font-size:11px;line-height:1.15;border-radius:6px}
table.g.cp td .c{font-size:12.5px}table.g.cp td small{font-size:10px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
table.g.cp.cls td{height:30px}table.g.cp.cls td .c{font-size:12px;font-weight:600}
table.g.cp td.pl{font-size:11px}table.g.cp .evm{font-size:9.5px}
table.g td .lk{cursor:pointer;text-decoration:underline;text-decoration-color:var(--line);text-underline-offset:3px}table.g td .lk:hover{color:var(--accent);text-decoration-color:var(--accent)}
.card .head select{min-height:34px;font-size:13px}
table.g th.pick{cursor:pointer;border-radius:9px}table.g th.pick:hover{background:var(--line-soft)}table.g th.today:hover{background:var(--fg)}table.g th.sel{box-shadow:inset 0 -3px 0 var(--accent)}
.nav{min-width:34px;min-height:32px;border:1px solid var(--line);background:var(--surface);border-radius:9px;cursor:pointer;font-size:13px;padding:0 8px}
table.g td{height:58px;border-radius:9px;border:1px solid var(--line-soft);text-align:center;vertical-align:middle;font-size:12.5px;line-height:1.35;padding:3px;word-break:keep-all}
table.g td .c{font-size:14px;font-weight:700}table.g td small{display:block;font-size:11px;font-weight:400;opacity:.85}
td.pl{border:0!important;color:var(--muted);font-weight:700}td.empty{border-style:dashed!important;color:var(--faint)}td.today{border-color:var(--fg)!important}
td.add{background:var(--chg-bg);border:1.5px solid var(--accent)!important;color:var(--chg-fg);font-weight:700}
td.drop{background:var(--off-bg);border:1px dashed var(--off-line)!important;color:var(--faint)}td.drop .c{text-decoration:line-through}
td.bad{background:var(--bad-bg);border:1.5px solid var(--bad-fg)!important;color:var(--bad-fg);font-weight:700}
th.plh{width:30px}
@media (max-width:520px){table.g{border-spacing:3px}table.g td{height:54px;font-size:11.5px;padding:2px 1px}table.g td small{font-size:10px}th.plh{width:18px}}
table.all{border-collapse:separate;border-spacing:3px;min-width:720px;width:100%;table-layout:fixed}
table.all th{font-size:12px;color:var(--muted);padding:4px 2px;text-align:center}table.all th.nm{width:84px;text-align:left}
table.all td{font-size:12px;border:1px solid var(--line-soft);border-radius:7px;padding:4px 3px;text-align:center;vertical-align:middle;line-height:1.3;height:40px}
table.all td.nm{border:0;text-align:left;font-weight:700;font-size:13px}
table.list{border-collapse:collapse;width:100%;min-width:640px}table.list th{font-size:12px;color:var(--muted);text-align:left;padding:6px 8px;border-bottom:1px solid var(--line)}
table.list td{font-size:13.5px;padding:8px;border-bottom:1px solid var(--line-soft);vertical-align:top}
table.list th,table.list td.n{white-space:nowrap}
.ack{flex:none;border:1.5px solid var(--accent);background:var(--surface);color:var(--chg-fg);font-weight:700;border-radius:9px;padding:6px 10px;font-size:13px;cursor:pointer}
.ack:disabled{opacity:.6;cursor:default}.acked{flex:none;font-size:12px;font-weight:700;color:var(--ok-fg)}
.row .p.wide{width:auto;min-width:78px}
.row .p small{display:block;font-size:10.5px;font-weight:400;color:var(--faint);line-height:1.1}
.row.now{outline:2px solid var(--info-line);outline-offset:-2px;background:var(--info-bg)}.tag.now{color:#fff;background:var(--info-line)}
.next{display:block;line-height:1.6;padding:9px 12px;border-radius:12px;background:var(--info-bg);color:var(--info-fg);font-size:14px}
.next b{font-weight:700}
.band{display:flex;flex-wrap:wrap;gap:6px}.band span{font-size:12.5px;font-weight:700;border-radius:8px;padding:3px 9px;background:var(--today-bg);color:var(--info-fg)}
.band span.off{background:var(--bad-bg);color:var(--bad-fg)}
.evm{display:block;font-size:10.5px;font-weight:700;color:var(--info-fg);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.evm.off{color:var(--bad-fg)}
th.today .evm{color:inherit}
.ackl{font-size:12px;line-height:1.6}.ackl .y{color:var(--ok-fg)}.ackl .n{color:var(--chg-fg);font-weight:700}
.chips{display:flex;flex-wrap:wrap;gap:8px}.chip{border:1px solid var(--line);border-radius:12px;padding:8px 12px;background:var(--surface);min-width:96px}
.chip b{display:block;font-size:22px;line-height:1.2;font-variant-numeric:tabular-nums}.chip span{font-size:12px;color:var(--muted)}
.chip.warn b{color:var(--bad-fg)}.chip.todo b{color:var(--chg-fg)}
.legend{display:flex;flex-wrap:wrap;gap:12px;font-size:12px;color:var(--muted)}.legend i{display:inline-block;width:12px;height:12px;border-radius:3px;margin-right:5px;vertical-align:-1px}
.empty-note{font-size:14px;color:var(--muted);margin:0}.status{font-size:12px;color:var(--muted);margin-top:14px}
.notice{padding:18px;border-radius:16px;background:var(--surface);border:1px solid var(--line);line-height:1.7}
.mlist{display:flex;flex-direction:column;gap:4px}.mrow{display:flex;justify-content:space-between;font-size:14px;padding:4px 2px;border-bottom:1px solid var(--line-soft)}
label.tg{display:flex;align-items:center;gap:6px;font-size:13px;color:var(--muted);cursor:pointer}
</style></head><body><div class="wrap" id="app"><p class="sub">불러오는 중이에요...</p></div>
<script>
var S={tab:'me',br:{},bt:'',bc:'',boff:0,dsel:'',offset:0,data:null,school:null,sdate:'',onlyChanged:true,wk:{},sc:{},busy:0};
var FRESH=300000;
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function md(y){return y.slice(5).replace('-','/');}
function addDays(ymd,n){var p=ymd.split('-');return new Date(Date.UTC(+p[0],+p[1]-1,+p[2]+n)).toISOString().slice(0,10);}
var SIZES=[['0.8','아주 작게'],['0.9','작게'],['1','보통'],['1.15','크게'],['1.3','아주 크게']];
function getZoom(){try{return localStorage.getItem('tt-zoom')||'1';}catch(e){return '1';}}
function applyZoom(z){document.body.style.zoom=z;try{localStorage.setItem('tt-zoom',z);}catch(e){}}
function sizeSel(){var z=getZoom(),h='<label class="sz"><span>화면 크기</span><select onchange="applyZoom(this.value)">';SIZES.forEach(function(s){h+='<option value="'+s[0]+'"'+(s[0]===z?' selected':'')+'>'+s[1]+'</option>';});return h+'</select></label>';}
function fail(e){document.getElementById('app').innerHTML='<div class="notice">불러오지 못했어요. 잠시 뒤 새로고침해 주세요.<br><span class="sub">'+esc(e&&e.message)+'</span></div>';}
function now(){return Date.now();}
function setBusy(on){S.busy=on;var b=document.getElementById('busy');if(b)b.style.visibility=on?'visible':'hidden';}
function noLessons(d){return !(d.days||[]).some(function(x){return Object.keys(x.slots||{}).length;});}
function show(o,d){S.data=d;S.offset=o;if(d.isAdmin&&!S.sawSchool&&(!d.name||TAB0==='school'||(o===0&&noLessons(d)))){S.sawSchool=1;S.tab='school';loadSchool();return;}if(S.tab==='me')render();}
function load(force){var o=S.offset,c=S.wk[o];
 if(c&&!force&&now()-c.t<FRESH){show(o,c.d);prefetch();return;}
 if(c)show(o,c.d);setBusy(1);
 google.script.run.withSuccessHandler(function(d){S.wk[o]={d:d,t:now()};setBusy(0);if(S.offset===o)show(o,d);prefetch();}).withFailureHandler(function(e){setBusy(0);if(!S.data)fail(e);}).getView('',o);}
function prefetch(){if(!S.data||!S.data.name)return;var need=[S.offset-1,S.offset+1].filter(function(o){var c=S.wk[o];return !c||now()-c.t>=FRESH;});if(!need.length)return;
 google.script.run.withSuccessHandler(function(m){Object.keys(m).forEach(function(k){S.wk[k]={d:m[k],t:now()};});}).withFailureHandler(function(){}).getViews(need);}
function loadSchool(force){var k=S.sdate||'',c=S.sc[k];
 if(c&&!force&&now()-c.t<FRESH){S.school=c.d;S.sdate=c.d.date;render();prefetchSchool();return;}
 if(c){S.school=c.d;render();}setBusy(1);
 google.script.run.withSuccessHandler(function(d){S.sc[k]=S.sc[d.date]={d:d,t:now()};setBusy(0);if((S.sdate||'')===k||!S.sdate){S.school=d;S.sdate=d.date;if(S.tab==='school')render();}prefetchSchool();}).withFailureHandler(function(e){setBusy(0);if(!S.school)fail(e);}).getSchoolView(k);}
function prefetchSchool(){if(!S.school)return;[-7,7].forEach(function(n){var k=addDays(S.school.date,n),c=S.sc[k];if(c&&now()-c.t<FRESH)return;
 google.script.run.withSuccessHandler(function(d){S.sc[k]=S.sc[d.date]={d:d,t:now()};}).withFailureHandler(function(){}).getSchoolView(k);});}
function setTab(t){S.tab=t;if(t==='school'&&!S.school)loadSchool();else if(t==='browse')browseInit();else render();}
function tabs(){var d=S.data;if(!d||(!d.name&&!d.isAdmin))return '';var h='<div class="tabs">';if(d.name)h+='<button class="'+(S.tab==='me'?'on':'')+'" onclick="setTab(\'me\')">내 시간표</button>';
 h+='<button class="'+(S.tab==='browse'?'on':'')+'" onclick="setTab(\'browse\')">전체 보기</button>';
 if(d.isAdmin)h+='<button class="'+(S.tab==='school'?'on':'')+'" onclick="setTab(\'school\')">학교 전체</button>';return h+'</div>';}
function hm2m(s){var a=String(s).split(':');return (+a[0])*60+(+a[1]);}
function nowPeriod(bells){if(!bells||!bells.length)return null;var n=new Date(),m=n.getHours()*60+n.getMinutes();for(var i=0;i<bells.length;i++){if(m>=hm2m(bells[i].s)&&m<hm2m(bells[i].e))return {p:bells[i].p,b:bells[i]};}return null;}
function liveOf(day,p){return (day.slots[p]||[]).filter(function(e){return e.status!=='removed';});}
function nextLine(day,d){var b=day.bells||d.bells||[];if(!b.length)return '';var n=new Date(),m=n.getHours()*60+n.getMinutes(),cur=nowPeriod(b),h='';
 if(cur){var L=liveOf(day,cur.p);h='지금 <b>'+cur.p+'교시</b> · '+(L.length?esc(L[0].cls)+' '+esc(L[0].subject):'공강')+' ('+cur.b.e+'까지)';}
 var nx=null;for(var i=0;i<b.length;i++){if(hm2m(b[i].s)>m&&liveOf(day,b[i].p).length){nx=b[i];break;}}
 if(nx){var L2=liveOf(day,nx.p),left=hm2m(nx.s)-m;var s2='다음 수업 <b>'+nx.p+'교시 '+esc(L2[0].cls)+'</b> · '+nx.s+' ('+(left>=60?Math.floor(left/60)+'시간 '+(left%60)+'분':left+'분')+' 뒤)';h=h?h+'<br>'+s2:s2;}
 else if(!cur&&m>hm2m(b[b.length-1].e))h='오늘 수업이 모두 끝났어요.';
 else if(!h)h='오늘 남은 수업이 없어요.';
 return '<div class="next">'+h+'</div>';}
function schedBand(sc,date){var L=(sc||{})[date];if(!L||!L.length)return '';return '<div class="band">'+L.map(function(x){return '<span class="'+(x.off?'off':'')+'">'+esc(x.n)+(x.g?' ('+esc(x.g)+')':'')+'</span>';}).join('')+'</div>';}
function schedMini(sc,date){var L=(sc||{})[date];if(!L||!L.length)return '';var off=L.some(function(x){return x.off;});return '<span class="evm'+(off?' off':'')+'" title="'+esc(L.map(function(x){return x.n;}).join(', '))+'">'+esc(L[0].n)+(L.length>1?' 외 '+(L.length-1):'')+'</span>';}
function myList(d){return d.mine||d.changes||[];}
function mineCard(x){var ic=x.kind==='move'?'📦 ':x.kind==='in'?'🙋 ':'➖ ',cls='chg '+(x.kind==='move'?'mv add':x.kind==='in'?'add':'out')+(x.warn?' warn':'');
 var l=x.kind==='move'?'<s>'+esc(x.old)+'</s><span class="ar">→</span><b>'+esc(x.now)+'</b>':x.kind==='in'?'<b>'+esc(x.now)+'</b>':'<s>'+esc(x.old)+'</s>';
 var ab='';if(x.warn)ab='<span class="tag bad">확인 중</span>';else if(x.needAck&&x.acked===false)ab='<button class="ack" onclick="ack('+x.row+',this)">확인했어요</button>';else if(x.needAck&&x.acked)ab='<span class="acked">✓ 확인함</span>';
 return '<div class="'+cls+'"><div class="w"><div class="k">'+ic+esc(x.title)+'</div><div class="mvl">'+l+'</div><div class="s">'+esc(x.note||'')+'</div></div>'+ab+'</div>';}
function ack(row,btn){btn.disabled=true;btn.textContent='보내는 중…';
 google.script.run.withSuccessHandler(function(){Object.keys(S.wk).forEach(function(k){(S.wk[k].d.changes||[]).forEach(function(c){if(c.row===row&&c.to===S.data.name)c.acked=true;});(S.wk[k].d.mine||[]).forEach(function(x){if(x.row===row&&x.needAck)x.acked=true;});});render();})
 .withFailureHandler(function(e){btn.disabled=false;btn.textContent='확인했어요';alert('확인을 보내지 못했어요: '+(e&&e.message||''));}).ackChange(row);}
setInterval(function(){if(S.tab==='me'&&S.data&&S.data.name&&S.dsel===S.data.today&&!document.hidden)render();},60000);
function bwGet(o,cb){var c=S.br[o];if(c&&now()-c.t<FRESH*2){cb(c.d);return;}
 if(S.brWait&&S.brWait[o]){S.brWait[o].push(cb);return;}S.brWait=S.brWait||{};S.brWait[o]=[cb];if(o===S.boff&&S.tab==='browse')setBusy(1);
 google.script.run.withSuccessHandler(function(d){S.br[o]={d:d,t:now()};var w=S.brWait[o]||[];delete S.brWait[o];setBusy(0);w.forEach(function(f){f(d);});})
 .withFailureHandler(function(e){var w=S.brWait[o];delete S.brWait[o];setBusy(0);if(S.tab==='browse'&&!S.br[S.boff])fail(e);}).getBrowseWeek(o);}
function bwPrefetch(){[S.boff-1,S.boff+1].forEach(function(o){var c=S.br[o];if(!c||now()-c.t>=FRESH*2)bwGet(o,function(){});});}
function stored2(k){try{return localStorage.getItem(k)||'';}catch(e){return '';}}
function store2(k,v){try{localStorage.setItem(k,v);}catch(e){}}
function browseInit(){var d=S.data;if(!S.bt)S.bt=stored2('tt-bt')||d.name||'';if(!S.bc)S.bc=stored2('tt-bc')||d.homeroom||'';browseLoad();}
function browseLoad(){var o=S.boff;var c=S.br[o];if(c){S.bw=c.d;render();}bwGet(o,function(d){if(S.boff===o){S.bw=d;if(S.tab==='browse')render();bwPrefetch();}});}
function viewT(w,name){if(!w||!name)return null;var sj='';w.teachers.forEach(function(x){if(x[0]===name)sj=x[1];});
 return {today:w.today,periods:w.periods,sched:w.sched,subject:sj,days:w.days.map(function(x){var per=x.s[name]||{},sl={};Object.keys(per).forEach(function(p){sl[p]=per[p].map(function(e){return {c:e[0],s:e[1],k:e[2],t:e[3],bad:e[4]};});});return {date:x.date,dow:x.dow,slots:sl};})};}
function gradeOf(c){var m=String(c).match(/^(\d)(?:-|학년)/);return m?m[1]:'기타';}
function roomLines(c){var t=String(c).replace(/^\d학년\s*/,'').replace(/\s+/g,'');if(t.length<=4)return [t];var i=t.indexOf('(');if(i>0)return [t.slice(0,i),t.slice(i)];var h=Math.ceil(t.length/2);return [t.slice(0,h),t.slice(h)];}
function viewC(w,cls){if(!w||!cls)return null;var g=gradeOf(cls)+'학년',room=!/^\d+-\d+$/.test(cls);
 return {today:w.today,periods:w.periods,sched:w.sched,days:w.days.map(function(x){var sl={};
  for(var p=1;p<=w.periods;p++){var live=[],gone=[],mv=false;Object.keys(x.s).forEach(function(n){(x.s[n][p]||[]).forEach(function(e){if(e[0]===cls){if(e[2]==='x')gone.push(e[1]);else live.push({s:e[1],n:n,k:e[2],t:e[3],r:e[5]});}else if(!room&&String(e[0]).indexOf(g)===0&&e[2]!=='x')mv=true;});});
   if(!live.length&&gone.length)live=[{s:gone[0],k:'x',n:''}];if(!live.length&&mv)live=[{s:'선택',k:'m',n:''}];sl[p]=live;}
  return {date:x.date,dow:x.dow,slots:sl};})};}
function bpickT(n){if(!n)return;S.bt=n;store2('tt-bt',n);render();var el=document.getElementById('bt');if(el&&el.getBoundingClientRect().top<0)el.scrollIntoView({behavior:'smooth',block:'start'});}
function bpickC(c){if(!c)return;S.bc=c;store2('tt-bc',c);render();var el=document.getElementById('bc');if(el&&el.getBoundingClientRect().bottom>window.innerHeight)el.scrollIntoView({behavior:'smooth',block:'start'});}
function bgo(n){S.boff=n===0?0:S.boff+n;browseLoad();}
function bgrid(v,kind){if(!S.br[S.boff])return '<p class="empty-note">불러오는 중이에요…</p>';if(!v)return '<p class="empty-note">'+(kind==='class'?'오른쪽 위에서 반을 골라 주세요.':'선생님을 골라 주세요.')+'</p>';
 var ti=-1;v.days.forEach(function(x,i){if(x.date===v.today)ti=i;});
 var h='<div class="scroll"><table class="g cp '+(kind==='class'?'cls':'tch')+'"><tr><th class="plh"></th>';
 v.days.forEach(function(x,i){h+='<th'+(i===ti?' class="today"':'')+'>'+x.dow+' '+(+x.date.slice(8))+schedMini(v.sched,x.date)+'</th>';});h+='</tr>';
 for(var q=1;q<=v.periods;q++){h+='<tr><td class="pl">'+q+'</td>';
  v.days.forEach(function(x,i){var L=x.slots[q]||[],live=L.filter(function(e){return e.k!=='x';}),c='',t='',on='';
   if(L.some(function(e){return e.bad;}))c='bad';else if(live.some(function(e){return e.k==='c';}))c='add';else if(L.length&&!live.length)c='drop';else if(!L.length)c='empty';else if(live[0].k==='m')c='empty';else if(i===ti)c='today';
   if(kind==='teacher'){
    if(live.length)t=live.map(function(e){var link=/^\d+-\d+$/.test(e.c);var sj=(e.k==='n'&&e.s===v.subject)?'':e.s;return '<span class="c'+(link?' lk':'')+'"'+(link?' onclick="bpickC(\''+e.c+'\')" title="'+esc(e.c)+' 시간표 보기 · '+esc(e.s)+'"':'')+'>'+(link?esc(e.c):roomLines(e.c).map(esc).join('<br>'))+'</span>'+(e.t||sj?'<small>'+(e.t?'['+esc(e.t)+'] ':'')+esc(sj)+'</small>':'');}).join('');
    else if(L.length)t=L.map(function(e){return '<span class="c">'+esc(e.c)+'</span><small>빠짐</small>';}).join('');
   }else{
    if(live.length&&live[0].k==='m')t='<small>선택 과목</small>';
    else if(live.length)t=live.map(function(e){return '<span class="c lk" onclick="bpickT(\''+esc(e.n)+'\')" title="이 수업 선생님 시간표 보기">'+esc(e.s)+'</span>'+(e.t?'<small>'+esc(e.t)+'</small>':'');}).join('');
    else if(L.length)t='<small>수업 없음</small>';
   }
   h+='<td'+(c?' class="'+c+'"':'')+'>'+t+'</td>';});h+='</tr>';}
 return h+'</table></div>';}
function renderBrowse(){var d=S.data,h='';
 h+='<header><div><div class="sub">'+esc(d.school)+' · 선생님끼리 보는 화면</div><h1>전체 보기</h1></div>';
 h+='<div class="tools"><button class="btn" onclick="bgo(-1)">◀ 지난주</button><button class="btn" onclick="bgo(0)">이번 주</button><button class="btn" onclick="bgo(1)">다음주 ▶</button><button class="btn" onclick="reloadAll()">새로고침</button>'+sizeSel()+'<span id="busy" class="sub" style="visibility:'+(S.busy?'visible':'hidden')+'">불러오는 중…</span></div></header>'+tabs();
 var W=S.bw&&S.br[S.boff]&&S.br[S.boff].d===S.bw?S.bw:(S.br[S.boff]?S.br[S.boff].d:null);var T=viewT(W,S.bt),C=viewC(W,S.bc);
 var lists=W?{teachers:W.teachers.map(function(x){return {name:x[0],subject:x[1]};}),classes:W.classes}:null;
 var tsel='<select onchange="bpickT(this.value)" aria-label="선생님 고르기"><option value="">선생님 고르기</option>'+(lists?lists.teachers.map(function(x){return '<option value="'+esc(x.name)+'"'+(x.name===S.bt?' selected':'')+'>'+esc(x.name)+(x.subject?' ('+esc(x.subject)+')':'')+'</option>';}).join(''):'')+'</select>';
 var csel='<select onchange="bpickC(this.value)" aria-label="반 고르기"><option value="">반 고르기</option>';var g='';
 (lists?lists.classes:[]).forEach(function(c){var rm=!/^\d+-\d+$/.test(c),gg=gradeOf(c)+(rm?'R':'');if(gg!==g){if(g)csel+='</optgroup>';g=gg;csel+='<optgroup label="'+(rm?(gradeOf(c)==='기타'?'특별실':gradeOf(c)+'학년 특별실'):gradeOf(c)+'학년')+'">';}csel+='<option'+(c===S.bc?' selected':'')+'>'+esc(c)+'</option>';});csel+=(g?'</optgroup>':'')+'</select>';
 var wk=W?md(W.mon)+' 주':'불러오는 중…';
 h+='<p class="sub" style="margin:0 0 8px">'+wk+' · 선생님 표의 <b>반</b>을 누르면 그 반 시간표, 반 표의 <b>과목</b>을 누르면 그 선생님 시간표로 바뀌어요.</p><div class="bwrap">';
 h+='<section class="card cp" id="bt"><div class="head"><span class="title">'+(S.bt?esc(S.bt)+' 선생님':'선생님 시간표')+'</span><span class="right">'+tsel+'</span></div>'+bgrid(T,'teacher')+'</section>';
 h+='<section class="card cp" id="bc"><div class="head"><span class="title">'+(S.bc?esc(S.bc)+' 반':'반 시간표')+'</span><span class="right">'+csel+'</span></div>'+bgrid(C,'class')+'</section></div>';
 h+='<div class="legend" style="margin-top:8px"><span><i style="background:var(--chg-bg);border:1.5px solid var(--accent)"></i>바뀐 수업</span><span><i style="background:var(--off-bg);border:1px dashed var(--off-line)"></i>빠진 수업</span><span><i style="background:var(--bad-bg);border:1.5px solid var(--bad-fg)"></i>겹침</span></div>';
 document.getElementById('app').innerHTML=h;}
function render(){if(S.tab==='school'&&S.school){renderSchool();}else if(S.tab==='browse'){renderBrowse();}else{renderMe();}}

function renderMe(){var d=S.data,h='';
 h+='<header><div><div class="sub">'+esc(d.school)+(d.name?' · '+esc(d.subject||'')+(d.homeroom?' · '+esc(d.homeroom)+' 담임':''):'')+'</div><h1>'+(d.name?esc(d.name)+' 선생님':'내 시간표')+'</h1></div>';
 h+='<div class="tools"><button class="btn" onclick="go(-1)">◀ 지난주</button><button class="btn" onclick="go(0)">이번 주</button><button class="btn" onclick="go(1)">다음주 ▶</button><button class="btn" onclick="reloadAll()">새로고침</button>'+sizeSel()+'<span id="busy" class="sub" style="visibility:'+(S.busy?'visible':'hidden')+'">불러오는 중…</span></div></header>'+tabs();
 if(!d.name){h+='<div class="notice"><b>학교 계정과 연결된 선생님을 찾지 못했어요.</b><br>'+(d.email?'지금 접속한 계정: '+esc(d.email)+'<br>':'')+'수업계 시간표 시트의 교사 탭에 이 학교 메일이 적혀 있어야 내 시간표가 보여요. 수업계 선생님께 알려 주세요.</div>';document.getElementById('app').innerHTML=h;return;}
 var ti=-1;d.days.forEach(function(x,i){if(x.date===d.today)ti=i;});
 h+='<div class="cols"><div class="stack"><section class="card"><div class="head"><span class="title">나와 관련된 변동</span>'+(myList(d).length?'<span class="count">'+myList(d).length+'건</span>':'')+'<span class="right sub">'+md(d.mon)+' 주</span></div>';
 if(!myList(d).length)h+='<p class="empty-note">이번 주에는 나와 관련된 변동이 없어요.</p>';
 if(d.mine)d.mine.forEach(function(x){h+=mineCard(x);});
 else d.changes.forEach(function(c){var mineIn=c.to===d.name,cls='chg',tag='';
  if(c.warn){cls+=' warn';tag='<span class="tag bad">확인 중</span>';}else if(mineIn){cls+=' add';tag='<span class="tag add">'+esc(c.type)+'</span>';}else{tag='<span class="tag drop">빠짐</span>';}
  var who=mineIn?(c.from?esc(c.from)+' 선생님 수업에 들어가요':'새로 들어가요'):(c.to?esc(c.to)+' 선생님이 들어가요':'수업이 빠져요');
  var ab='';if(mineIn&&!c.warn&&c.acked===false)ab='<button class="ack" onclick="ack('+c.row+',this)">확인했어요</button>';else if(mineIn&&c.acked)ab='<span class="acked">✓ 확인함</span>';
  h+='<div class="'+cls+'">'+tag+'<div class="w"><div class="m">'+md(c.date)+'('+c.dow+') '+c.period+'교시 · '+esc(c.cls)+'</div><div class="s">'+(c.subject?esc(c.subject)+' · ':'')+who+'</div></div>'+ab+'</div>';});
 h+='</section>';
 if(d.homeroom){h+='<section class="card"><div class="head"><span class="title">우리 반 '+esc(d.homeroom)+'</span>'+(d.homeChanges.length?'<span class="count">'+d.homeChanges.length+'건</span>':'')+'</div>';
  if(!d.homeChanges.length)h+='<p class="empty-note">이번 주 우리 반 시간표는 그대로예요.</p>';
  d.homeChanges.forEach(function(c){h+='<div class="row'+(c.warn?'':' add')+'"><span class="p wide">'+md(c.date)+'('+c.dow+')</span><span class="t">'+c.period+'교시 '+esc(c.subject||'')+' · '+esc(c.type)+(c.to?' ('+esc(c.to)+')':'')+'</span>'+(c.warn?'<span class="tag bad">확인 중</span>':'')+'</div>';});
  h+='</section>';}
 var si=-1;d.days.forEach(function(x,i){if(x.date===S.dsel)si=i;});if(si<0)si=ti>=0?ti:0;S.dsel=d.days[si]?d.days[si].date:'';
 if(d.days[si]){var day=d.days[si],isT=day.date===d.today;h+='<section class="card"><div class="head"><button class="nav" onclick="dmove(-1)" aria-label="전날">◀</button><span class="title">'+(isT?'오늘 내 수업':md(day.date)+' ('+day.dow+') 내 수업')+'</span><button class="nav" onclick="dmove(1)" aria-label="다음날">▶</button>'+(isT?'<span class="right sub">'+md(day.date)+' ('+day.dow+')</span>':'<button class="nav right" onclick="dtoday()">오늘로</button>')+'</div>';
  h+=schedBand(d.sched,day.date);if(day.bellNote)h+='<div class="band"><span>⏰ '+esc(day.bellNote)+'</span></div>';
  var cur=isT?nowPeriod(day.bells||d.bells):null;if(isT)h+=nextLine(day,d);
  for(var p=1;p<=d.periods;p++){var L=day.slots[p]||[],live=L.filter(function(e){return e.status!=='removed';}),gone=L.filter(function(e){return e.status==='removed';}),rc='row',t='',tg='';
   if(live.length){t=live.map(function(e){return esc(e.cls)+' '+esc(e.subject);}).join(', ');if(day.conflicts[p])tg='<span class="tag bad">겹침</span>';else if(live.some(function(e){return e.status==='added';})){rc+=' add';tg='<span class="tag add">추가</span>';}}
   else if(gone.length){rc+=' drop';t=gone.map(function(e){return esc(e.cls)+' '+esc(e.subject);}).join(', ');tg='<span class="tag drop">빠짐</span>';}
   else t='<span class="off">공강</span>';
   if(cur&&cur.p===p){rc+=' now';if(!tg)tg='<span class="tag now">지금</span>';}
   var bl=(day.bells||d.bells||[])[p-1];
   h+='<div class="'+rc+'"><span class="p">'+p+'교시'+(bl?'<small>'+bl.s+'</small>':'')+'</span><span class="t">'+t+'</span>'+tg+'</div>';}
  h+='</section>';}
 h+='</div><div class="stack"><section class="card"><div class="head"><span class="title">'+(ti>=0?'이번 주':md(d.mon)+' 주')+' 내 시간표</span><span class="right sub">색칠된 칸이 바뀐 수업</span></div><div class="scroll"><table class="g"><tr><th class="plh"></th>';
 d.days.forEach(function(x,i){var k=[];if(i===ti)k.push('today');if(i===si)k.push('sel');h+='<th class="pick '+k.join(' ')+'" onclick="dpick(\''+x.date+'\')" title="이 날 수업 보기">'+x.dow+' '+md(x.date)+schedMini(d.sched,x.date)+'</th>';});h+='</tr>';
 for(var q=1;q<=d.periods;q++){h+='<tr><td class="pl">'+q+'</td>';
  d.days.forEach(function(x,i){var L=x.slots[q]||[],live=L.filter(function(e){return e.status!=='removed';}),gone=L.filter(function(e){return e.status==='removed';}),c='',t='';
   if(x.conflicts[q])c='bad';else if(live.some(function(e){return e.status==='added';}))c='add';else if(gone.length&&!live.length)c='drop';else if(!live.length)c='empty';else if(i===ti)c='today';
   if(live.length)t=live.map(function(e){var sj=(e.status==='normal'&&e.subject===d.subject)?'':e.subject;var tg=e.status==='added'?'['+e.type+'] ':'';var ex=tg+sj;return '<span class="c">'+esc(e.cls)+'</span>'+(ex?'<small>'+esc(ex)+'</small>':'');}).join('');
   else if(gone.length)t=gone.map(function(e){return '<span class="c">'+esc(e.cls)+'</span><small>빠짐</small>';}).join('');
   h+='<td'+(c?' class="'+c+'"':'')+'>'+t+'</td>';});h+='</tr>';}
 h+='</table></div><div class="legend"><span><i style="background:var(--chg-bg);border:1.5px solid var(--accent)"></i>들어가는 수업</span><span><i style="background:var(--off-bg);border:1px dashed var(--off-line)"></i>빠진 수업</span><span><i style="background:var(--bad-bg);border:1.5px solid var(--bad-fg)"></i>겹침(수업계 확인 중)</span></div></section></div></div>';
 h+='<p class="status">마지막 확인 '+esc(d.now)+' · 수업 시간에는 10분마다 자동으로 새로고침해요.</p>';
 document.getElementById('app').innerHTML=h;}

function wlines(x){if(!x.lines||!x.lines.length)return esc(x.desc);
 return '<div class="wl">'+x.lines.map(function(l){var t=esc(l.text).replace(' → ',' <span class="ar">→</span> ');
  return '<span class="nm'+(l.dim?' dim':'')+'">'+esc(l.name)+'</span><span class="tx'+(l.dim?' dim':'')+'">'+t+(l.subj?'<span class="sj">'+esc(l.subj)+'</span>':'')+'</span>'+(l.ok===true?'<span class="y">✓ 확인</span>':l.ok===false?'<span class="n">미확인</span>':'<span></span>');}).join('')+'</div>';}
function cellText(list){var live=list.filter(function(e){return e.status!=='removed';}),gone=list.filter(function(e){return e.status==='removed';});
 if(live.length)return live.map(function(e){return (e.status==='added'?'['+esc(e.type)+'] ':'')+esc(e.cls)+'<br><small>'+esc(e.subject)+'</small>';}).join('<br>');
 if(gone.length)return gone.map(function(e){return '<s>'+esc(e.cls)+'</s><br><small>빠짐</small>';}).join('<br>');return '';}
function cellCls(list,bad){if(bad)return 'bad';if(list.some(function(e){return e.status==='added';}))return 'add';if(list.length&&list.every(function(e){return e.status==='removed';}))return 'drop';if(!list.length)return 'empty';return '';}
function renderSchool(){var s=S.school,d=S.data,h='';
 h+='<header><div><div class="sub">'+esc(s.school)+' · 관리자 보기</div><h1>학교 전체 시간표 변동</h1></div>';
 h+='<div class="tools"><button class="btn" onclick="sday(-7)">◀ 지난주</button><input type="date" value="'+s.date+'" onchange="sdate(this.value)" aria-label="날짜"><button class="btn" onclick="sdate(\'\')">오늘</button><button class="btn" onclick="sday(7)">다음주 ▶</button><button class="btn" onclick="reloadAll()">새로고침</button>'+sizeSel()+'<span id="busy" class="sub" style="visibility:'+(S.busy?'visible':'hidden')+'">불러오는 중…</span></div></header>'+tabs();
 var c=s.counts;
 h+='<div class="chips" style="margin-bottom:14px"><div class="chip"><b>'+c.total+'</b><span>이번 주 변동 ('+md(s.mon)+' 주)</span></div><div class="chip"><b>'+c.swap+'</b><span>교체</span></div><div class="chip"><b>'+c.cover+'</b><span>보강</span></div><div class="chip"><b>'+c.merge+'</b><span>합반</span></div><div class="chip warn"><b>'+c.warn+'</b><span>확인 필요</span></div><div class="chip todo"><b>'+c.neisTodo+'</b><span>나이스 미반영</span></div><div class="chip todo"><b>'+(c.unacked||0)+'</b><span>선생님 미확인</span></div></div>';
 h+='<div class="cols school"><div class="stack">';
 h+='<section class="card"><div class="head"><span class="title">이번 주 변동</span><span class="right sub">'+md(s.mon)+' ~ '+md(addDays(s.mon,4))+'</span></div>';
 if(!s.list.length)h+='<p class="empty-note">이번 주에는 시간표 변동이 없어요.</p>';
 else{h+='<div class="scroll"><table class="list"><tr><th>날짜</th><th>교시</th><th>반</th><th>유형</th><th>누가 · 어떻게</th><th>나이스</th></tr>';
  s.list.forEach(function(x){h+='<tr><td class="n">'+md(x.date)+'('+x.dow+')</td><td class="n">'+x.period+'</td><td class="n">'+esc(x.cls)+'</td><td class="n">'+esc(x.type)+'</td><td>'+(x.warn?'<span class="tag bad">확인 필요</span> '+esc(x.status.replace(/^⚠\s*/,'')):wlines(x))+(x.memo?'<div class="sub">메모: '+esc(x.memo)+'</div>':'')+'</td><td>'+(x.neis?'<span class="tag ok">반영</span>':'<span class="tag todo">미반영</span>')+'</td></tr>';});
  h+='</table></div>';}
 h+='</section>';
 var rows=s.rows.filter(function(r){return !S.onlyChanged||r.changed;});
 h+='<section class="card"><div class="head"><span class="title">'+md(s.date)+'('+s.dow+') 전체 선생님</span>'+schedBand(s.sched,s.date)+'<label class="tg right"><input type="checkbox" '+(S.onlyChanged?'checked':'')+' onchange="S.onlyChanged=this.checked;render()"> 변동 있는 선생님만</label></div>';
 if(!rows.length)h+='<p class="empty-note">'+(S.onlyChanged?'이날은 시간표가 바뀐 선생님이 없어요.':'선생님 정보가 없어요.')+'</p>';
 else{h+='<div class="scroll"><table class="all"><tr><th class="nm">선생님</th>';for(var p=1;p<=s.periods;p++)h+='<th>'+p+'교시</th>';h+='</tr>';
  rows.forEach(function(r){h+='<tr><td class="nm">'+esc(r.name)+'</td>';r.cells.forEach(function(l,i){var k=cellCls(l,r.conflicts[i+1]);h+='<td'+(k?' class="'+k+'"':'')+'>'+cellText(l)+'</td>';});h+='</tr>';});
  h+='</table></div>';}
 h+='<div class="legend"><span><i style="background:var(--chg-bg);border:1.5px solid var(--accent)"></i>들어가는 수업</span><span><i style="background:var(--off-bg);border:1px dashed var(--off-line)"></i>빠진 수업</span><span><i style="background:var(--bad-bg);border:1.5px solid var(--bad-fg)"></i>겹침</span></div></section>';
 h+='</div><div class="stack"><section class="card"><div class="head"><span class="title">'+esc(s.month.slice(5).replace(/^0/,''))+'월 보강·합반 횟수</span></div>';
 if(!s.monthList.length)h+='<p class="empty-note">이번 달 보강·합반이 아직 없어요.</p>';
 else{h+='<div class="mlist">';s.monthList.forEach(function(m){h+='<div class="mrow"><span>'+esc(m.name)+'</span><b>'+m.count+'회</b></div>';});h+='</div>';}
 h+='</section></div></div><p class="status">마지막 확인 '+esc(s.now)+' · 보기 전용이에요. 변동 처리는 수업계 시간표 시트에서 해요.</p>';
 document.getElementById('app').innerHTML=h;}
function sdate(v){S.sdate=v;loadSchool();}
function sday(n){S.sdate=addDays(S.school.date,n);loadSchool();}
function go(n){S.offset=n===0?0:S.offset+n;load();}
function dpick(ymd){S.dsel=ymd;render();}
function dmove(n){var d=S.data;if(!d||!d.days.length)return;var si=0;d.days.forEach(function(x,i){if(x.date===S.dsel)si=i;});var ni=si+n;
 if(ni>=0&&ni<d.days.length){S.dsel=d.days[ni].date;render();return;}
 if(ni>=d.days.length){S.dsel=addDays(d.mon,7);go(1);}else{S.dsel=addDays(d.mon,-3);go(-1);}}
function dtoday(){S.dsel=S.data?S.data.today:'';go(0);}
document.addEventListener('keydown',function(e){if(S.tab!=='me'||/INPUT|SELECT|TEXTAREA/.test((e.target||{}).tagName||''))return;if(e.key==='ArrowLeft')dmove(-1);else if(e.key==='ArrowRight')dmove(1);});
function reloadAll(){S.wk={};S.sc={};S.br={};S.brWait={};if(S.tab==='school')loadSchool(true);else if(S.tab==='browse')browseLoad();else load(true);}
var tick=0;setInterval(function(){tick++;var n=new Date(),m=n.getHours()*60+n.getMinutes(),wd=n.getDay();var school=wd>=1&&wd<=5&&m>=420&&m<=1110;if(document.hidden)return;if(school||tick%6===0)reloadAll();},600000);
applyZoom(getZoom());
var INIT=/*INIT*/null,BW0=/*BW*/null,TAB0=/*TAB*/'';
if(BW0&&BW0.ok)S.br[0]={d:BW0,t:now()};
if(INIT&&INIT.ok){S.wk[0]={d:INIT,t:now()};show(0,INIT);prefetch();if(INIT.name||INIT.isAdmin)setTimeout(function(){bwGet(0,function(){});bwPrefetch();},1500);}else load();
</script></body></html>`;
}

/* ======================= 변동 등록 창 (시간표에서 클릭) ======================= */

function openChangeDialog() {
  requireEditor_();
  ensureChangeSheet_(SpreadsheetApp.getActive());
  var html = HtmlService.createHtmlOutput(adminHtml_()).setWidth(1240).setHeight(820);
  SpreadsheetApp.getUi().showModalDialog(html, '변동 등록 · 시간표에서 클릭');
}

/** 학년: '2-3' → '2', '3학년 모둠학습실2' → '3', 그 밖은 '기타' */
function gradeOf_(cls) { var m = String(cls).match(/^(\d)(?:-|학년)/); return m ? m[1] : '기타'; }
/** 전체 보기용 반 목록: 일반 반(1-1…) 먼저, 그 뒤에 특별실(학년 → 이름 순) */
function allClasses_(base) {
  var cls = [], rooms = [];
  base.forEach(function (b) { var l = /^\d+-\d+$/.test(b.cls) ? cls : rooms; if (l.indexOf(b.cls) < 0) l.push(b.cls); });
  cls.sort(clsSort_);
  rooms.sort(function (a, b) { var ga = gradeOf_(a), gb = gradeOf_(b); return ga < gb ? -1 : ga > gb ? 1 : (a < b ? -1 : a > b ? 1 : 0); });
  return cls.concat(rooms);
}
function clsSort_(a, b) {
  var ma = String(a).match(/^(\d+)-(\d+)$/), mb = String(b).match(/^(\d+)-(\d+)$/);
  if (ma && mb) return (ma[1] - mb[1]) || (ma[2] - mb[2]);
  if (ma) return -1;
  if (mb) return 1;
  return a < b ? -1 : a > b ? 1 : 0;
}

function adminInit() {
  requireEditor_();
  var s = readSettings_(), base = readBase_(), teachers = readTeachers_();
  var subj = {};
  teachers.forEach(function (t) { subj[t.name] = t.subject; });
  var names = teachers.map(function (t) { return t.name; });
  base.forEach(function (b) { if (names.indexOf(b.name) < 0) names.push(b.name); });
  var cls = [];
  base.forEach(function (b) { if (cls.indexOf(b.cls) < 0) cls.push(b.cls); });
  cls.sort(clsSort_);
  var today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  return {
    teachers: names.map(function (n) { return { name: n, subject: subj[n] || '' }; }),
    classes: cls, today: today, mon: mondayOf(today), periods: Number(s['하루 교시 수']) || 7
  };
}

/** kind: 'teacher' | 'class' → 그 주 5일, 교시별 수업 목록 (변동 반영) */
/** 창에서 담아 둔(아직 등록 안 한) 변동 → 계산용 줄 */
function pendingEvents_(events) {
  return (events || []).map(function (e, i) {
    return { row: 90000 + i, type: String(e.type), cls: normCls(e.cls), date: String(e.date), period: Number(e.period),
             date2: String(e.date2 || ''), period2: Number(e.period2) || 0, cls2: normCls(e.cls2 || ''),
             teacher: String(e.teacher || ''), memo: String(e.memo || ''), status: '', notify: '', neis: false };
  });
}
/** 등록된 변동 + 담아 둔 변동을 차례로 적용한 결과 */
function changesWith_(pend) {
  if (!pend || !pend.length) return readChanges_();
  return expandEvents_(readEvents_().concat(pendingEvents_(pend)), readBase_()).atomics;
}

function adminWeek(kind, key, mon, pend) {
  requireEditor_();
  var base = readBase_(), changes = changesWith_(pend);
  var days = [];
  for (var i = 0; i < 5; i++) {
    var d = addDays(mon, i);
    var day = buildDay(d, base, changes);
    var cells = {};
    Object.keys(day.slots).forEach(function (n) {
      Object.keys(day.slots[n]).forEach(function (p) {
        day.slots[n][p].forEach(function (e) {
          if (kind === 'teacher' ? n === key : e.cls === key) {
            (cells[p] = cells[p] || []).push({ name: n, cls: e.cls, subject: e.subject, room: e.room, status: e.status, type: e.type,
                                             conflict: !!(day.conflicts[n] && day.conflicts[n][p]) });
          }
        });
      });
    });
    days.push({ date: d, dow: dowOf(d), cells: cells });
  }
  return { kind: kind, key: key, mon: mon, days: days };
}

/** 그 날짜·교시에 비어 있는 선생님. 이번 달 보강·합반 횟수가 적은 순 */
function adminFree(date, period, pend, cls, srcName) {
  requireEditor_();
  var base = readBase_(), changes = changesWith_(pend), teachers = readTeachers_();
  var day = buildDay(date, base, changes);
  var ci = coverInfo_(changes, base, date, cls), subj = '';
  teachers.forEach(function (t) { if (t.name === srcName) subj = t.subject; });
  var out = [];
  teachers.forEach(function (t) {
    var sl = day.slots[t.name] || {};
    var busy = (sl[period] || []).some(function (e) { return e.status !== 'removed'; });
    if (busy) return;
    var load = 0;
    Object.keys(sl).forEach(function (p) { if (sl[p].some(function (e) { return e.status !== 'removed'; })) load++; });
    out.push({ name: t.name, subject: t.subject, month: ci.month(t.name), term: ci.term(t.name), load: load,
               admin: ci.admin(t), knows: ci.knows(t.name), same: !!subj && t.subject === subj });
  });
  out.sort(coverSort_);
  return markRec_(out);
}

/** 고른 수업(src)과 맞바꿀 수 있는 수업: 두 선생님이 서로 상대 시간에 비어 있어야 함 */
function adminSwapCheck(src, kind, key, mon, pend) {
  requireEditor_();
  var base = readBase_(), changes = changesWith_(pend);
  var cache = {};
  function day(d) { return cache[d] || (cache[d] = buildDay(d, base, changes)); }
  function busy(name, d, p) {
    var l = ((day(d).slots[name] || {})[p]) || [];
    return l.some(function (e) { return e.status !== 'removed'; });
  }
  var ok = {};
  for (var i = 0; i < 5; i++) {
    var d = addDays(mon, i), dd = day(d);
    Object.keys(dd.slots).forEach(function (n) {
      Object.keys(dd.slots[n]).forEach(function (p) {
        dd.slots[n][p].forEach(function (e) {
          if (e.status === 'removed' || n === src.name) return;
          if (!(kind === 'teacher' ? n === key : e.cls === key)) return;
          if (!busy(src.name, d, Number(p)) && !busy(n, src.date, Number(src.period))) ok[d + '|' + p + '|' + n + '|' + e.cls] = true;
        });
      });
    });
  }
  // 선생님 보기의 빈 칸용: 그 주 같은 반(src.cls)의 다른 선생님 수업
  var same = {};
  for (var j = 0; j < 5; j++) {
    var d2 = addDays(mon, j), d2d = day(d2);
    Object.keys(d2d.slots).forEach(function (n) {
      if (n === src.name) return;
      Object.keys(d2d.slots[n]).forEach(function (p) {
        d2d.slots[n][p].forEach(function (e) {
          if (e.status === 'removed' || e.cls !== src.cls) return;
          same[d2 + '|' + p] = { date: d2, dow: dowOf(d2), period: Number(p), name: n, cls: e.cls, subject: e.subject, room: e.room, status: e.status,
                                ok: !busy(src.name, d2, Number(p)) && !busy(n, src.date, Number(src.period)) };
        });
      });
    });
  }
  return { ok: ok, same: same };
}

/** 합반 후보: 그 날짜·교시에 수업 중인 선생님. 같은 학년·같은 과목 수업이 위로 */
function adminBusy(date, period, srcName, srcCls, srcSubject, pend) {
  requireEditor_();
  var base = readBase_(), changes = changesWith_(pend);
  var day = buildDay(date, base, changes);
  var grade = String(srcCls).charAt(0);
  var out = [];
  Object.keys(day.slots).forEach(function (n) {
    if (n === srcName) return;
    ((day.slots[n] || {})[period] || []).forEach(function (e) {
      if (e.status === 'removed') return;
      var score = (e.subject === srcSubject ? 2 : 0) + (String(e.cls).charAt(0) === grade ? 1 : 0);
      out.push({ name: n, cls: e.cls, subject: e.subject, room: e.room, score: score });
    });
  });
  out.sort(function (a, b) { return (b.score - a.score) || clsSort_(a.cls, b.cls); });
  return out;
}

function ymdToLocalDate_(ymd) { var p = ymd.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }

/** 창에서 고른 변동을 검사한 뒤 변동 탭에 추가 */
/** 창에서 고른 변동(한 건 = 한 줄)을 검사한 뒤 변동 탭에 추가 */
function adminRegister(events, view) {
  requireEditor_();
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    var base = readBase_(), existing = readEvents_();
    var pending = pendingEvents_(events);
    var exp = expandEvents_(existing.concat(pending), base);
    var problems = [];
    pending.forEach(function (p) { if (exp.err[p.row]) problems.push(exp.err[p.row].replace(/^⚠\s*/, '')); });
    var dates = {};
    exp.atomics.forEach(function (a) { if (a.eventRow >= 90000) dates[a.date] = true; });
    Object.keys(dates).forEach(function (d) {
      var day = buildDay(d, base, exp.atomics);
      exp.atomics.forEach(function (a) {
        if (a.eventRow < 90000 || a.date !== d) return;
        var m = day.rowStatus[a.row] || '';
        if (m.charAt(0) === '⚠') problems.push(mdS_(a.date) + ' ' + a.period + '교시: ' + m.replace(/^⚠\s*/, ''));
      });
    });
    if (problems.length) return { ok: false, problems: problems };

    var sh = ensureChangeSheet_(SpreadsheetApp.getActive());
    var n = Math.max(sh.getLastRow() - 1, 1);
    var colA = sh.getRange(2, 1, n, COL.DATE).getValues();
    var last = 1;
    for (var i = 0; i < colA.length; i++) if (String(colA[i][0]).trim() || colA[i][COL.DATE - 1]) last = i + 2;
    var start = last + 1;
    var mailOn = String(readSettings_()['메일 알림']).trim() === '사용';
    var stamp = mailOn ? '대기 ' + Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm') : '';
    var vals = pending.map(function (p) {
      return [p.type, p.cls, ymdToLocalDate_(p.date), p.period, p.date2 ? ymdToLocalDate_(p.date2) : '', p.period2 || '',
              p.cls2, p.teacher, p.memo, '', '', '', stamp];
    });
    sh.getRange(start, COL.CLS, vals.length, 1).setNumberFormat('@');
    sh.getRange(start, COL.CLS2, vals.length, 1).setNumberFormat('@');
    sh.getRange(start, 1, vals.length, vals[0].length).setValues(vals);
    sh.getRange(start, COL.DATE, vals.length, 1).setNumberFormat('yyyy-mm-dd (ddd)');
    sh.getRange(start, COL.DATE2, vals.length, 1).setNumberFormat('yyyy-mm-dd (ddd)');
    bumpVersion_();
    validateAll_();
    // 전체현황·시수 탭은 띄워 둔 날짜에 변동이 들어갔을 때만 다시 그림 (가장 오래 걸리는 부분이라)
    var touched = {};
    pending.forEach(function (p) { touched[p.date] = 1; if (p.date2) touched[p.date2] = 1; });
    var ss = SpreadsheetApp.getActive(), o = ss.getSheetByName(SH.O), hs = ss.getSheetByName(SH.H);
    try {
      if (o && touched[toYmd_(o.getRange('B1').getValue())]) refreshOverview();
      if (hs && touched[toYmd_(hs.getRange('B1').getValue())]) refreshHours();
    } catch (err) { }
    var res = { ok: true, count: vals.length, start: start };
    // 창에서 보고 있던 주간 시간표를 같이 돌려줘서 한 번 더 받아 오지 않게
    if (view && view.kind && view.key && view.mon) { try { res.week = adminWeek(view.kind, view.key, view.mon); } catch (err) { } }
    return res;
  } finally {
    lock.releaseLock();
  }
}

/* ======================= 출장·연수 일괄 보강 ======================= */
function openBulkDialog() {
  requireEditor_();
  ensureChangeSheet_(SpreadsheetApp.getActive());
  var html = HtmlService.createHtmlOutput(bulkHtml_()).setWidth(820).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, '출장·연수 일괄 보강');
}
/** 한 선생님의 하루 수업과, 시간마다 들어갈 수 있는 선생님 후보 */
function adminDayLessons(name, date) {
  requireEditor_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) throw new Error('날짜를 골라 주세요.');
  var s = readSettings_(), base = readBase_(), changes = readChanges_(), teachers = readTeachers_();
  var periods = Number(s['하루 교시 수']) || 7;
  var day = buildDay(date, base, changes);
  var subj = {};
  teachers.forEach(function (x) { subj[x.name] = x.subject; });
  var cinf = {};
  function liveAt(n, p) { return (((day.slots[n] || {})[p]) || []).filter(function (e) { return e.status !== 'removed'; }); }
  var load = {};
  teachers.forEach(function (x) { var k = 0; for (var p = 1; p <= periods; p++) if (liveAt(x.name, p).length) k++; load[x.name] = k; });
  var lessons = [];
  for (var p = 1; p <= periods; p++) {
    var all = ((day.slots[name] || {})[p]) || [];
    all.forEach(function (e) {
      var item = { period: p, cls: e.cls, subject: e.subject, note: '', cands: [] };
      var ci = cinf[e.cls] || (cinf[e.cls] = coverInfo_(changes, base, date, e.cls));
      if (e.status === 'removed') item.note = '이미 다른 선생님이 들어가요';
      else if (e.status === 'added') item.note = '변동으로 들어간 수업이에요. 변동 등록 창에서 처리해 주세요';
      else {
        teachers.forEach(function (x) {
          if (x.name === name || liveAt(x.name, p).length) return;
          item.cands.push({ name: x.name, subject: x.subject, month: ci.month(x.name), term: ci.term(x.name), load: load[x.name] || 0,
                            same: !!x.subject && x.subject === subj[name], knows: ci.knows(x.name), admin: ci.admin(x) });
        });
        item.cands.sort(coverSort_);
        markRec_(item.cands);
      }
      lessons.push(item);
    });
  }
  var off = [];
  try { off = (scheduleWeek_(mondayOf(date))[date] || []).filter(function (x) { return x.off; }).map(function (x) { return x.n; }); } catch (e) { }
  return { name: name, date: date, dow: dowOf(date), lessons: lessons, off: off };
}

function bulkHtml_() {
  return String.raw`<!doctype html><html lang="ko"><head><meta charset="utf-8">
<style>
:root{--bg:#F6F6F3;--surface:#FFFFFF;--line:#E2E2DD;--line-soft:#EDEDE8;--fg:#1A1C1E;--muted:#5F6368;--faint:#8A8F94;
--accent:#E8590C;--chg-bg:#FFF1E7;--chg-fg:#9A3412;--bad-bg:#FBE4E6;--bad-fg:#9F1239;--ok-bg:#E6F4EA;--ok-fg:#14532D}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:"Noto Sans KR","Malgun Gothic",system-ui,sans-serif;font-size:14px}
button,select,input{font-family:inherit;color:inherit;font-size:14px}
.wrap{padding:14px;display:flex;flex-direction:column;gap:12px;height:100vh}
.top{display:flex;flex-wrap:wrap;gap:8px;align-items:flex-end;background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:12px}
label.f{display:flex;flex-direction:column;gap:4px;font-size:12px;color:var(--muted)}
select,input,.btn{min-height:36px;border:1px solid var(--line);border-radius:10px;background:var(--surface);padding:0 10px}
.btn{cursor:pointer}.btn.primary{background:var(--fg);color:var(--bg);border-color:var(--fg);font-weight:700}.btn:disabled{opacity:.5;cursor:default}
.box{flex:1;overflow:auto;background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:6px 12px}
table{border-collapse:collapse;width:100%}th{font-size:12px;color:var(--muted);text-align:left;padding:8px 6px;border-bottom:1px solid var(--line)}
td{padding:8px 6px;border-bottom:1px solid var(--line-soft);vertical-align:middle}td.p{width:56px;font-weight:700}td.c{width:180px}
td select{width:100%}.note{color:var(--faint);font-size:13px}
.msg{border-radius:10px;padding:10px 12px;line-height:1.6}.msg.ok{background:var(--ok-bg);color:var(--ok-fg)}.msg.bad{background:var(--bad-bg);color:var(--bad-fg)}
.foot{display:flex;gap:8px;align-items:center}.foot .sp{flex:1;color:var(--muted);font-size:13px}
.hint{color:var(--muted);padding:16px 4px;line-height:1.7}
</style></head><body><div class="wrap">
<div class="top">
 <label class="f">선생님<select id="who"></select></label>
 <label class="f">날짜<input type="date" id="date"></label>
 <label class="f">사유 (메모)<input id="memo" value="출장" style="width:120px"></label>
 <button class="btn" onclick="loadDay()">수업 불러오기</button>
</div>
<div id="msg"></div>
<div class="box" id="list"><p class="hint">선생님과 날짜를 고르고 [수업 불러오기]를 누르면 그날 수업이 나와요.<br>
시간마다 들어갈 선생님이 이번 달·이번 학기 보강·합반이 적은 순서로 미리 골라져 있어요. (교장·교감 선생님은 자동으로 고르지 않아요) 바꾸고 싶은 칸만 고치면 돼요.<br>
교체나 합반은 [변동 등록 (시간표에서 클릭)] 창에서 해 주세요.</p></div>
<div class="foot"><span class="sp" id="sum"></span><button class="btn" onclick="google.script.host.close()">닫기</button><button class="btn primary" id="go" onclick="register()" disabled>보강 등록</button></div>
</div>
<script>
var D=null;
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function msg(kind,html){document.getElementById('msg').innerHTML=html?'<div class="msg '+kind+'">'+html+'</div>':'';}
google.script.run.withSuccessHandler(function(i){var s=document.getElementById('who');s.innerHTML='<option value="">선생님 고르기</option>'+i.teachers.map(function(t){return '<option>'+esc(t.name)+'</option>';}).join('');document.getElementById('date').value=i.today;}).withFailureHandler(function(e){msg('bad',esc(e.message));}).adminInit();
function loadDay(keep){var n=document.getElementById('who').value,d=document.getElementById('date').value;if(!n||!d){msg('bad','선생님과 날짜를 골라 주세요.');return;}
 if(!keep)msg('','');document.getElementById('list').innerHTML='<p class="hint">불러오는 중이에요...</p>';
 google.script.run.withSuccessHandler(function(r){D=r;draw();}).withFailureHandler(function(e){msg('bad',esc(e.message));}).adminDayLessons(n,d);}
function draw(){var h='',extra={};
 if(D.off&&D.off.length)msg('bad','이날은 학사일정상 쉬는 날('+esc(D.off.join(', '))+')이에요. 날짜를 다시 확인해 주세요.');
 if(!D.lessons.length){document.getElementById('list').innerHTML='<p class="hint">'+esc(D.name)+' 선생님은 이날 수업이 없어요.</p>';sum();return;}
 h+='<table><tr><th>교시</th><th>반 · 과목</th><th>들어갈 선생님</th></tr>';
 D.lessons.forEach(function(l,i){h+='<tr><td class="p">'+l.period+'교시</td><td class="c"><b>'+esc(l.cls)+'</b> '+esc(l.subject)+'</td><td>';
  if(l.note){h+='<span class="note">'+esc(l.note)+'</span>';}
  else if(!l.cands.length){h+='<span class="note">이 시간에 빈 선생님이 없어요</span>';}
  else{var best=null,bs=1e9;l.cands.forEach(function(c){if(c.admin)return;var sc=(c.month+(extra[c.name]||0))*10000+(c.term||0)*100+c.load+(extra[c.name]||0);if(sc<bs){bs=sc;best=c.name;}});if(best)extra[best]=(extra[best]||0)+1;
   h+='<select data-i="'+i+'" onchange="sum()"><option value="">— 이 시간은 처리 안 함</option>'+l.cands.map(function(c){return '<option value="'+esc(c.name)+'"'+(c.name===best?' selected':'')+'>'+esc(c.name)+(c.subject?' · '+esc(c.subject):'')+(c.knows?' (이 반 수업함)':c.same?' (같은 과목)':'')+(c.admin?' (관리자)':'')+' · 이번 달 '+c.month+'회 · 학기 '+(c.term||0)+'회 · 이날 '+c.load+'시간</option>';}).join('')+'</select>';}
  h+='</td></tr>';});
 document.getElementById('list').innerHTML=h+'</table>';sum();}
function picks(){var out=[];document.querySelectorAll('select[data-i]').forEach(function(s){if(s.value){var l=D.lessons[+s.dataset.i];out.push({type:'보강',cls:l.cls,date:D.date,period:l.period,teacher:s.value,memo:document.getElementById('memo').value});}});return out;}
function sum(){var n=D?picks().length:0;document.getElementById('sum').textContent=n?n+'개 시간을 보강으로 등록해요.':'';var b=document.getElementById('go');b.disabled=!n;b.textContent=n?n+'건 보강 등록':'보강 등록';}
function register(){var ev=picks();if(!ev.length)return;var b=document.getElementById('go');b.disabled=true;b.textContent='등록하는 중…';
 google.script.run.withSuccessHandler(function(r){if(r.ok){msg('ok',r.count+'건을 변동 탭 '+r.start+'행부터 등록했어요. 관련 선생님께 알림이 가요.');loadDay(true);}else{msg('bad','등록하지 못했어요.<br>'+r.problems.map(esc).join('<br>'));sum();}})
 .withFailureHandler(function(e){msg('bad',esc(e.message));sum();}).adminRegister(ev);}
</script></body></html>`;
}

function adminHtml_() {
  return String.raw`<!doctype html><html lang="ko"><head><meta charset="utf-8">
<style>
:root{--bg:#F6F6F3;--surface:#FFFFFF;--line:#E2E2DD;--line-soft:#EDEDE8;--fg:#1A1C1E;--muted:#5F6368;--faint:#8A8F94;
--accent:#E8590C;--chg-bg:#FFF1E7;--chg-fg:#9A3412;--info-bg:#E3EBFF;--info-fg:#1E3A8A;--info-line:#3B6FD8;--off-bg:#F1F1EC;--off-line:#A3A3A0;--bad-bg:#FBE4E6;--bad-fg:#9F1239;--ok-bg:#E6F4EA;--ok-fg:#14532D}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font-family:"Noto Sans KR","Malgun Gothic",system-ui,sans-serif;font-size:14px}
button,select,input{font-family:inherit;color:inherit;font-size:14px}
.top{display:flex;flex-wrap:wrap;gap:8px;align-items:center;padding:10px 12px;background:var(--surface);border-bottom:1px solid var(--line)}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:10px;overflow:hidden}
.seg button{border:0;background:var(--surface);padding:7px 12px;cursor:pointer}.seg button.on{background:var(--fg);color:var(--bg);font-weight:700}
select,.btn{min-height:36px;border:1px solid var(--line);border-radius:10px;background:var(--surface);padding:0 10px;cursor:pointer}
.btn.primary{background:var(--fg);color:var(--bg);border-color:var(--fg);font-weight:700}.btn.warn{background:var(--chg-fg);color:#fff;border-color:var(--chg-fg)}
.wk{font-weight:700;min-width:150px;text-align:center}
.main{display:grid;grid-template-columns:minmax(0,1fr) 340px;gap:12px;padding:12px;height:calc(100vh - 58px)}
.box{background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:10px;overflow:auto}
table{border-collapse:separate;border-spacing:4px;width:100%;table-layout:fixed}
th{font-size:13px;color:var(--muted);padding:4px 0}th.today{background:var(--fg);color:var(--bg);border-radius:8px}
td{height:64px;border:1px solid var(--line-soft);border-radius:8px;vertical-align:middle;text-align:center;padding:2px}
td.pl{border:0;width:28px;color:var(--muted);font-weight:700}
.ent{display:block;width:100%;border:0;background:transparent;border-radius:6px;padding:4px 2px;cursor:pointer;line-height:1.3}
.ent:hover{background:#00000010}.ent b{display:block;font-size:14px}.ent small{display:block;font-size:11px;color:var(--muted)}
.ent.added{background:var(--chg-bg);color:var(--chg-fg)}.ent.added small{color:var(--chg-fg)}
.ent.room{background:var(--info-bg);color:var(--info-fg)}.ent.removed{color:var(--faint);cursor:default;text-decoration:line-through}.ent.removed:hover{background:transparent}
.ent.conflict{background:var(--bad-bg);color:var(--bad-fg)}
.ent.can{box-shadow:inset 0 0 0 2px #2E9E5B}.ent.cant{opacity:.35}
.ent.ghost{border:1px dashed var(--line);color:var(--muted);background:transparent}.ent.ghost b{font-size:12px;font-weight:500}.ent.ghost.can{color:var(--fg)}
.ent.sel{outline:3px solid var(--accent)}.ent.tgt{outline:3px solid var(--info-line)}
.side h3{margin:2px 0 8px;font-size:16px}.hint{color:var(--muted);line-height:1.6;margin:6px 0}
.card{border:1px solid var(--line);border-radius:12px;padding:10px;margin:8px 0;line-height:1.5}
.card.src{border:2px solid var(--accent)}.card.tgt{border:2px solid var(--info-line)}
.acts{display:grid;grid-template-columns:1fr 1fr;gap:6px;margin:8px 0}
.free{display:flex;flex-direction:column;gap:4px;max-height:280px;overflow:auto}
.free button{display:flex;justify-content:space-between;gap:8px;text-align:left;border:1px solid var(--line);background:var(--surface);border-radius:10px;padding:8px 10px;cursor:pointer}
.free button:hover{border-color:var(--fg)}.free small{color:var(--muted)}
.free button.cv{flex-direction:column;align-items:stretch;gap:2px}.free i{white-space:nowrap}
.free i.rec{font-style:normal;font-size:11px;font-weight:700;color:#fff;background:var(--accent);border-radius:5px;padding:1px 5px}.free i.tg{font-style:normal;font-size:11px;color:#1E3A8A;background:#E6EEFF;border-radius:5px;padding:1px 5px}
.free button.adm{opacity:.6}
.prev{background:var(--off-bg);border-radius:10px;padding:10px;line-height:1.7;margin:8px 0}
.msg{border-radius:10px;padding:10px;margin:8px 0;line-height:1.6}.msg.ok{background:var(--ok-bg);color:var(--ok-fg)}.msg.bad{background:var(--bad-bg);color:var(--bad-fg)}
input.memo{width:100%;min-height:34px;border:1px solid var(--line);border-radius:8px;padding:0 8px}
.loading{color:var(--muted);padding:20px}
.ent.queued{outline:2px dashed var(--accent);outline-offset:-2px;opacity:.75}
.qbox{border:2px solid var(--accent);background:var(--chg-bg)}.qbox ol{margin:6px 0 4px;padding-left:20px;font-size:13px;line-height:1.6}
.qbox .x{border:0;background:none;color:var(--bad-fg);font-weight:700;cursor:pointer;font-size:14px;padding:0 4px}
</style></head><body>
<div class="top">
  <div class="seg"><button id="vC" class="on" onclick="setKind('class')">반 보기</button><button id="vT" onclick="setKind('teacher')">선생님 보기</button></div>
  <select id="keySel" onchange="setKey(this.value)"></select>
  <button class="btn" onclick="week(-1)">◀</button><span class="wk" id="wk"></span><button class="btn" onclick="week(1)">▶</button>
  <button class="btn" onclick="week(0)">이번 주</button>
</div>
<div class="main"><div class="box" id="grid"><div class="loading">불러오는 중이에요...</div></div><div class="box side" id="side"></div></div>
<script>
var S={okset:null,same:null,init:null,kind:'class',key:'',mon:'',data:null,mode:'',src:null,tgt:null,act:'',free:null,msg:null,busy:false,keys:{teacher:'',class:''}};
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];});}
function md(y){return y.slice(5).replace('-','/');}
function addDays(ymd,n){var p=ymd.split('-');var d=new Date(Date.UTC(+p[0],+p[1]-1,+p[2]+n));return d.toISOString().slice(0,10);}
function DOW(ymd){var p=ymd.split('-');return '일월화수목금토'.charAt(new Date(Date.UTC(+p[0],+p[1]-1,+p[2])).getUTCDay());}
// 읽기만 하는 요청은 한 번 받은 결과를 기억해 두고 바로 씀 (등록하면 비움)
var MEMO={},PEND={},RO={adminInit:1,adminWeek:1,adminSwapCheck:1,adminFree:1,adminBusy:1};
function run(fn,args,ok,quiet){var k=fn+'|'+JSON.stringify(args);
 if(RO[fn]&&MEMO[k]){ok(MEMO[k]);return;}
 if(RO[fn]&&PEND[k]){PEND[k].push(ok);if(!quiet)S.busy=true;return;}
 if(RO[fn])PEND[k]=[ok];if(!quiet)S.busy=true;
 var r=google.script.run.withSuccessHandler(function(x){if(RO[fn]){MEMO[k]=x;var w=PEND[k]||[];delete PEND[k];if(!quiet||w.length>1)S.busy=false;w.forEach(function(f){f(x);});}else{S.busy=false;ok(x);}})
  .withFailureHandler(function(e){delete PEND[k];if(quiet)return;S.busy=false;S.msg={bad:true,text:'오류: '+(e&&e.message)};side();});r[fn].apply(r,args);}
function pre(fn,args){run(fn,args,function(){},true);}
function start(){run('adminInit',[],function(d){S.init=d;S.mon=d.mon;S.keys.teacher=d.teachers.length?d.teachers[0].name:'';S.keys['class']=d.classes.length?d.classes[0]:'';S.key=S.keys['class'];fillSel();load();});}
function fillSel(){var el=document.getElementById('keySel'),h='';
 if(S.kind==='teacher'){S.init.teachers.forEach(function(t){h+='<option value="'+esc(t.name)+'"'+(t.name===S.key?' selected':'')+'>'+esc(t.name)+(t.subject?' · '+esc(t.subject):'')+'</option>';});}
 else{S.init.classes.forEach(function(c){h+='<option value="'+esc(c)+'"'+(c===S.key?' selected':'')+'>'+esc(c)+'</option>';});}
 el.innerHTML=h;document.getElementById('vT').className=S.kind==='teacher'?'on':'';document.getElementById('vC').className=S.kind==='class'?'on':'';}
function setKind(k){S.keys[S.kind]=S.key;S.kind=k;S.key=S.keys[k];fillSel();load();}
function setKey(v){S.key=v;S.keys[S.kind]=v;load();}
function week(n){S.mon=n===0?S.init.mon:addDays(S.mon,7*n);load();}
function PQ(){return (S.queue||[]).map(function(q){return q.ev;});}
function load(keep){document.getElementById('wk').textContent=md(S.mon)+' ~ '+md(addDays(S.mon,4));if(!keep)document.getElementById('grid').innerHTML='<div class="loading">불러오는 중이에요...</div>';
 run('adminWeek',[S.kind,S.key,S.mon,PQ()],function(d){S.data=d;grid();side();checkSwap();
  setTimeout(function(){pre('adminWeek',[S.kind,S.key,addDays(S.mon,7),PQ()]);pre('adminWeek',[S.kind,S.key,addDays(S.mon,-7),PQ()]);},300);});}
function checkSwap(){S.okset=null;S.same=null;if(!S.src||!(S.mode===''||S.mode==='swap')||!S.data){grid();return;}var s=S.src;
 run('adminSwapCheck',[{date:s.date,period:s.period,name:s.name,cls:s.cls},S.kind,S.key,S.mon,PQ()],function(o){S.okset=o.ok;S.same=o.same;grid();side();
  pre('adminFree',[s.date,s.period,PQ(),s.cls,s.name]);pre('adminBusy',[s.date,s.period,s.name,s.cls,s.subject,PQ()]);});}
function same(a,b){return a&&b&&a.date===b.date&&a.period===b.period&&a.name===b.name&&a.cls===b.cls;}
function grid(){var d=S.data,P=S.init.periods,h='<table><tr><th style="width:28px"></th>';
 d.days.forEach(function(x){h+='<th'+(x.date===S.init.today?' class="today"':'')+'>'+x.dow+' '+md(x.date)+'</th>';});h+='</tr>';
 for(var p=1;p<=P;p++){h+='<tr><td class="pl">'+p+'</td>';
  d.days.forEach(function(x,di){var L=x.cells[p]||[];h+='<td>';
   var live=L.filter(function(e){return e.status!=='removed';});
   if(S.kind==='teacher'&&S.src&&S.same&&(S.mode===''||S.mode==='swap')&&!live.length){var g=S.same[x.date+'|'+p];
    if(g){var gi={date:g.date,period:g.period,name:g.name,cls:g.cls};var gc='ent ghost '+(g.ok?'can':'cant')+(same(gi,S.tgt)?' tgt':'');
     h+='<button class="'+gc+'" onclick="pickGhost(\''+x.date+'\','+p+')" title="'+esc(g.cls+' '+g.subject+' · '+g.name)+'"><b>'+esc(g.cls+' '+g.subject)+'</b><small>↔ '+esc(g.name)+' 선생님</small></button>';}}
   L.forEach(function(e,ei){var c='ent';if(e.conflict&&e.status!=='removed')c+=' conflict';else if(e.status==='added')c+=' added';else if(e.status==='room')c+=' room';else if(e.status==='removed')c+=' removed';
    var it={date:x.date,dow:x.dow,period:p,name:e.name,cls:e.cls,subject:e.subject,room:e.room,status:e.status};
    if(same(it,S.src))c+=' sel';if(same(it,S.tgt))c+=' tgt';var qd=e.status!=='removed'&&queued(x.date,p,e.cls);if(qd)c+=' queued';
    if(S.okset&&S.src&&!same(it,S.src)&&e.status!=='removed'&&(S.mode===''||S.mode==='swap')){c+=S.okset[x.date+'|'+p+'|'+e.name+'|'+e.cls]?' can':' cant';}
    var tg=(e.status==='added'?'['+(e.type==='자습'?'감독':e.type)+'] ':''),top=S.kind==='teacher'?e.cls:e.subject,sub=tg+(S.kind==='teacher'?e.subject:e.name)+(e.room?' · '+e.room:'');
    h+='<button class="'+c+'" '+(e.status==='removed'?'disabled':'onclick="pick('+di+','+p+','+ei+')"')+' title="'+esc(e.name+' · '+e.cls+' '+e.subject)+'"><b>'+esc(top)+'</b><small>'+esc(sub)+(e.status==='removed'?' (빠짐)':'')+'</small></button>';});
   h+='</td>';});h+='</tr>';}
 document.getElementById('grid').innerHTML=h+'</table>';}
function pick(di,p,ei){var x=S.data.days[di],e=x.cells[p][ei];var it={date:x.date,dow:x.dow,period:p,name:e.name,cls:e.cls,subject:e.subject,room:e.room,status:e.status};S.msg=null;
 if(S.src&&same(it,S.src)){reset();return;}
 if(S.src&&(S.mode===''||S.mode==='swap')){S.mode='swap';S.act='swap';if(same(it,S.src)){S.msg={bad:true,text:'같은 수업이에요. 다른 수업을 골라 주세요.'};}else if(it.name===S.src.name){S.msg={bad:true,text:'같은 선생님의 수업끼리는 맞교환할 수 없어요. 다른 선생님 수업을 골라 주세요.'};}else{S.tgt=it;}}
 else{S.src=it;S.tgt=null;S.mode='';S.act='';S.free=null;S.okset=null;grid();side();checkSwap();return;}
 grid();side();}
function pickGhost(date,p){var g=S.same&&S.same[date+'|'+p];if(!g)return;S.msg=null;S.mode='swap';S.act='swap';
 S.tgt={date:g.date,dow:g.dow,period:g.period,name:g.name,cls:g.cls,subject:g.subject,room:g.room,status:g.status};grid();side();}
function lab(it){return md(it.date)+'('+it.dow+') '+it.period+'교시 · '+esc(it.cls)+' '+esc(it.subject)+'<br><small>'+esc(it.name)+' 선생님</small>';}
function act(a){S.act=a;S.msg=null;S.tgt=null;S.free=null;if(a!=='swap')S.okset=null;
 if(a==='swap'){S.mode='swap';}
 else if(a==='보강'){S.mode='cover';run('adminFree',[S.src.date,S.src.period,PQ(),S.src.cls,S.src.name],function(f){S.free=f;side();});}
 else if(a==='합반'){S.mode='merge';run('adminBusy',[S.src.date,S.src.period,S.src.name,S.src.cls,S.src.subject,PQ()],function(f){S.free=f;side();});}
 grid();side();}
function reset(){S.src=null;S.tgt=null;S.mode='';S.act='';S.free=null;S.okset=null;grid();side();}
function rowsFor(){var s=S.src,m=document.getElementById('memo'),memo=m?m.value:'';
 if(S.mode==='swap'&&S.tgt){var t=S.tgt;return [{type:'교체',cls:s.cls,date:s.date,period:s.period,date2:t.date,period2:t.period,cls2:(t.cls!==s.cls?t.cls:''),teacher:'',memo:memo}];}
 if(S.mode==='cover'&&S.cover){return [{type:'보강',cls:s.cls,date:s.date,period:s.period,teacher:S.cover,memo:memo}];}
 if(S.mode==='merge'&&S.cover){return [{type:'합반',cls:s.cls,date:s.date,period:s.period,cls2:S.coverCls,teacher:'',memo:memo}];}
 return [];}
function chooseCover(n,c){S.cover=n;S.coverCls=c||'';side();}
function submit(){var rows=rowsFor();if(!rows.length)return;if(S.queue.length){var ev=rows[0];S.queue.push({ev:ev,keys:slotKeys(ev),text:qText()});submitQueue();return;}S.msg={text:'등록하는 중이에요...'};side();
 run('adminRegister',[rows,{kind:S.kind,key:S.key,mon:S.mon}],function(r){if(r.ok){MEMO={};if(r.week)MEMO['adminWeek|'+JSON.stringify([S.kind,S.key,S.mon])]=r.week;S.msg={ok:true,text:'변동 탭에 등록했어요. 관련 선생님께 알림이 가요.'};S.src=null;S.tgt=null;S.mode='';S.act='';S.free=null;S.cover='';load();}
  else{S.msg={bad:true,text:'등록하지 않았어요.<br>'+r.problems.map(esc).join('<br>')};side();}});}
// ---------- 담아 두고 한 번에 등록 ----------
S.queue=[];
function slotKeys(ev){var k=[ev.date+'|'+ev.period+'|'+ev.cls];if(ev.type==='교체'&&ev.date2)k.push(ev.date2+'|'+ev.period2+'|'+(ev.cls2||ev.cls));return k;}
function queued(date,p,cls){for(var i=0;i<S.queue.length;i++){if(S.queue[i].keys.indexOf(date+'|'+p+'|'+cls)>=0)return S.queue[i];}return null;}
function qText(){var s=S.src;
 if(S.mode==='swap'&&S.tgt)return '교체 · '+md(s.date)+'('+s.dow+') '+s.period+'교시 '+s.cls+' '+s.name+' ↔ '+md(S.tgt.date)+'('+S.tgt.dow+') '+S.tgt.period+'교시 '+S.tgt.cls+' '+S.tgt.name;
 if(S.mode==='cover'&&S.cover)return '보강 · '+md(s.date)+'('+s.dow+') '+s.period+'교시 '+s.cls+' '+s.name+' → '+S.cover;
 if(S.mode==='merge'&&S.cover)return '합반 · '+md(s.date)+'('+s.dow+') '+s.period+'교시 '+S.coverCls+' + '+s.cls+' ('+S.cover+')';
 return '';}
function addQueue(){var rows=rowsFor();if(!rows.length)return;var ev=rows[0],ks=slotKeys(ev);
 S.queue.push({ev:ev,keys:ks,text:qText()});S.msg={ok:true,text:'담았어요. 시간표에 담은 결과가 반영돼 있어요. 이어서 옮길 수업을 고르세요. (모두 '+S.queue.length+'건)'};
 S.src=null;S.tgt=null;S.mode='';S.act='';S.free=null;S.cover='';S.okset=null;load(1);}
function delQueue(i){if(i<S.queue.length-1&&!confirm('뒤에 담은 변동은 이 변동이 끝난 상태를 기준으로 골랐어요. 이것만 빼면 결과가 달라질 수 있어요. 뺄까요?'))return;S.queue.splice(i,1);S.msg=null;reset();load(1);}
function clearQueue(){if(!confirm('담아 둔 변동을 모두 비울까요?'))return;S.queue=[];S.msg=null;reset();load(1);}
function submitQueue(){if(!S.queue.length)return;var n=S.queue.length;S.msg={text:n+'건을 등록하는 중이에요...'};side();
 run('adminRegister',[S.queue.map(function(q){return q.ev;}),{kind:S.kind,key:S.key,mon:S.mon}],function(r){
  if(r.ok){MEMO={};if(r.week)MEMO['adminWeek|'+JSON.stringify([S.kind,S.key,S.mon])]=r.week;S.queue=[];S.msg={ok:true,text:n+'건을 변동 탭에 한꺼번에 등록했어요. 관련 선생님께 알림이 가요.'};reset();load();}
  else{S.msg={bad:true,text:'하나도 등록하지 않았어요. 아래 문제를 고쳐 주세요.<br>'+r.problems.map(esc).join('<br>')};side();}});}
function queueHtml(){if(!S.queue.length)return '';var bad=0;if(S.data)S.data.days.forEach(function(x){Object.keys(x.cells).forEach(function(p){x.cells[p].forEach(function(e){if(e.conflict&&e.status!=='removed')bad++;});});});
 var h='<div class="card qbox"><b>담아 둔 변동 '+S.queue.length+'건</b> <small>(차례로 적용돼요)</small>'+(bad?'<div class="msg bad" style="margin:6px 0">이 화면에 아직 겹치는 수업(빨간 칸)이 '+bad+'개 있어요. 마저 옮기거나, 다른 반·선생님 화면도 확인해 주세요.</div>':'')+'<ol>';
 S.queue.forEach(function(q,i){h+='<li>'+esc(q.text)+(q.ev.memo?' <small>('+esc(q.ev.memo)+')</small>':'')+' <button class="x" onclick="delQueue('+i+')" title="빼기">×</button></li>';});
 return h+'</ol><div class="acts"><button class="btn primary" onclick="submitQueue()">'+S.queue.length+'건 한꺼번에 등록</button><button class="btn" onclick="clearQueue()">모두 비우기</button></div></div>';}
function side(){var h='',s=S.src;
 if(S.msg)h+='<div class="msg '+(S.msg.ok?'ok':S.msg.bad?'bad':'')+'">'+S.msg.text+'</div>';
 h+=queueHtml();
 if(!s){h+='<h3>수업을 클릭하세요</h3><p class="hint"><b>맞교환</b>: 바꿀 수업 두 개를 차례로 클릭하면 돼요. (예: 1-1 1교시 → 1-1 3교시)<br><b>보강·합반</b>: 수업 하나를 클릭한 뒤 오른쪽 버튼을 눌러요.<br><br>위에서 반이나 선생님, 주를 바꿀 수 있어요. 다른 주나 다른 반 수업과도 맞바꿀 수 있어요.</p>';document.getElementById('side').innerHTML=h;return;}
 h+='<h3>고른 수업</h3><div class="card src">'+lab(s)+'</div>';
 if(!S.mode){h+='<p class="hint"><b>맞교환</b>할 상대 수업을 시간표에서 클릭하세요.<br><span style="box-shadow:inset 0 0 0 2px #2E9E5B;border-radius:4px;padding:0 4px">초록 테두리</span> 수업은 바로 맞바꿀 수 있고, 흐린 수업은 지금 상태로는 겹쳐요. 담아 두고 겹치는 수업을 이어서 옮기면 돼요.'+(S.okset?' (이 화면에서 '+(Object.keys(S.okset).length+(S.kind==='teacher'&&S.same?Object.keys(S.same).filter(function(k){return S.same[k].ok;}).length:0))+'개 가능)':' (확인 중...)')+(S.kind==='teacher'?'<br><b>빈 칸</b>을 누르면 그 시간 '+esc(s.cls)+' 수업과 바로 맞바꿔요. (예: 7교시 수업을 고르고 1교시 빈 칸 클릭 → 1↔7 교체)':'')+'</p><div class="acts" style="grid-template-columns:1fr 1fr 1fr"><button class="btn primary" onclick="act(\'swap\')">맞교환</button><button class="btn" onclick="act(\'보강\')">보강</button><button class="btn" onclick="act(\'합반\')">합반</button></div><button class="btn" onclick="reset()">다시 고르기</button>';}
 else if(S.mode==='swap'){
  if(!S.tgt){h+='<p class="hint"><b>바꿀 상대 수업을 클릭하세요.</b><br>다른 선생님, 다른 반, 다른 주의 수업도 돼요.</p><div class="acts"><button class="btn" onclick="toClass()">이 반('+esc(s.cls)+') 시간표 보기</button><button class="btn" onclick="reset()">취소</button></div>';}
  else{var gk=S.same&&S.same[S.tgt.date+'|'+S.tgt.period];var okT=(S.okset&&S.okset[S.tgt.date+'|'+S.tgt.period+'|'+S.tgt.name+'|'+S.tgt.cls])||(gk&&gk.name===S.tgt.name&&gk.ok);h+='<div class="card tgt">'+lab(S.tgt)+'</div>'+(S.okset&&!okT?'<div class="msg bad">지금 상태로는 두 선생님 중 한 분이 상대 시간에 다른 수업과 겹쳐요.<br><b>[담아 두기]</b>로 담은 뒤, 겹치는 수업도 이어서 옮기면 한꺼번에 등록할 수 있어요.</div>':'')+'<div class="prev"><b>이렇게 바뀌어요</b><br>'+md(s.date)+' '+s.period+'교시 '+esc(s.cls)+': '+esc(s.name)+' → <b>'+esc(S.tgt.name)+'</b> ('+esc(S.tgt.subject)+')<br>'+md(S.tgt.date)+' '+S.tgt.period+'교시 '+esc(S.tgt.cls)+': '+esc(S.tgt.name)+' → <b>'+esc(s.name)+'</b> ('+esc(s.subject)+')</div>'+(S.tgt.cls!==s.cls?'<p class="hint">서로 다른 반의 수업이에요. 각 반에는 들어오는 선생님의 과목으로 표시돼요.</p>':'')+'<input class="memo" id="memo" placeholder="메모 (선택, 예: 출장)"><div class="acts"><button class="btn primary" onclick="addQueue()">담아 두기</button><button class="btn" onclick="submit()">바로 등록</button><button class="btn" onclick="S.tgt=null;grid();side()">상대 다시 고르기</button></div>';}}
 else if(S.mode==='cover'){h+='<p class="hint"><b>들어갈 선생님을 고르세요.</b> 그 시간에 비어 있는 선생님이에요. 이번 달·이번 학기 보강·합반을 적게 맡은 순서고, 위 3명이 추천이에요.</p>';
  if(!S.free)h+='<div class="loading">찾는 중이에요...</div>';
  else if(!S.free.length)h+='<p class="hint">그 시간에 비어 있는 선생님이 없어요.</p>';
  else{h+='<div class="free">';S.free.forEach(function(f){h+='<button onclick="chooseCover(\''+esc(f.name).replace(/'/g,'')+'\')"'+(S.cover===f.name?' style="border:2px solid var(--accent)"':'')+' class="cv'+(f.admin?' adm':'')+'"><span>'+(f.rec?'<i class="rec">추천</i> ':'')+'<b>'+esc(f.name)+'</b> <small>'+esc(f.subject)+'</small>'+(f.knows?' <i class="tg">이 반 수업</i>':f.same?' <i class="tg">같은 과목</i>':'')+(f.admin?' <i class="tg">관리자</i>':'')+'</span><small>이번 달 <b>'+f.month+'</b> · 학기 '+(f.term||0)+' · 그날 '+f.load+'시간</small></button>';});h+='</div>';}
  if(S.cover){h+='<div class="prev"><b>이렇게 바뀌어요</b><br>'+md(s.date)+' '+s.period+'교시 '+esc(s.cls)+': '+esc(s.name)+' → <b>'+esc(S.cover)+'</b> (보강)</div><input class="memo" id="memo" placeholder="메모 (선택, 예: 출장)"><div class="acts"><button class="btn primary" onclick="addQueue()">담아 두기</button><button class="btn" onclick="submit()">바로 등록</button></div><button class="btn" style="width:100%" onclick="reset()">취소</button>';}
  else h+='<button class="btn" onclick="reset()">취소</button>';}
 else if(S.mode==='merge'){h+='<p class="hint"><b>함께 맡을 선생님을 고르세요.</b> 그 시간에 수업 중인 선생님이에요. 같은 과목·같은 학년 수업이 위에 나와요.</p>';
  if(!S.free)h+='<div class="loading">찾는 중이에요...</div>';
  else if(!S.free.length)h+='<p class="hint">그 시간에 수업 중인 선생님이 없어요. 보강으로 처리해 주세요.</p>';
  else{h+='<div class="free">';S.free.forEach(function(f){var on=S.cover===f.name&&S.coverCls===f.cls;h+='<button onclick="chooseCover(\''+esc(f.name).replace(/'/g,'')+'\',\''+esc(f.cls).replace(/'/g,'')+'\')"'+(on?' style="border:2px solid var(--accent)"':'')+'><span><b>'+esc(f.name)+'</b> <small>'+esc(f.cls)+' '+esc(f.subject)+'</small></span>'+(f.subject===s.subject?'<small>같은 과목</small>':'')+'</button>';});h+='</div>';}
  if(S.cover){h+='<div class="prev"><b>이렇게 바뀌어요</b><br>'+md(s.date)+' '+s.period+'교시: '+esc(S.cover)+' 선생님이 <b>'+esc(S.coverCls)+' + '+esc(s.cls)+'</b> 합반 수업<br><small>'+esc(s.name)+' 선생님의 '+esc(s.cls)+' 수업은 빠져요.</small></div><input class="memo" id="memo" placeholder="메모 (선택, 예: 출장)"><div class="acts"><button class="btn primary" onclick="addQueue()">담아 두기</button><button class="btn" onclick="submit()">바로 등록</button></div><button class="btn" style="width:100%" onclick="reset()">취소</button>';}
  else h+='<button class="btn" onclick="reset()">취소</button>';}
 else if(S.mode==='cancel'){h+='<div class="prev"><b>이렇게 바뀌어요</b><br>'+md(s.date)+' '+s.period+'교시 '+esc(s.cls)+': 수업 없음</div><input class="memo" id="memo" placeholder="메모 (선택)"><div class="acts"><button class="btn warn" onclick="submit()">수업 취소 등록</button><button class="btn" onclick="reset()">취소</button></div>';}
 document.getElementById('side').innerHTML=h;}
function toClass(){S.keys.teacher=S.key;S.kind='class';S.key=S.src.cls;S.keys['class']=S.key;fillSel();load();}
start();
</script></body></html>`;
}
