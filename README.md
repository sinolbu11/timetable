<p align="center">
  <img src="docs/assets/banner.svg" alt="심인고 내 시간표" width="100%">
</p>

<p align="center">
  <a href="https://sinolbu11.github.io/timetable/intro/"><img src="https://img.shields.io/badge/🏠_소개_페이지-보기-0D9488?style=for-the-badge" alt="소개 페이지"></a>
  <a href="https://sinolbu11.github.io/timetable/"><img src="https://img.shields.io/badge/📱_모바일_앱-열기-E8590C?style=for-the-badge" alt="모바일 앱 열기"></a>
  <a href="docs/배포파일/업데이트.zip"><img src="https://img.shields.io/badge/💻_PC_프로그램-설치·업데이트-1A1C1E?style=for-the-badge" alt="PC 프로그램"></a>
  <a href="docs/README.md"><img src="https://img.shields.io/badge/📘_설명서-보기-2563EB?style=for-the-badge" alt="설명서"></a>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/비용-0원-15803D?style=flat-square" alt="비용 0원">
  <img src="https://img.shields.io/badge/모바일_앱-tt--v13-E8590C?style=flat-square" alt="모바일 앱 버전">
  <img src="https://img.shields.io/badge/PC_프로그램-v1.7.2-1A1C1E?style=flat-square" alt="PC 프로그램 버전">
  <img src="https://img.shields.io/badge/업데이트-2026.12-7C3AED?style=flat-square" alt="업데이트">
</p>

<br>

## ✨ 무엇을 하나요

<table>
<tr>
<td width="33%" valign="top">

### 🗂️ 수업계
구글 시트에서 **교체 · 보강 · 합반**을 클릭으로 등록해요.

- 여러 번 옮기는 교체
- 보강 추천 · 횟수 집계
- 나이스 입력 도우미
- 주간 내역 엑셀 · PDF

</td>
<td width="33%" valign="top">

### 👩‍🏫 선생님
**개인 코드** 하나로 내 시간표와 변동을 봐요.

- 💻 PC: 사라지지 않는 알림 창
- 📱 앱: 오늘 수업 · 급식 · 일정
- 📦 "내 수업이 옮겨져요"
- 확인 안 하면 다시 알림

</td>
<td width="33%" valign="top">

### 🎒 학생 · 관리자
학생은 **반 시간표**, 관리자는 **학교 전체**를 봐요.

- 학생 화면엔 선생님 이름 없음
- 오늘 바뀐 수업 NEW 표시
- 학년별 전체 시간표
- 특별실까지 한눈에

</td>
</tr>
</table>

## 🔄 이렇게 흘러가요

```mermaid
flowchart LR
  A["🗂️ 수업계<br/>구글 시트에 변동 등록"] --> B["⚙️ Apps Script<br/>겹침 검사 · 최종 시간표 계산"]
  B --> C["💻 PC 프로그램<br/>알림 창"]
  B --> D["📱 모바일 앱<br/>선생님 · 관리자"]
  B --> E["🎒 학생 반 시간표<br/>이름 없음"]
```

## 🚀 바로 가기

| | 무엇 | 어디서 |
|:-:|:--|:--|
| 🏠 | **소개 페이지** | https://sinolbu11.github.io/timetable/intro/ |
| 📱 | **모바일 앱** (선생님·학생) | https://sinolbu11.github.io/timetable/ |
| 💻 | **PC 프로그램 설치·업데이트** | [업데이트.zip](docs/배포파일/업데이트.zip) 받기 → 압축 풀고 `업데이트.bat` 더블클릭 |
| 🖨️ | **반별 QR 안내문** | [배포파일 폴더](docs/배포파일) |
| 🔢 | 버전 확인 | 앱 [sw.js](https://sinolbu11.github.io/timetable/sw.js) · PC [version.txt](https://sinolbu11.github.io/timetable/pc/version.txt) |

## 📘 설명서

| 문서 | 누가 보나요 |
|:--|:--|
| 🤝 [새 대화 인수인계](docs/00_새_대화_인수인계.md) | 새 계정에서 Claude에게 처음 보여 줄 요약 |
| 🗂️ [수업계 사용법](docs/01_수업계_사용법.md) | 시트 메뉴 기능 전부 |
| 🚚 [배포와 업데이트](docs/02_배포와_업데이트.md) | 코드 붙여 넣기 · 배포 · 깃허브 올리기 |
| 👩‍🏫 [선생님 안내](docs/03_선생님_안내.md) | 설치 · 알림 · 모바일 앱 |
| 🧭 [구조와 데이터](docs/04_구조와_데이터.md) | 시트 탭 · 계산 방식 · 개인정보 |
| 🛠️ [문제 해결](docs/05_문제_해결.md) | 자주 생긴 오류와 해결 |
| 📝 [변경 기록](docs/06_변경_기록.md) | 날짜별로 바뀐 기능 |
| ✅ [학기 운영 점검표](docs/07_학기_운영_점검표.md) | 학기 초 · 학기 말에 할 일 |

## 📁 폴더 안내

| 폴더 | 내용 | 알아 둘 점 |
|:--|:--|:--|
| `index.html` `sw.js` `icons/` … | 📱 모바일 앱 | `sw.js` 버전을 올려야 폰이 새 화면을 받아요 |
| `pc/` | 💻 PC 프로그램 | `version.txt`가 오르면 선생님 PC가 **자동 업데이트** |
| `intro/` | 🏠 소개 페이지 | 앱과 따로예요. 고쳐도 앱에 영향 없어요 |
| `docs/` | 📘 설명서 · 코드 백업 · 배포 파일 | 화면에는 영향 없어요 |

> [!TIP]
> **파일 올리기:** [Add file → Upload files](https://github.com/sinolbu11/timetable/upload/main)
> 폴더 안 파일을 바꿀 때는 **폴더째로** 끌어다 놓아요. 같은 이름 파일은 자동으로 바뀌어요.

> [!WARNING]
> **이 저장소는 공개예요.** 교사 명단, 개인 코드, 시간표 엑셀, 시트 주소, 화면 캡처처럼 개인정보가 담긴 파일은 올리지 마세요.

<br>
<p align="center"><sub>🏫 심인고등학교 수업계 · 2026</sub></p>
