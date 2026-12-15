# who-moved-my-banner  
<sub>2026-12-15  Jonghyun Park w/ Claude</sub>  
Checks campaign landing pages twice a day and tells you when a component quietly disappears.
Products rotating is fine. Sections vanishing is not.

캠페인 기간에는 랜딩 페이지 제품이 수시로 바뀐다. 그건 정상 운영이다. 문제는 **제품군 컴포넌트가 통째로 빠지거나,
틀만 남고 비어 버린 채로 며칠 지나가는 것**이다. 이 도구는 페이지를 하루 두 번 열어 컴포넌트 목록을 기준과 비교하고,
사라지거나 비어 버린 것만 Outlook 메일로 알린다.

- 단일 파일 `who_moved_my_banner.py`. 설정은 전부 상단 `사용자가 바꿔야 하는 부분` 블록.

---

## 1. 준비

- Windows / Python 3.10+ / Chrome 설치
- `pip install -r requirements.txt` (`playwright`, `openpyxl`, `pywin32`)
- `python -m playwright install chromium` (최초 1회. `BROWSER_CHANNEL = "chrome"` 이면 설치된 Chrome 을 쓴다)
- 메일: 클래식 Outlook 데스크톱 앱 설치 (화면에서는 새 Outlook 을 써도 된다. 아래 "Outlook 연결" 참조)

## 2. 설정 (파일 상단)

| 상수 | 의미 |
|---|---|
| `CAMPAIGN_TAG` | 메일 제목, 캡처 파일명, 메일 폴더에 붙는 꼬리표 |
| `URL_XLSX`, `URL_SHEET`, `URL_COL_*` | 대상 URL 을 읽을 워크북 · 시트 · 열 (site, url, 올해/작년 구분). `None` 이면 워크북을 안 읽는다 |
| `URL_YEAR_SKIP` | 이 값인 행(작년 URL 등)은 뺀다 |
| `TARGET_SITES` | 볼 site 코드. 빈 리스트면 시트의 전부 |
| `EXTRA_URLS` / `EXCLUDE_URLS` | 워크북 밖에서 더 볼 `(site, url)` (`TARGET_SITES` 밖 site 도 본다) / 뺄 URL (부분일치) |
| `IGNORE_TYPES` | 컴포넌트로 치지 않을 종류 (여백 컴포넌트 등) |
| `EMPTY_HEIGHT_RATIO`, `EMPTY_MIN_BASE_HEIGHT` | '비어 있음' 높이 기준 |
| `MOSTLY_GONE_RATIO` | 기준의 이 비율 미만만 잡히면 '대부분 사라짐' |
| `MAIL_TO` | 받는 사람. 비우면 Outlook 기본 계정 = 나에게만 |
| `MAIL_MOVE_TO_FOLDER` | 받은 알림을 옮길 받은편지함 하위 폴더 (`/` 구분, 없으면 만든다, 비우면 안 옮김) |
| `COMP_SHOTS`, `COMP_SHOT_MAX_HEIGHT`, `COMPARE_IMAGE_WIDTH` | 컴포넌트 캡처 (기준 / 지금 비교 이미지) 사용 여부, 캡처 최대 높이, 메일 이미지 폭 |
| `MAX_WORKERS`, `BROWSER_*`, `SCROLL_*` | 브라우저 병렬 수, 스크롤(레이지 로딩) 설정 |
| `COOKIE_CONSENT_SELECTORS`, `COOKIE_WAIT_MS`, `COOKIE_HIDE_CSS` | 쿠키 동의 버튼, 버튼이 뜰 때까지 기다리는 시간, 닫기에 실패해도 캡처 전에 숨길 요소 |

## 3. 실행

```bash
python who_moved_my_banner.py                 # 전체 확인 + 메일
python who_moved_my_banner.py --no-mail       # 메일 없이 결과만
python who_moved_my_banner.py --sites uk,au   # 일부 site 만
python who_moved_my_banner.py --rebaseline uk # 이 site(또는 URL 일부)의 기준을 지금 상태로 다시 잡기
python who_moved_my_banner.py --resend uk     # 이미 알린, 아직 남아 있는 문제를 다시 메일로 (제목에 [재발송])
python who_moved_my_banner.py --list          # 대상 URL 만 출력
```

## 4. 판정

1. 페이지를 열고 끝까지 스크롤해 레이지 로딩 영역을 띄운다.
2. 본문 루트(`#content`, `#container`, `main`)에서 보이는 자식이 3개 이상인 층까지 내려가, 그 자식들을 **컴포넌트**로 본다.
   감싸기만 하는 래퍼(class 에 `wrap`, `responsivegrid`, `aem-Grid`)는 한 층 더 풀어 본다.
   컴포넌트 **종류** = 첫 class 토큰 (예: AEM 의 `pd-g-offer-product-card-list`).
3. 처음 보는 URL 은 지금 상태를 **기준**으로 저장만 한다.
4. 이후 실행은 기준과 비교한다.

| 상태 | 조건 |
|---|---|
| 사라짐 | 종류별 개수가 기준보다 줄었다. 빠진 것은 기준과 지금의 문구(문구가 없으면 이미지 파일명)를 맞춰 보고 짝이 없는 기준 컴포넌트로 짚는다 |
| 비어 있음 | 위처럼 짝지은 같은 종류인데 이미지와 링크가 0개가 됐거나, 높이가 `EMPTY_HEIGHT_RATIO` 미만으로 줄었다 |
| 대부분 사라짐 | 잡힌 컴포넌트가 기준의 `MOSTLY_GONE_RATIO` 미만 (로드 실패일 수도 있음) |
| 열기 실패 | HTTP 400 이상이거나 컴포넌트를 하나도 못 찾았다 |

- **제품, 문구, 이미지가 바뀌는 건 비교하지 않는다.** 개수와 '비었는지' 만 본다.
- 문제가 보이면 페이지를 **한 번 더 열어** 두 번 다 보일 때만 문제로 친다 (레이지 로딩 오탐 방지). 두 번째에 전체 캡처를 남겨 메일에 첨부한다.
- 기준 갱신: 개수가 같거나 늘어난 종류는 지금 상태로 바꾸고, 줄어든 종류는 기준을 그대로 둔다. 의도된 개편이면 `--rebaseline` (그 페이지의 열린 알림은 '복구됨' 없이 지운다).
- 쿠키 동의 창은 늦게 뜨는 사이트가 있어 `COOKIE_WAIT_MS` 까지 기다려 닫고, 그래도 남으면 캡처 전에 `COOKIE_HIDE_CSS` 로 숨긴다. 창이 안 뜨는 사이트는 페이지마다 그만큼 더 걸린다.

## 5. 메일

- 새 문제가 있거나 지난번 문제가 복구되면 메일 1통. 같은 문제는 다시 보내지 않는다.
- 메일이 실패하면 '알림 완료' 로 기록하지 않아 다음 실행 때 다시 보낸다.
- 같은 site 의 여러 페이지에서 같은 컴포넌트(같은 문구)가 같은 상태면 **한 건으로 묶고** 페이지 목록을 붙인다. 공통 띠배너 하나가 빠졌을 때 페이지 수만큼 알림이 오지 않게 한다. 전체 캡처도 첫 페이지 1장만 첨부한다.
- 본문 표 아래에 **기준 / 지금 비교**: 새 문제마다 기준 때 그 컴포넌트 캡처와 지금 캡처를 나란히 넣는다 (사라짐은 기준 캡처만). 페이지 전체 캡처는 계속 첨부한다.
  - 기준 캡처는 기준을 잡을 때 컴포넌트마다 한 번 찍는다 (위에서 `COMP_SHOT_MAX_HEIGHT` 까지). v1.0 으로 잡은 기준은 다음 실행 때 그 시점 모습으로 채워진다.
- 보낸 직후 받은편지함에 도착하면 `MAIL_MOVE_TO_FOLDER` 로 옮긴다 (제목이 `MAIL_SUBJECT_PREFIX` 로 시작하는 것만).

### Outlook 연결 - 클래식, 새 Outlook 공통

- 새 Outlook 은 COM 을 지원하지 않는다. 스크립트는 **창 없는 클래식 `OUTLOOK.EXE`(-Embedding)** 를 띄워 메일을 보낸다.
- 연결 전에 별도 프로세스로 받은편지함 이름을 읽어 응답을 확인하고(`OUTLOOK_PROBE_TIMEOUT_SEC`), 답이 없으면 창 없는 `OUTLOOK.EXE` 만 종료하고 다시 시도한다. 화면의 Outlook 창은 건드리지 않는다.

## 6. 출력 (`output/`)

| 파일 | 내용 |
|---|---|
| `_baseline.json` | URL 별 기준 컴포넌트 목록 (종류, 높이, 이미지 수, 링크 수, 앞부분 글자) |
| `_alert_state.json` | 알림 보낸 열린 문제 |
| `_history.csv` | 실행마다 URL 별 결과 누적 |
| `_run_latest.log` | 마지막 실행 로그 (pythonw 예약 실행은 이것만 남는다) |
| `shots/` | 문제 페이지 전체 캡처 + 지금 컴포넌트 캡처 |
| `baseline_shots/` | 기준 컴포넌트 캡처 (URL 별 폴더). 기준에서 빠진 캡처는 실행 끝에 지운다 |

## 7. 매일 자동 실행 (작업 스케줄러)

```powershell
$dir = "<운영 폴더>"
$act = New-ScheduledTaskAction -Execute "C:\Python314\pythonw.exe" -Argument "`"$dir\who_moved_my_banner.py`"" -WorkingDirectory $dir
$t1  = New-ScheduledTaskTrigger -Daily -At 09:05
$t2  = New-ScheduledTaskTrigger -Daily -At 14:05
$set = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Minutes 40) -StartWhenAvailable -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName "who_moved_my_banner" -Action $act -Trigger $t1,$t2 -Settings $set
```

- 같은 PC 에서 headless Chrome 을 쓰는 다른 예약 작업과 시간이 겹치지 않게 잡는다.

## 8. 알려진 제약

- **한국 IP 기준** 결과다. 국가별 IP 리다이렉션이 걸리는 사이트는 다르게 보일 수 있다.
- 탭 · 캐러셀 안 숨은 슬라이드는 DOM 에 있으면 개수에 잡히지만, 클릭해야 불러오는 콘텐츠는 못 본다.
- 컴포넌트 종류는 class 이름으로 구분하므로, 사이트가 같은 컴포넌트의 class 이름을 바꾸면 '사라짐' 으로 보일 수 있다. 그때는 `--rebaseline`.

## 버전 이력

- v1.3 (2026-12-15): 쿠키 창이 늦게 떠도 기다려 닫고 남으면 숨긴 뒤 찍는다, 사라진 컴포넌트를 순번 대신 문구로 짚는다 (기준 캡처 승계도 같은 방식), 같은 site 여러 페이지의 같은 문제는 메일에 한 건으로 묶는다, `--rebaseline` 한 페이지는 복구 알림을 보내지 않는다
- v1.2 (2026-12-10): `EXTRA_URLS` 는 `TARGET_SITES` 밖 site 라도 본다 (전에는 걸러져 빠졌다)
- v1.1 (2026-12-10): 기준 때 컴포넌트 캡처를 남겨 메일 본문에 기준 / 지금 이미지를 나란히 넣는다, `--resend` 로 남아 있는 문제 다시 보내기
- v1.0 (2026-12-09): 첫 공개. 사라짐 · 비어 있음 · 대부분 사라짐 · 열기 실패 감지, 두 번 확인, 중복 방지 · 복구 알림, 메일 폴더 이동, Outlook 멈춤 감지
