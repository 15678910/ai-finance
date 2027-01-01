# ai-finance — 프로젝트 규칙

GitHub Pages 정적 대시보드(`docs/`). 수집기(`*.py`)가 `docs/*.json`을 쓰고, `docs/index.html`이 클라이언트에서 불러온다.

## 수정 금지 영역

- `docs/*_state.json` — 수집기 중복 알림 방지 상태(`core/state_store.py`). 손으로 고치지 않는다.
- 포트폴리오 원금·보유종목·매수가 — 브라우저 localStorage에만 둔다. 공개 레포에 커밋 금지.

## 자주 발생하는 실수

| 날짜 | 실수 | 대처 |
|---|---|---|
| 2027-01-01 | 과거 5년 시세를 pykrx로 한꺼번에 받다가(약 5분에 300건, 두 프로세스 동시) KRX가 대량 자동 조회로 보고 이 PC의 접속을 1일간 제한함. 매일 18:30 수집도 같은 IP를 쓴다 | KRX에서 과거 자료를 대량으로 받지 않는다(재탐지되면 다시 제한됨). 과거 검증은 다른 자료로 천천히(초당 1건, 오류가 나면 중단) 받는다. pykrx의 `Expecting value: line 13`은 제한 안내 화면이 온 것이니 재시도하지 말고 멈춘다 |
| 2027-01-01 | 18:30 로컬 게시가 한 번에 포기함 — 배경 `git fetch`(다른 프로그램)가 같은 순간 `origin/master`를 갱신해 `pull`이 `cannot lock ref`로 실패, 데이터가 28분 늦게 게시됨. 발언 수집기에도 같은 실패가 6번 있었음 | 두 `.bat`의 fetch·rebase·push는 10초 간격으로 4번까지 시도한다. 기다리는 동안에는 stash를 쥐지 않는다(그 사이 다른 수집기가 쓴 파일이 사라질 수 있음 — 독립 검토에서 발견). 두 파일의 게시 구간은 같이 고치고 실제 cmd.exe로 시험한다 (`tests/test_publish_retry.py`) |
| 2027-01-01 | pykrx는 응답 오류도 예외 없이 빈 표로 돌려준다. `volume_picks.py` 초안이 이를 휴장일로 넘겨 거래일 하루가 오류 없이 사라질 수 있었음(독립 검토에서 발견, 배포 전 수정) | 빈 표는 `is_closed(d, "KR")`인 날에만 휴장일로 본다. 여러 시장을 합쳐 세지 말고 시장마다 행 수를 확인한다 (`tests/test_volume_picks.py`) |
| 2027-01-01 | `is_closed(d, "KRX")`로 불러 한국이 아닌 미국 휴장일로 판단 → 12-31 폐장일 뒤 최신 밸류에이션이 "1일 지연"으로 찍힘. 모르는 시장 이름도 오류 없이 미국으로 처리됨 | `core/expiry.py`의 시장 이름은 `"KR"`·`"US"`뿐이다 (`tests/test_valuation_lag.py`) |
| 2027-01-01 | 대차잔고 수집기가 추측한 KOFIA 메뉴 ID 4개로 배포돼 한 번도 수집하지 못함(시장 합계 표만 응답). 매일 실패하는데 알림 목록에서도 빠져 있었음 | 외부 통계의 메뉴 ID·요청 값은 추측하지 않는다. 이 PC에서 실제 화면을 열어 브라우저가 보내는 요청을 그대로 옮긴다. 종목코드는 숫자 6자리만이 아니다(`0030R0`) (`tests/test_loan_balance.py`) |
| 2027-01-01 | KRX가 휴장일에도 전 종목을 거래량 0으로 채운 표를 돌려줘 공매도 스크리너가 휴장일을 거래일로 저장 → 기준일이 `2027-01-01`로 찍히고 평균 비중이 낮아짐 | 행 수만 보고 거래일로 판단하지 않는다. 거래량 합이 0이면 휴장일이다 (`tests/test_short_pressure.py`) |
| 2027-01-01 | KRX가 2026-12-25에 구매 이력 없는 회원 정보를 파기하고 통계를 로그인 없이 열었는데, 수집기는 로그인 거부(CD005 아이디 미존재)면 스스로 멈춰 로컬 데이터가 12-24에서 멈춤. 처음에는 계정 문제로 보고 재가입을 안내함 | pykrx는 `core/krx.py`의 `load_stock()`으로만 불러온다(로그인 안 함). 로그인 거부가 나오면 자격증명을 의심하기 전에 사이트 로그인 화면의 공지를 먼저 읽는다 (`tests/test_krx_no_login.py`) |
| 2027-01-01 | 시세만 갱신하는 워크플로(`sao-aggregator`·`overseas-market` 등)가 `generate_dashboard_data.py`를 돌릴 때 러너에 `output/daily/`(gitignore)가 없어 포트폴리오·지정학 세부를 빈 값으로, 레짐·심리를 기술적 대체값으로 덮어씀 → 분석 직후 20분 만에 대시보드에서 사라짐 | 새 분석이 없으면 기존 `data.json`의 분석 값과 `generated_at`을 이어받는다 (`tests/test_dashboard_carry_over.py`). `data.json`에 분석 전용 값을 추가할 때는 분석 폴더 없이 재생성해도 남는지 확인한다 |
| 2026-12-25 | 급락 알림(`_check_circuit_breakers`)이 국내 종목을 접미사 없이(`005930`) yfinance로 조회하고 실패를 `continue`로 삼킴 → 국내 16종목이 알림에서 계속 빠짐 | 6자리 코드는 `.KS` → `.KQ` 순으로 조회하고, 시세를 못 받은 종목은 로그에 남긴다 (`tests/test_circuit_breakers.py`) |
| 2026-12-18 | `.bat`의 `for /f ('"%GIT%" ... --grep="..."')`처럼 따옴표 쌍이 둘 이상이면 `cmd /c`가 바깥 따옴표를 벗겨 명령이 조용히 실패(변수가 빈 값) → 가드가 엉뚱하게 동작 | `for /f` 명령 안에는 따옴표 쌍을 하나만 둔다(필요하면 `--fixed-strings` 등 따옴표 없는 형태). 새 `for /f` 줄은 실제 cmd.exe로 한 번 돌려 값을 확인한다 |
| 2026-12-10 | `test_short_pressure.py`가 수집기 `run()`을 전송을 막지 않고 실행 → `config/.env`의 진짜 토큰으로 가짜 공매도 데이터가 시험할 때마다 텔레그램에 전송됨 | `tests/conftest.py`가 시험 중 텔레그램 주소 조회를 막는다. 지우지 않는다. 하위 프로세스로 스크립트를 돌리는 시험에는 적용되지 않는다 |
| 2026-12-10 | `.bat`의 `PATHS`에 아직 생성되지 않은 `loan_balance.json`이 있어 `git add`·`git commit`이 통째로 실패 → 로컬 KRX 데이터가 게시되지 않고 master가 origin과 갈라짐 | `.bat`이 실제로 있는 파일만 골라 커밋한다. `PATHS`에 새 파일을 넣을 때 첫 실행에 파일이 없는 경우를 확인한다 |
| 2026-11-16 | 10-08 18:30 로컬 실행의 `pull --rebase`가 중단돼 `.git/rebase-merge`가 남고 HEAD가 떨어짐. 이후 5.5주 동안 detached HEAD에 커밋되어 push가 매번 실패했는데 `.bat`은 무조건 `PUSHED`를 기록함 → 공개 대시보드의 KRX 데이터 5종이 10-07에 멈춤 | `update_kospi_valuation.bat`에 중단 rebase 정리·브랜치 가드·push 결과 검사 추가. 확인: `git status -sb`가 `## master...origin/master`인지 |
| 2026-11-16 | 오래된 rebase 상태를 `git rebase --abort`로 치우면 브랜치가 rebase 이전 시점으로 돌아간다 | 이미 브랜치를 따로 맞췄다면 HEAD를 건드리지 않는 `git rebase --quit`을 쓴다 |
| 2026-11-16 | KRX 비밀번호 만료("패스워드 변경 필요") → 로컬 수집기 4개가 `KRX 로그인 거부`로 매일 중단 | 사용자가 krx.co.kr에서 변경 후 `KRX_PW` 재설정. Claude는 자격증명을 입력하지 않는다 — **2027-01-01 이후 해당 없음(로그인 폐지, `krx_login_check.py` 삭제)** |
| 2026-11-16 | 비밀번호를 바꾼 뒤 확인 없이 전체 실행 + 단일 수집기 시험을 돌려 실패가 약 7번 쌓임 → KRX가 아이디/비밀번호 로그인을 잠금(카카오 로그인은 정상) | 자격증명을 바꾼 뒤에는 `python krx_login_check.py --registry`로 **한 번만** 확인하고 CD001일 때만 수집기를 돌린다. `.bat`은 이제 사전 점검 1회 후 실패하면 KRX 로그인 없이 진행하고 알린다 — **2027-01-01 이후 해당 없음(로그인 폐지, `krx_login_check.py` 삭제)** |
| 2026-11-17 | 이전 세션이 "한국 시장 폭 지표가 없다"며 새 KRX 수집기를 제안했지만 `market_breadth.py`(시총 상위 800, GitHub Actions)가 이미 있었다 | 새 지표를 계획하기 전에 `grep -rli <주제> --include=*.py .`와 `docs/*.json`부터 확인한다 |
| 2026-12-06 | 네이버 링크를 공용 함수 `extLink()`로 바꾸며 문자열을 전역 치환했더니 함수 자신의 본문까지 치환돼 무한 재귀 → 국내 종목 클릭이 전부 무반응(렌더 try/catch가 예외를 삼킴). 미국 종목만 확인하고 국내 클릭은 재확인하지 않음 | `docs/index.html` 전역 치환 뒤에는 헤드리스 브라우저로 **기존 경로(국내 종목 클릭)**까지 다시 확인한다. 렌더 함수의 `catch (e) {}`는 조용히 삼키므로 디버그 때는 `window.__dbgErr`에 담아 본다 |
| 2026-12-06 | `python3 -m pytest … \| tail -1 && git commit …` 은 tail의 종료 코드(0)만 보므로 테스트가 실패해도 커밋·병합이 진행됨 (PR #50) | 병합 전 검사는 `set -o pipefail` 또는 파이프 없이 실행해 pytest 종료 코드를 그대로 본다 |
| 2026-12-06 | 첫 실행이 긴 수집기(DART 900회·CoinGecko 100회)가 상태를 끝에서만 저장 → 작업 제한(25분)에 걸리면 받은 것 전부 유실 | 수집기는 시간 예산(`BUDGET_S`)·N건마다 `save_state`·`deferred` 카운트를 기본으로 둔다 (`minervini_fundamentals.py`·`crypto_breadth.py` 참고) |
| 2026-11-16 | pykrx는 사용자 site-packages에 있어 `python -I`로는 안 보이고, import 시점에 이모지를 출력해 cp949 콘솔에서 죽는다 | `C:\Python313\python.exe` + `PYTHONIOENCODING=utf-8 PYTHONUTF8=1` |

## 로컬 전용 수집기

KRX·INDEXerGO는 GitHub 데이터센터 IP를 막는다. 아래는 작업 스케줄러 "KOSPI Valuation Update"(매일 18:30)가 `update_kospi_valuation.bat`으로 실행한다:
`kospi_valuation_monitor.py`, `short_interest_monitor.py`(끝에서 `short_pressure_screener.run()`을 이어서 호출 → `docs/short_pressure.json`), `loan_balance_monitor.py`(KOFIA 대차잔고 `docs/loan_balance.json`, 로그인 불필요), `personal_buy_dist.py`, `volume_picks.py`(거래량 돌파 후보 `docs/volume_picks.json`, 업종표 `docs/sector_map.json`은 7일마다. 규칙은 `core/volume_rules.py`와 `docs/volume_picks_view.js` 두 곳에 있으니 함께 고친다), `stock_financials.py`, `stock_screener.py`.
KOFIA(freesis.kofia.or.kr)·세이브로도 GitHub IP를 막는다(2026-12-06 `probe-kofia.yml` 점검).
주요 인사 발언 요약 `speech_monitor.py`는 작업 스케줄러 "Speech Monitor"(15분)가 `speech_monitor.bat`으로 실행한다. 요약은 구독 `claude -p`(`core/claude_cli.py`, `--safe-mode`·도구 끔·ANTHROPIC env 제거)라 Actions로 옮기지 않는다(비용금지).
`.bat`은 수집 뒤에 pull하므로 새 수집기 코드는 **다음다음 실행**부터 돈다 (첫 실행이 pull, 그다음 실행이 새 코드).

## 모의 기록 (earnings_paper.py)

실적 급증 규칙을 돈 없이 기록한다(GitHub Actions 평일 19:37·06:17 KST). `core/earnings_rules.py`의 숫자와 규칙은 기록이 끝날 때까지 **바꾸지 않는다** — 중간에 바꾸면 그때까지의 기록이 무의미해진다. 다른 규칙을 시험하려면 새 파일로 따로 기록한다. 매수일 09:00 뒤에 기록된 신호는 성적에서 빠지며, 상태 파일을 고쳐 되살리지 않는다. 검증과 다른 점: 월별 실적도 내는 회사는 검증에서 정기보고서 날짜를 썼지만 실제 기록은 분기 잠정 공시가 나오면 그 날짜를 쓴다. 시총 목록은 두 시장 전 종목을 받아야 한다 — 상위 400개만 받으면 소형주 발표가 빠져 상위 20% 기준이 낮아진다(독립 검토에서 발견).

## 배포 전 체크리스트

- [ ] `git status -sb`가 브랜치 위인가 (detached HEAD 아님)
- [ ] `git rev-list --left-right --count origin/master...HEAD`가 `0 0`인가 (push 후)
- [ ] 수정한 수집기를 실제로 실행해 JSON이 생성됐는가
- [ ] 외부 API 비밀값: `TELEGRAM_FINANCE_*`, `DART_API_KEY`, `SEC_CONTACT_EMAIL`(SEC는 연락처 없는 User-Agent를 403으로 막음) — 저장소 Settings › Secrets, 코드에 적지 않는다
