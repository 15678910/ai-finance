# Market Top Monitor Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 지수 대 AI 주도주 낙폭 괴리와 S&P 500 월간 연속 하락을 매일 계산해 대시보드에 보여 주고, 상태가 바뀔 때만 텔레그램으로 알린다.

**Architecture:** 순수 계산 함수(`market_top_calc.py`)와 수집·알림 실행부(`market_top_monitor.py`)를 나눈다. 실행부는 yfinance로 받아 `docs/market_top.json`을 쓰고, `docs/market_top_state.json`과 비교해 알림을 보낸다. `docs/index.html`의 AI 패러다임 카드 아래에 카드 2개를 렌더한다.

**Tech Stack:** Python 3.11, pandas, yfinance(`core.fetch_history`), `core.send_message`, `core.load_state/save_state`, pytest, 바닐라 JS.

**Spec:** `docs/superpowers/specs/2026-12-17-market-top-monitor-design.md`

## Global Constraints

- 바스켓: `["NVDA","MSFT","GOOGL","AMZN","META","AVGO","TSM"]`, 동일가중(종목별 낙폭 단순 평균). 지수 `^GSPC`.
- 낙폭 = 마지막 종가 / 최근 252거래일 최고 종가 − 1.
- `divergence_on` = 괴리 ≤ −15%p **그리고** 지수 낙폭 > −10%. 상수 `DIV_GAP_PP = -15.0`, `IDX_DD_MAX_PCT = -10.0`.
- 월봉은 1950-01부터, 마감된 달만 streak에 센다. streak=0이면 사례 통계의 기준 길이는 3.
- 상태 파일 이름 `market_top_state`(→ `docs/market_top_state.json`). 손으로 고치지 않는다.
- 첫 실행은 상태만 저장하고 보내지 않는다. 같은 상태는 다시 보내지 않는다. 문구에 "참고 지표" 포함.
- 대시보드 데이터 문자열은 `h()`로 이스케이프. 3일 넘은 데이터는 "오래됨" 표시.
- 비밀값은 env(`TELEGRAM_FINANCE_BOT_TOKEN`, `TELEGRAM_FINANCE_CHAT_ID`)로만. 코드에 적지 않는다.
- pytest 결과는 파이프 없이(또는 `set -o pipefail`) 종료 코드를 본다.

## Review Focus

1. 일부 종목 다운로드 실패 → 남은 종목으로 바스켓 계산, `basket_n`에 개수 기록, 4종 미만이면 `divergence_on=None`(판정 보류, 알림 없음). (Task 1 시험)
2. 월초(이번 달 거래일 1~2일)에 이번 달 미완성 봉이 streak에 섞임 → 이번 달은 항상 제외. (Task 1 시험)
3. 수집 실패(`^GSPC` 없음) 시 이전 JSON을 덮어쓰지 않고 상태도 바꾸지 않음 → 알림 없음. (Task 2 시험)
4. 상태 파일 손상/없음 → 첫 실행처럼 처리(발송 없음). (Task 2 시험)
5. 과거 사례의 12개월 뒤가 아직 오지 않음 → 해당 값 `null`, 요약 통계에서 제외. (Task 1 시험)

---

### Task 1: 순수 계산 함수

**Files:**
- Create: `market_top_calc.py`
- Test: `tests/test_market_top.py`

**Interfaces:**
- Produces:
  - `drawdown_pct(closes: pd.Series, window: int = 252) -> float | None` — %, 음수. 데이터 < 2개면 None.
  - `divergence(index_dd: float, member_dds: dict[str, float]) -> dict` → `{"basket_dd": float|None, "basket_n": int, "gap_pp": float|None, "divergence_on": bool|None}` (basket_n < 4이면 basket_dd·gap·on 모두 None).
  - `monthly_returns(daily_closes: pd.Series, today: date) -> pd.Series` — 월말 종가 기준 월 수익률(%), 인덱스 = 월(Period 'M'), **today가 속한 달 제외**.
  - `losing_streak(monthly: pd.Series) -> int` — 끝에서 거꾸로 센 연속 음수 개수.
  - `streak_episodes(monthly: pd.Series, min_len: int, month_close: pd.Series) -> dict` → `{"min_len": int, "cases": [{"start": "YYYY-MM", "end": "YYYY-MM", "length": int, "fwd_3m": float|None, "fwd_6m": float|None, "fwd_12m": float|None}], "summary": {"n": int, "fwd_3m": {"median": float|None, "pos_ratio": float|None}, "fwd_6m": {...}, "fwd_12m": {...}}}`. 사례 = 연속 음수 구간 길이 ≥ min_len. 기준 시점 = 구간의 min_len번째 달 말. 미래 데이터가 없으면 None, 요약은 None 제외. 현재 진행 중인 구간도 포함(미래값 None).

- [ ] **Step 1: 실패하는 시험 작성** (`tests/test_market_top.py`)

```python
def test_drawdown_pct_from_252d_high():
    s = pd.Series([100, 120, 90])
    assert drawdown_pct(s) == pytest.approx(-25.0)

def test_divergence_flag_on():
    r = divergence(-5.0, {"NVDA": -40, "MSFT": -20, "GOOGL": -20, "AMZN": -20})
    assert r["basket_n"] == 4 and r["gap_pp"] == pytest.approx(-20.0) and r["divergence_on"] is True

def test_divergence_off_when_index_deep():
    r = divergence(-12.0, {k: -40 for k in "ABCD"})
    assert r["divergence_on"] is False

def test_divergence_withheld_under_4_members():
    r = divergence(-5.0, {"NVDA": -40, "MSFT": -20, "GOOGL": -20})
    assert r["basket_n"] == 3 and r["divergence_on"] is None and r["gap_pp"] is None

def test_monthly_returns_excludes_current_month():
    idx = pd.to_datetime(["2026-10-30", "2026-11-28", "2026-12-01", "2026-12-02"])
    m = monthly_returns(pd.Series([100, 90, 95, 80], index=idx), date(2026, 12, 2))
    assert list(m.index.astype(str)) == ["2026-11"] and m.iloc[0] == pytest.approx(-10.0)

def test_losing_streak_counts_tail():
    assert losing_streak(pd.Series([1, -1, -2, -3])) == 3
    assert losing_streak(pd.Series([-1, 2])) == 0

def test_episodes_forward_returns_and_missing_future():
    # 월말 종가 12개: 3개월 연속 하락 후 회복, 끝에 진행 중 2개월 하락
    ...
    ep = streak_episodes(monthly, 2, month_close)
    assert ep["summary"]["n"] == 2
    assert ep["cases"][-1]["fwd_3m"] is None          # 미래 없음
    assert ep["summary"]["fwd_3m"]["median"] == pytest.approx(<첫 사례 값>)
```

(마지막 시험의 수열과 기대값은 구현자가 손으로 계산해 채운다: 기준 시점은 구간의 2번째 달 말, fwd_3m = 3개월 뒤 월말 종가/기준 − 1.)

- [ ] **Step 2: 실행해 실패 확인** — `python -m pytest tests/test_market_top.py -q --tb=line` → ImportError
- [ ] **Step 3: `market_top_calc.py` 구현** (pandas만 사용, 네트워크 없음)
- [ ] **Step 4: 통과 확인** — 같은 명령 → 7 passed
- [ ] **Step 5: 커밋** — `git add market_top_calc.py tests/test_market_top.py && git commit -m "market_top: pure drawdown/streak calculations"`

### Task 2: 수집기 + 알림 + 워크플로

**Files:**
- Create: `market_top_monitor.py`
- Modify: `.github/workflows/overseas-market.yml` (`ai_paradigm_monitor.py` 단계 다음에 같은 형식의 단계, env에 텔레그램 2개)
- Test: `tests/test_market_top.py` (추가)

**Interfaces:**
- Consumes: Task 1 함수 전부.
- Produces:
  - `build_payload(index_daily: pd.Series|None, members_daily: dict[str, pd.Series], today: date) -> dict|None` — `^GSPC` 없으면 None. 반환 키: `updated_at`(KST ISO), `drawdown: {"index_dd", "nvda_dd", **divergence(...)}`, `streak: {"months": int, "current_month_pct": float|None, "last_closed": "YYYY-MM"}`, `history: streak_episodes(...)` (min_len = streak or 3, cases는 최근 10건만).
  - `decide_alerts(prev: dict, payload: dict) -> list[str]` — prev가 비었으면 []. 이벤트: `"streak_up"`(months 증가), `"streak_end"`(prev>0 → 0), `"div_on"`/`"div_off"`(True↔False, None은 무시).
  - `format_alert(events: list[str], payload: dict) -> str` — 수치 + 사례 요약 한 줄 + `https://15678910.github.io/ai-finance/` + "참고 지표" 문구.
  - `main() -> int` — fetch(`fetch_history(t, period="max")` for ^GSPC, `"2y"` for members) → payload None이면 JSON·상태 그대로 두고 1 반환 → JSON 쓰기 → `load_state("market_top_state")` → 이벤트 있으면 `send_message` → `save_state("market_top_state", {"months":…, "divergence_on":…})` → 0.

- [ ] **Step 1: 실패하는 시험 추가**

```python
def test_decide_alerts_first_run_silent():
    assert decide_alerts({}, _payload(months=4, div=True)) == []

def test_decide_alerts_transitions():
    assert decide_alerts({"months": 3, "divergence_on": False}, _payload(4, True)) == ["streak_up", "div_on"]
    assert decide_alerts({"months": 2, "divergence_on": True}, _payload(0, None)) == ["streak_end"]
    assert decide_alerts({"months": 4, "divergence_on": True}, _payload(4, True)) == []

def test_build_payload_none_without_index():
    assert build_payload(None, {}, date(2026, 12, 17)) is None

def test_main_keeps_files_when_index_missing(monkeypatch, tmp_path):
    # fetch_history → None, OUTPUT_FILE·state_dir를 tmp_path로, send_message는 호출되면 실패
    ...
    assert main() == 1 and not (tmp_path / "market_top.json").exists()

def test_format_alert_mentions_reference_only():
    assert "참고 지표" in format_alert(["div_on"], _payload(4, True))
```

`_payload(months, div)`는 시험 파일 안의 작은 헬퍼(필요한 키만).

- [ ] **Step 2: 실패 확인** — `python -m pytest tests/test_market_top.py -q --tb=line`
- [ ] **Step 3: `market_top_monitor.py` 구현** (모듈 상수 `OUTPUT_FILE`, 경로는 `ai_paradigm_monitor.py`와 같은 방식; 상태 손상 시 `load_state`가 {}를 주므로 첫 실행 취급)
- [ ] **Step 4: 통과 확인** — 같은 명령 → 전부 passed
- [ ] **Step 5: 실제 실행** — 텔레그램 env 없이 `python market_top_monitor.py` → `docs/market_top.json` 생성, 첫 실행이라 발송 없음. 값(S&P 낙폭, months)을 눈으로 확인. 생성된 json·state는 커밋하지 않는다(Actions가 만든다): `git checkout`/삭제로 정리.
- [ ] **Step 6: 워크플로 수정** — `python -c "import yaml,sys;yaml.safe_load(open('.github/workflows/overseas-market.yml',encoding='utf-8'))"` 통과
- [ ] **Step 7: 커밋** — 위 3개 파일만

### Task 3: 대시보드 카드

**Files:**
- Modify: `docs/index.html` (`renderAiParadigm` 근처에 `renderMarketTop(mt)` 추가, line ~15066의 ai_paradigm fetch 옆에 `market_top.json` fetch, CAPEX 게이지 아래 컨테이너 `id="market-top-cards"`)

**Interfaces:**
- Consumes: Task 2 JSON 스키마.

- [ ] **Step 1: 렌더 함수 작성** — 카드 A: 막대 3개(S&P·NVDA·바스켓 n종), 괴리 %p, 배지(켜짐 "⚠ 2000년형 괴리"/꺼짐 "정상"/null "판정 보류"). 카드 B: "S&P n개월 연속 하락", 이번 달 %, 사례 표(시작·끝·길이·3/6/12M), 요약(n건, 중앙값, 상승 비율), n<5면 "표본 적음". `updated_at`이 3일 넘으면 "오래됨". 문자열은 `h()`.
- [ ] **Step 2: 로컬 확인** — Task 2 Step 5에서 만든 JSON을 잠시 두고 `docs-worktree` 미리보기(포트 5501): 카드 2개 렌더, 콘솔 에러 없음, AI 패러다임 기존 카드 그대로, JSON 없을 때(404) 다른 섹션 영향 없음. `node`로 인라인 스크립트 구문 확인.
- [ ] **Step 3: 커밋** — `docs/index.html`만

### Task 4: 보안 검토 · 마무리

- [ ] **Step 1:** `security-reviewer-low`(haiku)에 diff 검토 요청: 텔레그램 발송, env, innerHTML 이스케이프. CRITICAL/HIGH는 고친 뒤 재검토.
- [ ] **Step 2:** 전체 시험 `python -m pytest -q --tb=line` 종료 코드 0.
- [ ] **Step 3:** `git status -sb`가 브랜치 위인지 확인 후 사용자 승인 받아 master 반영·push.
