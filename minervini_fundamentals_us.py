"""
미너비니 펀더멘털 (미국) — SEC XBRL 분기 손익으로 이익 가속 점검 (미국 스크리너 후보 종목만)
=========================================================================================
한국판(minervini_fundamentals.py, DART)의 미국 짝. 채점 규칙·출력 스키마는 같은 함수를 import 해 쓴다.

데이터 1순위: SEC "companyfacts" (data.sec.gov/api/xbrl/companyfacts/CIK##########.json) — 키 없음, 무료.
  us-gaap 항목의 'frame' 이 CY2026Q3 처럼 달력 분기로 정규화돼 있어 분기 3개월 값을 바로 얻는다(회계연도가 달라도 SEC 가 맞춰 둠).
  4분기는 frame 이 없으면 연간(CY2025) − 1~3분기 합으로 만든다.
  티커→CIK: www.sec.gov/files/company_tickers.json (1회).
데이터 2순위(폴백): yfinance quarterly_income_stmt — 최근 4~5분기뿐이라 최신 분기 YoY 만 가능, 가속 판정은 '자료 부족'.

점수: 한국판과 같은 5항목(최근 분기 이익 YoY ≥ 25% 또는 흑자전환 · 이익 가속 · 매출 YoY ≥ 10% · OPM 개선 · 2분기 연속 흑자), 4점 이상 통과.
캐시: docs/minervini_fundamentals_us_state.json {facts:{ticker:{fetched, quarters}}} — 7일간 재사용.
출력: docs/minervini_fundamentals_us.json  (stocks 키 = 티커)
🚨 참고용 · 투자자문 아님. SEC 는 10-Q 제출(분기 말 + 40~45일) 뒤 반영.
"""

import json
import os
import re
import sys
import time
import urllib.request
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.state_store import load_state, save_state  # noqa: E402
from minervini_fundamentals import score_fundamentals, candidate_codes, DOC  # noqa: E402

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(BASE_DIR, "docs")
MINERVINI_FILE = os.path.join(DOCS, "minervini_us.json")
OUTPUT_FILE = os.path.join(DOCS, "minervini_fundamentals_us.json")
STATE_NAME = "minervini_fundamentals_us"
SEC_TICKERS = "https://www.sec.gov/files/company_tickers.json"
SEC_FACTS = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
# SEC 는 User-Agent 에 연락처 이메일이 없으면 403 으로 막는다(2026-12-06 확인). 이메일은 공개 저장소에 적지 않고
# GitHub secret SEC_CONTACT_EMAIL 로 넣는다 — 없으면 SEC 를 부르지 않고 yfinance 폴백만 쓴다.
def user_agent(email=None):
    email = (email if email is not None else os.environ.get("SEC_CONTACT_EMAIL", "")).strip()
    return {"User-Agent": f"ai-finance-dashboard/1.0 ({email})" if email else "ai-finance-dashboard/1.0 (+https://github.com/15678910/ai-finance)",
            "Accept": "application/json", "Accept-Encoding": "identity"}


def sec_enabled():
    return bool(os.environ.get("SEC_CONTACT_EMAIL", "").strip())


UA = user_agent()
CALL_GAP = 0.15                      # SEC 권고: 초당 10회 이하
CACHE_DAYS = 7
MAX_STOCKS = 150
BUDGET_S = 10 * 60

# us-gaap 태그 후보 (앞이 우선)
TAGS = {
    "rev": ["Revenues", "RevenueFromContractWithCustomerExcludingAssessedTax", "SalesRevenueNet", "RevenuesNetOfInterestExpense", "TotalRevenuesAndOtherIncome"],
    "op": ["OperatingIncomeLoss"],
    "ni": ["NetIncomeLoss", "ProfitLoss", "NetIncomeLossAvailableToCommonStockholdersBasic"],
    "eps": ["EarningsPerShareDiluted", "EarningsPerShareBasic"],
}
NOTE = ("SEC XBRL(companyfacts) 분기 손익 기반 이익 가속 점검 — 미국 미너비니 스크리너 후보만 조회. frame(달력 분기)이 없는 항목은 비어 "
        "있을 수 있고, 일회성 손익·회계기준 차이는 걸러내지 못한다. SEC 가 막히면 yfinance 최근 4~5분기로 최신 분기 YoY 만 계산. 투자자문 아님.")


def _get(url, timeout=30):
    return urllib.request.urlopen(urllib.request.Request(url, headers=user_agent()), timeout=timeout).read().decode("utf-8", "replace")


# ── 파싱 (순수) ───────────────────────────────────────────────────────────────
def parse_ticker_map(payload):
    """company_tickers.json → {TICKER: cik10}. 야후 표기(BRK-B)를 SEC 표기(BRK-B 도 쓰지만 BRK.B 가 많음) 양쪽으로 넣는다."""
    out = {}
    rows = payload.values() if isinstance(payload, dict) else payload
    for r in rows or []:
        try:
            t, cik = str(r["ticker"]).upper(), f"{int(r['cik_str']):010d}"
        except Exception:
            continue
        out[t] = cik
        out[t.replace(".", "-")] = cik
    return out


def quarters_from_facts(facts):
    """companyfacts → [{q, year, qn, rev, op, ni, eps, rev_prev, …}] 최신순. frame 'CYyyyyQn' 의 분기값 사용, 4분기는 연간 − 1~3분기."""
    gaap = ((facts or {}).get("facts") or {}).get("us-gaap") or {}
    by_q, annual = {}, {}
    for key, tags in TAGS.items():
        for tag in tags:
            units = (gaap.get(tag) or {}).get("units") or {}
            vals = units.get("USD") or units.get("USD/shares") or []
            got = False
            for it in vals:
                fr = it.get("frame") or ""
                m = re.fullmatch(r"CY(\d{4})Q([1-4])", fr)
                if m:
                    by_q.setdefault((int(m.group(1)), int(m.group(2))), {})[key] = float(it["val"]); got = True
                elif re.fullmatch(r"CY(\d{4})", fr):
                    annual.setdefault(int(fr[2:]), {})[key] = float(it["val"]); got = True
            if got:
                break                                           # 태그 하나가 자료를 주면 다음 후보는 보지 않는다
    # 4분기 보충: 연간 − (Q1+Q2+Q3) (세 분기가 모두 있을 때만, EPS 는 합산이 부정확하므로 제외)
    for year, a in annual.items():
        if (year, 4) in by_q:
            continue
        q123 = [by_q.get((year, n)) for n in (1, 2, 3)]
        if all(q123):
            q4 = {}
            for key in ("rev", "op", "ni"):
                if a.get(key) is not None and all(q.get(key) is not None for q in q123):
                    q4[key] = a[key] - sum(q[key] for q in q123)
            if q4:
                by_q[(year, 4)] = q4
    out = []
    for (year, qn) in sorted(by_q, reverse=True):
        cur, prev = by_q[(year, qn)], by_q.get((year - 1, qn), {})
        row = {"q": f"{year}Q{qn}", "year": year, "qn": qn}
        for key in ("rev", "op", "ni", "eps"):
            row[key] = cur.get(key)
            row[key + "_prev"] = prev.get(key)
        row["ni_owner"] = None; row["ni_owner_prev"] = None
        out.append(row)
    return out


def quarters_from_yf(df):
    """yfinance quarterly_income_stmt(DataFrame, 열=분기 말 날짜) → 같은 형식(최근 4~5분기, 전년 동기는 있는 범위만)."""
    try:
        cols = list(df.columns)
    except Exception:
        return []
    def pick(names):
        for n in names:
            if n in df.index:
                return df.loc[n]
        return None
    rows = {"rev": pick(["Total Revenue", "Operating Revenue"]), "op": pick(["Operating Income"]), "ni": pick(["Net Income", "Net Income Common Stockholders"]), "eps": pick(["Diluted EPS", "Basic EPS"])}
    by_q = {}
    for c in cols:
        try:
            d = c.to_pydatetime() if hasattr(c, "to_pydatetime") else datetime.fromisoformat(str(c)[:10])
        except Exception:
            continue
        qn = (d.month - 1) // 3 + 1
        rec = {}
        for key, ser in rows.items():
            if ser is not None:
                try:
                    v = float(ser[c])
                    if v == v:
                        rec[key] = v
                except Exception:
                    pass
        if rec:
            by_q[(d.year, qn)] = rec
    out = []
    for (year, qn) in sorted(by_q, reverse=True):
        cur, prev = by_q[(year, qn)], by_q.get((year - 1, qn), {})
        row = {"q": f"{year}Q{qn}", "year": year, "qn": qn, "ni_owner": None, "ni_owner_prev": None}
        for key in ("rev", "op", "ni", "eps"):
            row[key] = cur.get(key); row[key + "_prev"] = prev.get(key)
        out.append(row)
    return out


# ── 수집 ──────────────────────────────────────────────────────────────────────
def fetch_sec_quarters(ticker, cik, get=_get):
    facts = json.loads(get(SEC_FACTS.format(cik=cik)))
    return quarters_from_facts(facts)


def fetch_yf_quarters(ticker):
    import yfinance as yf
    return quarters_from_yf(yf.Ticker(ticker).quarterly_income_stmt)


def collect(codes, cmap, state, now, get=_get, sleep=time.sleep, yf_fetch=fetch_yf_quarters, budget_s=BUDGET_S, save=None, clock=time.monotonic, log=print):
    """후보별 분기 손익(캐시 7일) → {ticker: {name, source, quarters, 점수…}}"""
    cache = state.setdefault("facts", {})
    today = now.strftime("%Y-%m-%d")
    results, calls, deferred, sec_fail = {}, 0, 0, 0
    t0 = clock()
    for i, (code, name) in enumerate(codes, 1):
        ent = cache.get(code)
        fresh = ent and (datetime.strptime(today, "%Y-%m-%d") - datetime.strptime(ent.get("fetched", "2000-01-01"), "%Y-%m-%d")).days < CACHE_DAYS
        if fresh and cmap and ent.get("source") != "sec" and not ent.get("sec_available"):
            fresh = False                                       # SEC 가 막혀 있을 때 yfinance 로 받아 둔 캐시는 SEC 가 열리면 버리고 전체 이력으로 다시 받는다
        if not fresh:
            if clock() - t0 > budget_s:
                deferred += 1
                ent = ent or {"quarters": [], "source": None}
            else:
                quarters, source = [], None
                cik = cmap.get(code) or cmap.get(code.replace("-", "."))
                if cik:
                    try:
                        quarters = fetch_sec_quarters(code, cik, get=get); source = "sec"
                    except Exception as e:
                        sec_fail += 1
                        log(f"  [WARN] SEC {code}: {str(e)[:80]}")
                    calls += 1
                    sleep(CALL_GAP)
                if not quarters:
                    try:
                        quarters = yf_fetch(code); source = "yfinance" if quarters else None
                    except Exception as e:
                        log(f"  [WARN] yfinance {code}: {str(e)[:80]}")
                ent = {"fetched": today, "quarters": quarters[:10], "source": source, "sec_available": bool(cmap)}
                cache[code] = ent
        fund = score_fundamentals(ent.get("quarters") or [])
        if not ent.get("quarters") and deferred and not fresh:
            fund["reason"] = "이번 실행 시간 예산 초과 — 다음 실행에서 수집"
        if ent.get("source") == "yfinance" and fund.get("n_quarters", 0) < 7:
            for ch in fund.get("checks") or []:
                if ch["label"].startswith("이익 가속"):
                    ch["value"] += " (yfinance 4~5분기 — 가속 판정 자료 부족)"
        results[code] = {"name": name, "source": ent.get("source"), "quarters": (ent.get("quarters") or [])[:6], **fund}
        if save and i % 10 == 0:
            save(state)
    state.update({"calls_last_run": calls, "deferred_last_run": deferred, "sec_fail_last_run": sec_fail})
    return results


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    now = datetime.now(KST)
    try:
        with open(MINERVINI_FILE, encoding="utf-8") as f:
            mn = json.load(f)
    except Exception as e:
        print(f"[ERROR] minervini_us.json 없음: {e}")
        return 1
    codes = candidate_codes(mn, MAX_STOCKS)
    if not codes:
        print("[WARN] 후보 종목 없음 — 보존")
        return 0
    state = load_state(STATE_NAME)
    cmap = {}
    if not sec_enabled():
        print("  [INFO] SEC_CONTACT_EMAIL 미설정 — SEC 는 연락처 없는 요청을 403 으로 막으므로 yfinance 폴백만 사용 (가속 판정 자료 부족)")
    else:
        try:
            cmap = parse_ticker_map(json.loads(_get(SEC_TICKERS)))
            state["ticker_map_n"] = len(cmap)
        except Exception as e:
            print(f"  [WARN] SEC 티커 목록 실패 — yfinance 폴백만 사용: {str(e)[:80]}")
    results = collect(codes, cmap, state, now, save=lambda s: save_state(STATE_NAME, s))
    save_state(STATE_NAME, state)
    scored = [r for r in results.values() if r.get("score") is not None]
    src = {"sec": sum(1 for r in results.values() if r.get("source") == "sec"), "yfinance": sum(1 for r in results.values() if r.get("source") == "yfinance")}
    out = {"generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "as_of": mn.get("as_of"), "market": "미국",
           "counts": {"candidates": len(codes), "scored": len(scored), "passed": sum(1 for r in scored if r.get("passed")),
                      "calls": state.get("calls_last_run", 0), "deferred": state.get("deferred_last_run", 0), "sec_fail": state.get("sec_fail_last_run", 0), "source": src},
           "sec_enabled": sec_enabled() and bool(cmap), "stocks": results, "docs": DOC, "note": NOTE}
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    c = out["counts"]
    print(f"[OK] {OUTPUT_FILE}  (후보 {c['candidates']} · 채점 {c['scored']} · 통과 {c['passed']} · SEC 호출 {c['calls']} · SEC 실패 {c['sec_fail']} · 출처 {src} · 미룸 {c['deferred']})")
    for code, r in results.items():
        if r.get("passed"):
            print(f"    ✅ {r['name']} ({code}) {r['score']}점 · {r.get('latest_q')} · {' / '.join(ch['value'] for ch in r['checks'][:3])}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
