"""minervini_fundamentals_us.py — SEC frame 파싱(4분기 보충)·yfinance 폴백·캐시·채점."""

import os
import sys
import json
from datetime import datetime, timezone, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

MU = pytest.importorskip("minervini_fundamentals_us")
KST = timezone(timedelta(hours=9))
NOW = datetime(2026, 12, 7, 7, 25, tzinfo=KST)


def _facts():
    """매출 1000→1150(+15%), 영업이익 100→150/180/220, 순이익 100→120/150/200, EPS 1.00→1.20/1.50/2.00 (2026Q1~Q3 가속). 2025 는 4분기 frame 없음 → 연간으로 보충."""
    def ent(fr, v):
        return {"val": v, "frame": fr, "form": "10-Q"}
    rev = [ent(f"CY2025Q{q}", 1000) for q in (1, 2, 3)] + [ent("CY2025", 4100)] + [ent(f"CY2026Q{q}", 1150) for q in (1, 2, 3)] + [ent(f"CY2024Q{q}", 900) for q in (1, 2, 3, 4)]
    op = [ent(f"CY2025Q{q}", 100) for q in (1, 2, 3)] + [ent("CY2025", 410)] + [ent("CY2026Q1", 150), ent("CY2026Q2", 180), ent("CY2026Q3", 220)] + [ent(f"CY2024Q{q}", 90) for q in (1, 2, 3, 4)]
    ni = [ent(f"CY2025Q{q}", 100) for q in (1, 2, 3)] + [ent("CY2025", 410)] + [ent("CY2026Q1", 120), ent("CY2026Q2", 150), ent("CY2026Q3", 200)] + [ent(f"CY2024Q{q}", 90) for q in (1, 2, 3, 4)]
    eps = [ent(f"CY2025Q{q}", 1.0) for q in (1, 2, 3)] + [ent("CY2026Q1", 1.2), ent("CY2026Q2", 1.5), ent("CY2026Q3", 2.0)] + [ent(f"CY2024Q{q}", 0.9) for q in (1, 2, 3, 4)]
    return {"facts": {"us-gaap": {
        "Revenues": {"units": {"USD": rev}}, "OperatingIncomeLoss": {"units": {"USD": op}},
        "NetIncomeLoss": {"units": {"USD": ni}}, "EarningsPerShareDiluted": {"units": {"USD/shares": eps}}}}}


def test_quarters_from_facts_and_q4_backfill():
    qs = MU.quarters_from_facts(_facts())
    assert [q["q"] for q in qs][:5] == ["2026Q3", "2026Q2", "2026Q1", "2025Q4", "2025Q3"]
    q4 = next(q for q in qs if q["q"] == "2025Q4")
    assert q4["rev"] == 1100 and q4["ni"] == 110 and q4["rev_prev"] == 900 and q4["eps"] is None       # 연간 − 3분기, EPS 는 보충 안 함
    top = qs[0]
    assert top["eps"] == 2.0 and top["eps_prev"] == 1.0 and top["rev"] == 1150 and top["rev_prev"] == 1000
    f = MU.score_fundamentals(qs)
    assert f["profit_key"] == "eps" and f["growth"][:3] == [100.0, 50.0, 20.0] and f["score"] == 5 and f["passed"]


def test_ticker_map_and_yf_fallback_shape():
    m = MU.parse_ticker_map({"0": {"cik_str": 320193, "ticker": "AAPL", "title": "Apple"}, "1": {"cik_str": 1067983, "ticker": "BRK.B", "title": "Berkshire"}})
    assert m["AAPL"] == "0000320193" and m["BRK-B"] == "0001067983" and m["BRK.B"] == "0001067983"
    pd = pytest.importorskip("pandas")
    cols = [pd.Timestamp("2026-09-30"), pd.Timestamp("2026-06-30"), pd.Timestamp("2026-03-31"), pd.Timestamp("2025-12-31"), pd.Timestamp("2025-09-30")]
    df = pd.DataFrame([[1150, 1100, 1050, 1020, 1000], [220, 180, 150, 110, 100], [200, 150, 120, 110, 100], [2.0, 1.5, 1.2, 1.1, 1.0]],
                      index=["Total Revenue", "Operating Income", "Net Income", "Diluted EPS"], columns=cols)
    qs = MU.quarters_from_yf(df)
    assert qs[0]["q"] == "2026Q3" and qs[0]["eps"] == 2.0 and qs[0]["eps_prev"] == 1.0 and qs[1]["eps_prev"] is None       # 2025Q2 없음


def test_collect_cache_sec_then_fallback_and_budget():
    calls = []
    def get(url, timeout=30):
        calls.append(url)
        if "CIK0000000002" in url:
            raise RuntimeError("403")
        return json.dumps(_facts())
    yf_calls = []
    def yf_fetch(t):
        yf_calls.append(t)
        return [{"q": "2026Q3", "year": 2026, "qn": 3, "rev": 10, "rev_prev": 8, "op": 2, "op_prev": 1, "ni": 1.5, "ni_prev": 1, "eps": 0.3, "eps_prev": 0.2, "ni_owner": None, "ni_owner_prev": None},
                {"q": "2026Q2", "year": 2026, "qn": 2, "rev": 9, "rev_prev": None, "op": 1.5, "op_prev": None, "ni": 1.2, "ni_prev": None, "eps": 0.25, "eps_prev": None, "ni_owner": None, "ni_owner_prev": None}]
    codes = [("AAPL", "Apple"), ("ZZZ", "NoCik"), ("BAD", "SecFails")]
    cmap = {"AAPL": "0000000001", "BAD": "0000000002"}
    state = {}
    res = MU.collect(codes, cmap, state, NOW, get=get, sleep=lambda s: None, yf_fetch=yf_fetch, log=lambda *a: None)
    assert res["AAPL"]["source"] == "sec" and res["AAPL"]["passed"] and res["AAPL"]["latest_q"] == "2026Q3"
    assert res["ZZZ"]["source"] == "yfinance" and res["BAD"]["source"] == "yfinance" and state["sec_fail_last_run"] == 1
    assert any("가속 판정 자료 부족" in ch["value"] for ch in res["ZZZ"]["checks"])
    n = len(calls)
    res2 = MU.collect(codes, cmap, state, NOW + timedelta(days=1), get=get, sleep=lambda s: None, yf_fetch=yf_fetch, log=lambda *a: None)
    assert len(calls) == n and res2["AAPL"]["passed"]                                   # 7일 캐시
    t = [0.0]
    state3 = {}
    res3 = MU.collect([("A", "a"), ("B", "b"), ("C", "c")], {"A": "0000000001", "B": "0000000001", "C": "0000000001"}, state3, NOW,
                      get=get, sleep=lambda s: t.__setitem__(0, t[0] + 100), yf_fetch=yf_fetch, budget_s=150, clock=lambda: t[0], log=lambda *a: None)
    assert state3["deferred_last_run"] >= 1 and res3["A"]["score"] is not None


def test_user_agent_uses_secret_email_only_when_set(monkeypatch):
    monkeypatch.delenv("SEC_CONTACT_EMAIL", raising=False)
    assert "@" not in MU.user_agent()["User-Agent"] and not MU.sec_enabled()
    monkeypatch.setenv("SEC_CONTACT_EMAIL", " someone@example.com ")
    assert MU.user_agent()["User-Agent"] == "ai-finance-dashboard/1.0 (someone@example.com)" and MU.sec_enabled()


def test_yf_cache_is_refetched_once_sec_becomes_available():
    calls = []
    def get(url, timeout=30):
        calls.append(url); return json.dumps(_facts())
    yf = lambda t: [{"q": "2026Q3", "year": 2026, "qn": 3, "rev": 10, "rev_prev": 8, "op": 2, "op_prev": 1, "ni": 1.5, "ni_prev": 1, "eps": 0.3, "eps_prev": 0.2, "ni_owner": None, "ni_owner_prev": None}]
    state = {}
    r1 = MU.collect([("AAPL", "Apple")], {}, state, NOW, get=get, sleep=lambda s: None, yf_fetch=yf, log=lambda *a: None)      # SEC 막힘(cmap 비어 있음)
    assert r1["AAPL"]["source"] == "yfinance" and not calls
    r2 = MU.collect([("AAPL", "Apple")], {"AAPL": "0000000001"}, state, NOW + timedelta(days=1), get=get, sleep=lambda s: None, yf_fetch=yf, log=lambda *a: None)
    assert r2["AAPL"]["source"] == "sec" and len(calls) == 1                                                                    # 열리자마자 다시 받음
    r3 = MU.collect([("AAPL", "Apple")], {"AAPL": "0000000001"}, state, NOW + timedelta(days=2), get=get, sleep=lambda s: None, yf_fetch=yf, log=lambda *a: None)
    assert r3["AAPL"]["source"] == "sec" and len(calls) == 1                                                                    # 이후엔 캐시
