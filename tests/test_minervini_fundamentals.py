"""minervini_fundamentals.py — DART 분기 손익 파싱·4분기 산출·이익 가속 채점·캐시 (가짜 DART 응답)."""

import os
import sys
import json
from datetime import datetime, timezone, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

MF = pytest.importorskip("minervini_fundamentals")
KST = timezone(timedelta(hours=9))
NOW = datetime(2026, 12, 6, 18, 45, tzinfo=KST)


def _row(aid, nm, cur, prev_q=None, cur_add=None, prev_add=None, prev=None):
    return {"sj_div": "IS", "account_id": aid, "account_nm": nm, "thstrm_amount": str(cur),
            "frmtrm_q_amount": "" if prev_q is None else str(prev_q), "thstrm_add_amount": "" if cur_add is None else str(cur_add),
            "frmtrm_add_amount": "" if prev_add is None else str(prev_add), "frmtrm_amount": "" if prev is None else str(prev)}


def _quarter(rev, rev_p, op, op_p, ni, ni_p, eps, eps_p, add=None):
    """분기보고서 흉내 — add=(rev_add, rev_add_prev, ...) 누적"""
    a = add or {}
    return {"fs_div": "CFS", "rows": [
        _row("ifrs-full_Revenue", "매출액", rev, rev_p, a.get("rev"), a.get("rev_p")),
        _row("dart_OperatingIncomeLoss", "영업이익", op, op_p, a.get("op"), a.get("op_p")),
        _row("ifrs-full_ProfitLoss", "분기순이익", ni, ni_p, a.get("ni"), a.get("ni_p")),
        _row("ifrs-full_BasicEarningsLossPerShare", "기본주당이익", eps, eps_p, a.get("eps"), a.get("eps_p")),
    ]}


def _annual(rev, rev_p, op, op_p, ni, ni_p, eps, eps_p):
    return {"fs_div": "CFS", "rows": [
        _row("ifrs-full_Revenue", "매출액", rev, prev=rev_p), _row("dart_OperatingIncomeLoss", "영업이익", op, prev=op_p),
        _row("ifrs-full_ProfitLoss", "당기순이익", ni, prev=ni_p), _row("ifrs-full_BasicEarningsLossPerShare", "기본주당이익", eps, prev=eps_p),
        {"sj_div": "BS", "account_id": "ifrs-full_Equity", "account_nm": "자본총계", "thstrm_amount": "1"},
    ]}


# 가속 성장 종목: EPS YoY 2026Q1 +20% → Q2 +50% → Q3 +100%, 매출 +15%, OPM 개선, 흑자 연속
ACCEL = {
    (2026, "11013"): _quarter(1150, 1000, 150, 100, 120, 100, 120, 100),
    (2026, "11012"): _quarter(1150, 1000, 180, 100, 150, 100, 150, 100, add={"rev": 2300, "rev_p": 2000, "op": 330, "op_p": 200, "ni": 270, "ni_p": 200, "eps": 270, "eps_p": 200}),
    (2026, "11014"): _quarter(1150, 1000, 220, 100, 200, 100, 200, 100, add={"rev": 3450, "rev_p": 3000, "op": 550, "op_p": 300, "ni": 470, "ni_p": 300, "eps": 470, "eps_p": 300}),
    (2025, "11013"): _quarter(1000, 900, 100, 90, 100, 90, 100, 90),
    (2025, "11012"): _quarter(1000, 900, 100, 90, 100, 90, 100, 90, add={"rev": 2000, "rev_p": 1800, "op": 200, "op_p": 180, "ni": 200, "ni_p": 180, "eps": 200, "eps_p": 180}),
    (2025, "11014"): _quarter(1000, 900, 100, 90, 100, 90, 100, 90, add={"rev": 3000, "rev_p": 2700, "op": 300, "op_p": 270, "ni": 300, "ni_p": 270, "eps": 300, "eps_p": 270}),
    (2025, "11011"): _annual(4100, 3700, 410, 370, 410, 370, 410, 370),      # 2025Q4 = 1100 / 110 / 110 / 110 · 2024Q4 = 1000 / 100 / 100 / 100
}


def test_parse_and_build_quarters_including_q4():
    reports = {k: (MF.parse_annual_report(v) if k[1] == "11011" else MF.parse_quarter_report(v)) for k, v in ACCEL.items()}
    qs = MF.build_quarters(reports)
    assert [q["q"] for q in qs] == ["2026Q3", "2026Q2", "2026Q1", "2025Q4", "2025Q3", "2025Q2", "2025Q1"]
    q4 = next(q for q in qs if q["q"] == "2025Q4")
    assert q4["rev"] == 1100 and q4["rev_prev"] == 1000 and q4["eps"] == 110 and q4["eps_prev"] == 100
    assert qs[0]["eps"] == 200 and qs[0]["eps_prev"] == 100


def test_score_acceleration_passes_and_decel_fails():
    reports = {k: (MF.parse_annual_report(v) if k[1] == "11011" else MF.parse_quarter_report(v)) for k, v in ACCEL.items()}
    f = MF.score_fundamentals(MF.build_quarters(reports))
    assert f["profit_key"] == "eps" and f["growth"][:3] == [100.0, 50.0, 20.0] and f["score"] == 5 and f["passed"]
    assert f["checks"][1]["value"] == "+20% → +50% → +100%" and f["checks"][3]["value"] == "19.1% (전년 10.0%)"
    # 감속: Q3 +5% < Q2 +50%, OPM 9.6% < 전년 10% → 이익·가속·OPM 실패, 매출·흑자만 통과 → 2점
    decel = dict(ACCEL)
    decel[(2026, "11014")] = _quarter(1150, 1000, 110, 100, 105, 100, 105, 100, add={"rev": 3450, "rev_p": 3000, "op": 440, "op_p": 300, "ni": 375, "ni_p": 300, "eps": 375, "eps_p": 300})
    r2 = {k: (MF.parse_annual_report(v) if k[1] == "11011" else MF.parse_quarter_report(v)) for k, v in decel.items()}
    f2 = MF.score_fundamentals(MF.build_quarters(r2))
    assert f2["score"] == 2 and not f2["passed"] and [c["ok"] for c in f2["checks"]] == [False, False, True, False, True]
    assert MF.yoy(50, -10) == "turn" and MF.yoy(-5, 10) == "loss" and MF.yoy(None, 1) is None
    assert MF.score_fundamentals([])["score"] is None


def test_expected_reports_by_date():
    assert (2026, "11014") in MF.expected_reports(NOW) and (2026, "11013") in MF.expected_reports(NOW)
    early = datetime(2026, 2, 10, tzinfo=KST)
    exp = MF.expected_reports(early)
    assert (2025, "11011") not in exp and (2024, "11011") in exp and (2026, "11013") not in exp


def test_collect_uses_cache_and_retries_missing_after_week(monkeypatch):
    calls = []
    def fake_get(url, timeout=25):
        calls.append(url)
        import re as _re
        m = _re.search(r"bsns_year=(\d+)&reprt_code=(\d+)&fs_div=(\w+)", url)
        y, rc, fs = int(m.group(1)), m.group(2), m.group(3)
        if (y, rc) == (2026, "11014"):                                    # 3분기 보고서 아직 없음
            return json.dumps({"status": "013", "message": "no data"}).encode()
        if fs == "OFS":
            return json.dumps({"status": "013"}).encode()
        rep = ACCEL[(y, rc)]
        return json.dumps({"status": "000", "list": rep["rows"]}).encode()
    state = {}
    res = MF.collect("k", [("000001", "가속주")], {"000001": "00000001"}, state, NOW, get=fake_get, sleep=lambda s: None)
    r = res["000001"]
    assert r["latest_q"] == "2026Q2" and r["score"] is not None and len(state["reports"]["00000001"]) == 6
    assert state["missing"]["00000001:2026-11014"] == "2026-12-06"
    n1 = len(calls)
    assert n1 == 6 + 2                                                    # 6개 보고서(CFS) + 3분기 CFS·OFS 실패 2회
    MF.collect("k", [("000001", "가속주")], {"000001": "00000001"}, state, NOW, get=fake_get, sleep=lambda s: None)
    assert len(calls) == n1                                               # 전부 캐시·결측 7일 보류 → 호출 0
    later = NOW + timedelta(days=8)
    MF.collect("k", [("000001", "가속주")], {"000001": "00000001"}, state, later, get=fake_get, sleep=lambda s: None)
    assert len(calls) == n1 + 2                                           # 결측 보고서만 재시도
    assert MF.candidate_codes({"setups": [{"code": "A", "name": "a"}], "near": [{"code": "A"}, {"code": "B", "name": "b"}]}) == [("A", "a"), ("B", "b")]


def test_collect_respects_time_budget_and_saves_periodically():
    calls, saves = [], []
    def fake_get(url, timeout=25):
        calls.append(url)
        import re as _re
        m = _re.search(r"bsns_year=(\d+)&reprt_code=(\d+)&fs_div=(\w+)", url)
        y, rc, fs = int(m.group(1)), m.group(2), m.group(3)
        if (y, rc) == (2026, "11014") or fs == "OFS":
            return json.dumps({"status": "013"}).encode()
        return json.dumps({"status": "000", "list": ACCEL[(y, rc)]["rows"]}).encode()
    t = [0.0]
    def clock():
        return t[0]
    def sleep(s):
        t[0] += 10.0                                                      # 호출마다 10초 흐른다고 치면
    codes = [(f"{i:06d}", f"종목{i}") for i in range(1, 31)]
    cmap = {c: f"{i:08d}" for i, (c, _) in enumerate(codes, 1)}
    state = {}
    res = MF.collect("k", codes, cmap, state, NOW, get=fake_get, sleep=sleep, budget_s=100, save=lambda s: saves.append(len(s["reports"])), clock=clock)
    fetched = [c for c, r in res.items() if r.get("score") is not None]
    deferred = [c for c, r in res.items() if r.get("score") is None and "예산" in (r.get("reason") or "")]
    assert 1 <= len(fetched) <= 12 and len(deferred) >= 15 and state["deferred_last_run"] > 0   # 예산 100초(종목당 10초) → 열 종목쯤 받고 나머지는 미룸
    assert saves and saves[-1] >= 1                                       # 중간 저장이 호출됐다
    # 다음 실행: 받아 둔 종목은 캐시로 바로 채점, 나머지를 이어서 받는다
    n = len(calls)
    t[0] = 0.0
    res2 = MF.collect("k", codes, cmap, state, NOW, get=fake_get, sleep=sleep, budget_s=100, clock=clock)
    assert len([c for c, r in res2.items() if r.get("score") is not None]) > len(fetched) and len(calls) > n
