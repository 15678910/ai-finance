"""minervini_screener.py — 트렌드 템플릿·VCP·리스크 계산 테스트 (합성 데이터)."""

import os
import sys
import json

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

MV = pytest.importorskip("minervini_screener")


def _vcp_series():
    """베이스 고점 100 → 80(-20%) → 98 → 88(-10.2%) → 99 → 94(-5.1%) → 97.5 (피벗 99 아래 1.5%). 거래량은 갈수록 감소."""
    path = ([100] + [100 - 2 * i for i in range(1, 11)]          # 98..80 (10일 하락)
            + [80 + 2 * i for i in range(1, 10)]                 # 82..98 (9일 반등)
            + [98 - i for i in range(1, 11)]                     # 97..88
            + [88 + i for i in range(1, 12)]                     # 89..99
            + [99 - i for i in range(1, 6)]                      # 98..94
            + [94 + 0.7 * i for i in range(1, 6)])               # 94.7..97.5
    n = len(path)
    pre = [70 + 0.15 * i for i in range(200)]                    # 상승 추세, 베이스 직전 ≈ 100 (200일선 상승)
    o = [p * 0.995 for p in path]; h = [p * 1.01 for p in path]; l = [p * 0.99 for p in path]
    v = [int(2_000_000 * (1 - 0.012 * i)) for i in range(n)]    # 거래량 건조
    return {"d": [f"2026-{10 + i // 30:02d}-{1 + i % 30:02d}" for i in range(n)], "o": o, "h": h, "l": l, "c": path, "v": v, "cpre": pre}


def test_vcp_detects_successive_contractions_and_scores():
    d = _vcp_series()
    r = MV.vcp_analyze(d)
    assert r["valid"] and r["n_contractions"] == 3 and r["contracting"]
    assert r["contractions"][0] > r["contractions"][1] > r["contractions"][2] and r["last_depth_pct"] < 10
    assert r["dry_up_ratio"] < 1.0 and 0 < r["dist_to_pivot_pct"] < 5 and not r["breakout"]
    assert r["score"] >= 60 and r["pass"]
    assert r["stop"] == max(round(94 * 0.99), round(r["pivot"] * 0.92)) and r["target_2r"] > r["pivot"]
    assert r["risk_pct"] <= 8.0


def test_vcp_breakout_flag_and_short_base():
    d = _vcp_series()
    d2 = {k: (list(v) if isinstance(v, list) else v) for k, v in d.items()}
    d2["c"][-1] = 101.0; d2["h"][-1] = 102.0; d2["v"][-1] = 10_000_000       # 피벗(≈100) 돌파 + 거래량
    r = MV.vcp_analyze(d2)
    assert r["breakout"] is True and r["parts"]["near_pivot"] == 25 and r["extended"] is False
    # 피벗을 이미 5% 넘게 지나친 경우(돌파 후 확장) — 거래량 없이 위에 있으면 셋업이 아니다
    d3 = {k: (list(v) if isinstance(v, list) else v) for k, v in d.items()}
    d3["c"][-1] = 112.0; d3["h"][-1] = 113.0
    r3 = MV.vcp_analyze(d3)
    assert r3["extended"] is True and r3["pass"] is False
    short = {k: (v[-10:] if isinstance(v, list) and k != "cpre" else v) for k, v in d.items()}
    assert MV.vcp_analyze(short)["valid"] is False


def test_trend_template_all_pass_on_uptrend_and_fail_on_downtrend():
    up = [100 + 0.3 * i for i in range(260)]
    tt = MV.trend_template(up, rs_rank=85)
    assert tt["all"] and tt["passed"] == 8 and tt["ma"]["ma200_months_up"] >= 1
    down = [200 - 0.4 * i for i in range(260)]
    td = MV.trend_template(down, rs_rank=20)
    assert not td["all"] and td["passed"] <= 2 and "RS 순위 ≥ 70" in [x["label"] for x in td["criteria"] if not x["ok"]]
    short = MV.trend_template([1, 2, 3], rs_rank=None)
    assert short["passed"] == 0


def test_rs_ranks_percentile():
    raw = {"a": 0.5, "b": -0.1, "c": 0.2, "d": None}
    rk = MV.rs_ranks(raw)
    assert rk["a"] == 99 and rk["b"] < rk["c"] < rk["a"] and "d" not in rk
    assert MV.rs_raw([100] * 70 + [110]) > 0 and MV.rs_raw([1]) is None


def test_screen_and_main(monkeypatch, tmp_path):
    good = _vcp_series()
    bad = {"d": good["d"], "o": [50 - 0.2 * i for i in range(len(good["c"]))], "h": [50 - 0.2 * i + 0.5 for i in range(len(good["c"]))],
           "l": [50 - 0.2 * i - 0.5 for i in range(len(good["c"]))], "c": [50 - 0.2 * i for i in range(len(good["c"]))],
           "v": [1_000_000] * len(good["c"]), "cpre": [80 - 0.15 * i for i in range(200)]}
    charts = {"AAA": good, "BBB": bad}
    halted = {k: (list(v) if isinstance(v, list) else v) for k, v in good.items()}
    halted["v"] = halted["v"][:-5] + [0, 0, 0, 0, 0]                       # 거래정지: 최근 5일 거래량 0
    charts["CCC"] = halted
    info = {"AAA": {"name": "좋은주", "market": "KOSPI", "mcap_b": 2.0}, "BBB": {"name": "나쁜주", "market": "KOSDAQ", "mcap_b": 0.5}, "CCC": {"name": "정지주", "market": "KOSDAQ", "mcap_b": 0.3}}
    res = MV.screen(charts, info)
    assert res["counts"]["universe"] == 2 and res["counts"]["halted_excluded"] == 1 and res["halted"] == ["CCC"]
    assert [r["code"] for r in res["setups"]] == ["AAA"]
    assert res["setups"][0]["tt_passed"] >= 7 and res["counts"]["breakouts"] == 0
    (tmp_path / "charts.json").write_text(json.dumps(charts), encoding="utf-8")
    (tmp_path / "mb.json").write_text(json.dumps({"stocks": list({**v, "code": k} for k, v in info.items()), "gate": {"open": False}, "score": 14.7, "grade": "극약세"}), encoding="utf-8")
    monkeypatch.setattr(MV, "CHART_FILE", str(tmp_path / "charts.json"))
    monkeypatch.setattr(MV, "BREADTH_FILE", str(tmp_path / "mb.json"))
    monkeypatch.setattr(MV, "OUTPUT_FILE", str(tmp_path / "mn.json"))
    assert MV.main() == 0
    out = json.load(open(tmp_path / "mn.json", encoding="utf-8"))
    assert out["gate_blocked"] is True and out["setups"][0]["name"] == "좋은주" and len(out["docs"]["criteria"]) == 8
    monkeypatch.setattr(MV, "CHART_FILE", str(tmp_path / "missing.json"))
    assert MV.main() == 1
