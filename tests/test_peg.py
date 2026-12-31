"""PEG(주가수익성장비율) 계산 시험 — 네트워크 없이 돈다."""
import os
import sys

import pandas as pd

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import value_screener as vs


def _est(this=1000.0, nxt=1200.0, n=10):
    return {"eps_this": this, "eps_next": nxt, "analysts": n}


def test_basic_peg():
    # PER = 24000/1200 = 20배, 성장 20% → PEG 1.0
    p = vs.calculate_peg(24000, _est(), "통신")
    assert (p["peg"], p["forward_per"], p["growth_pct"], p["analysts"]) == (1.0, 20.0, 20.0, 10)
    assert p["cautions"] == [] and p["reason"] is None


def test_not_calculated_when_meaningless():
    cases = [
        (_est(-100, 200), "이번 회계연도 적자 전망"),
        (_est(0, 200), "이번 회계연도 적자 전망"),
        (_est(100, -5), "다음 회계연도 적자 전망"),
        (_est(1000, 900), "이익 감소 전망"),
        (_est(1000, 1005), "이익 성장 거의 없음"),
    ]
    for est, reason in cases:
        p = vs.calculate_peg(24000, est, "통신")
        assert p["peg"] is None and p["reason"] == reason


def test_missing_inputs():
    for price, est in [(None, _est()), (0, _est()), (24000, {}), (24000, None),
                       (24000, _est(this=float("nan"))), (24000, _est(nxt=None))]:
        p = vs.calculate_peg(price, est, "통신")
        assert p["peg"] is None and p["reason"] == "이익 전망 자료 없음"


def test_cautions():
    assert "경기 민감" in vs.calculate_peg(24000, _est(), "IT/반도체")["cautions"]
    assert "전망 증권사 적음" in vs.calculate_peg(24000, _est(n=2), "통신")["cautions"]
    assert "전망 증권사 적음" in vs.calculate_peg(24000, _est(n=None), "통신")["cautions"]
    assert "이익 급증" in vs.calculate_peg(24000, _est(1000, 1600), "통신")["cautions"]


def test_cyclical_sectors_exist_in_universe():
    # 업종 이름이 바뀌면 경고가 조용히 사라지므로 실제 목록과 맞춰 둔다
    assert vs.CYCLICAL_SECTORS <= {s["sector"] for s in vs.TARGET_STOCKS}


class _Stock:
    def __init__(self, df=None, err=None):
        self._df, self._err = df, err

    @property
    def earnings_estimate(self):
        if self._err:
            raise self._err
        return self._df


def test_fetch_estimates():
    df = pd.DataFrame({"avg": [1.0, 1000.0, 1200.0], "numberOfAnalysts": [3, 2, 7]},
                      index=["0q", "0y", "+1y"])
    assert vs.fetch_eps_estimates(_Stock(df)) == {"eps_this": 1000.0, "eps_next": 1200.0, "analysts": 2}


def test_fetch_estimates_failure_is_empty():
    assert vs.fetch_eps_estimates(_Stock(err=RuntimeError("x"))) == {}
    assert vs.fetch_eps_estimates(_Stock(pd.DataFrame())) == {}
    assert vs.fetch_eps_estimates(_Stock(None)) == {}


def test_peg_does_not_change_score():
    base = {"trailing_pe": 10, "price_to_book": 1, "roe": 0.1}
    assert (vs.calculate_value_score(dict(base))
            == vs.calculate_value_score(dict(base, eps_estimates=_est())))
