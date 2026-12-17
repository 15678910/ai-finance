"""market_top: 주도주 낙폭 괴리 · 월간 연속 하락 계산 시험."""
from datetime import date

import pandas as pd
import pytest

from market_top_calc import (
    divergence,
    drawdown_pct,
    losing_streak,
    monthly_returns,
    streak_episodes,
)


def test_drawdown_pct_from_252d_high():
    assert drawdown_pct(pd.Series([100, 120, 90])) == pytest.approx(-25.0)


def test_drawdown_pct_uses_window_only():
    s = pd.Series([200] + [100] * 252 + [90])
    assert drawdown_pct(s) == pytest.approx(-10.0)


def test_drawdown_pct_none_when_too_short():
    assert drawdown_pct(pd.Series([100])) is None
    assert drawdown_pct(None) is None


def test_divergence_flag_on():
    r = divergence(-5.0, {"NVDA": -40, "MSFT": -20, "GOOGL": -20, "AMZN": -20})
    assert r["basket_n"] == 4
    assert r["basket_dd"] == pytest.approx(-25.0)
    assert r["gap_pp"] == pytest.approx(-20.0)
    assert r["divergence_on"] is True


def test_divergence_off_when_index_deep():
    r = divergence(-12.0, {k: -40 for k in "ABCD"})
    assert r["divergence_on"] is False


def test_divergence_off_when_gap_small():
    r = divergence(-5.0, {k: -15 for k in "ABCD"})
    assert r["divergence_on"] is False


def test_divergence_withheld_under_4_members():
    r = divergence(-5.0, {"NVDA": -40, "MSFT": -20, "GOOGL": -20, "AMZN": None})
    assert r["basket_n"] == 3
    assert r["divergence_on"] is None and r["gap_pp"] is None and r["basket_dd"] is None


def test_monthly_returns_excludes_current_month():
    idx = pd.to_datetime(["2026-10-30", "2026-11-28", "2026-12-01", "2026-12-02"])
    m = monthly_returns(pd.Series([100, 90, 95, 80], index=idx), date(2026, 12, 2))
    assert list(m.index.astype(str)) == ["2026-11"]
    assert m.iloc[0] == pytest.approx(-10.0)


def test_losing_streak_counts_tail():
    assert losing_streak(pd.Series([1, -1, -2, -3])) == 3
    assert losing_streak(pd.Series([-1, 2])) == 0
    assert losing_streak(pd.Series([], dtype=float)) == 0


def _closes():
    idx = pd.period_range("2020-01", periods=12, freq="M")
    return pd.Series([100, 95, 90, 85, 90, 95, 100, 105, 110, 115, 110, 105], index=idx, dtype=float)


def test_episodes_forward_returns_and_missing_future():
    close = _closes()
    monthly = (close.pct_change() * 100).dropna()
    ep = streak_episodes(monthly, 2, close)
    assert ep["min_len"] == 2
    assert [(c["start"], c["end"], c["length"]) for c in ep["cases"]] == [
        ("2020-02", "2020-04", 3), ("2020-11", "2020-12", 2)]
    first, last = ep["cases"]
    assert first["fwd_3m"] == pytest.approx(95 / 90 * 100 - 100)
    assert first["fwd_6m"] == pytest.approx(110 / 90 * 100 - 100)
    assert first["fwd_12m"] is None
    assert last["fwd_3m"] is None
    s = ep["summary"]
    assert s["n"] == 2
    assert s["fwd_3m"]["median"] == pytest.approx(95 / 90 * 100 - 100)
    assert s["fwd_3m"]["pos_ratio"] == pytest.approx(1.0)
    assert s["fwd_12m"] == {"median": None, "pos_ratio": None}


def test_episodes_skip_short_runs():
    close = _closes()
    monthly = (close.pct_change() * 100).dropna()
    assert streak_episodes(monthly, 3, close)["summary"]["n"] == 1
