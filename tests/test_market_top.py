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


# ── Task 2: 수집기 · 알림 ─────────────────────────────────────────────
import market_top_monitor as mtm


def _payload(months, div):
    return {
        "updated_at": "2026-12-17T06:00:00+09:00",
        "drawdown": {"index_dd": -9.6, "nvda_dd": -38.0, "basket_dd": -28.0,
                     "basket_n": 7, "gap_pp": -18.4, "divergence_on": div},
        "streak": {"months": months, "current_month_pct": -1.2, "last_closed": "2026-11"},
        "history": {"min_len": months or 3, "cases": [],
                    "summary": {"n": 6, "fwd_3m": {"median": 2.1, "pos_ratio": 0.67},
                                "fwd_6m": {"median": 5.0, "pos_ratio": 0.83},
                                "fwd_12m": {"median": 9.0, "pos_ratio": 0.83}}},
    }


def test_decide_alerts_first_run_silent():
    assert mtm.decide_alerts({}, _payload(4, True)) == []


def test_decide_alerts_transitions():
    assert mtm.decide_alerts({"months": 3, "divergence_on": False}, _payload(4, True)) == ["streak_up", "div_on"]
    assert mtm.decide_alerts({"months": 2, "divergence_on": True}, _payload(0, None)) == ["streak_end"]
    assert mtm.decide_alerts({"months": 4, "divergence_on": True}, _payload(4, False)) == ["div_off"]
    assert mtm.decide_alerts({"months": 4, "divergence_on": True}, _payload(4, True)) == []


def test_build_payload_none_without_index():
    assert mtm.build_payload(None, {}, date(2026, 12, 17)) is None


def test_build_payload_shape():
    days = pd.bdate_range("2024-01-01", "2026-12-16")
    idx = pd.Series(range(len(days), 0, -1), index=days, dtype=float)  # 계속 하락
    members = {t: idx * 2 for t in ["NVDA", "MSFT", "GOOGL", "AMZN"]}
    p = mtm.build_payload(idx, members, date(2026, 12, 17))
    assert p["streak"]["months"] >= 30 and p["streak"]["last_closed"] == "2026-11"
    assert p["drawdown"]["basket_n"] == 4 and p["drawdown"]["nvda_dd"] is not None
    assert p["history"]["min_len"] == p["streak"]["months"]
    assert len(p["history"]["cases"]) <= 10


def test_main_keeps_files_when_index_missing(monkeypatch, tmp_path):
    out = tmp_path / "market_top.json"
    monkeypatch.setattr(mtm, "OUTPUT_FILE", str(out))
    monkeypatch.setattr(mtm, "STATE_DIR", str(tmp_path))
    monkeypatch.setattr(mtm, "fetch_history", lambda *a, **k: None)
    monkeypatch.setattr(mtm, "send_message", lambda *a, **k: pytest.fail("sent"))
    assert mtm.main() == 1
    assert not out.exists() and not (tmp_path / "market_top_state.json").exists()


def test_main_corrupt_state_treated_as_first_run(monkeypatch, tmp_path):
    (tmp_path / "market_top_state.json").write_text("{broken", encoding="utf-8")
    monkeypatch.setattr(mtm, "OUTPUT_FILE", str(tmp_path / "market_top.json"))
    monkeypatch.setattr(mtm, "STATE_DIR", str(tmp_path))
    monkeypatch.setattr(mtm, "build_payload", lambda *a, **k: _payload(4, True))
    monkeypatch.setattr(mtm, "fetch_history", lambda *a, **k: pd.Series([1.0, 2.0]))
    monkeypatch.setattr(mtm, "send_message", lambda *a, **k: pytest.fail("sent"))
    assert mtm.main() == 0
    assert (tmp_path / "market_top.json").exists()


def test_format_alert_mentions_reference_only():
    msg = mtm.format_alert(["streak_up", "div_on"], _payload(4, True))
    assert "참고 지표" in msg and "4개월" in msg and "github.io/ai-finance" in msg


def test_build_payload_history_starts_1950():
    days = pd.bdate_range("1945-01-01", "1952-12-31")
    idx = pd.Series(range(len(days), 0, -1), index=days, dtype=float)
    p = mtm.build_payload(idx, {}, date(1953, 1, 5))
    assert all(c["start"] >= "1950-01" for c in p["history"]["cases"])


# ── Final review fixes ───────────────────────────────────────────────
from datetime import datetime, timezone


def test_market_today_uses_new_york_date():
    # UTC 12-01 03:00 = KST 12-01 12:00 이지만 NY는 아직 11-30 22:00
    assert mtm.market_today(datetime(2026, 12, 1, 15, 0, tzinfo=timezone.utc)) == date(2026, 12, 1)
    assert mtm.market_today(datetime(2026, 12, 1, 3, 0, tzinfo=timezone.utc)) == date(2026, 11, 30)


def test_next_state_keeps_divergence_when_withheld():
    st = mtm.next_state({"months": 3, "divergence_on": True}, _payload(3, None), [], True)
    assert st == {"months": 3, "divergence_on": True}
    # 보류 다음 날 꺼지면 div_off가 나간다
    assert mtm.decide_alerts(st, _payload(3, False)) == ["div_off"]


def test_next_state_unchanged_when_send_failed():
    prev = {"months": 3, "divergence_on": False}
    assert mtm.next_state(prev, _payload(4, True), ["streak_up", "div_on"], False) == prev


def test_next_state_first_run_records_payload():
    assert mtm.next_state({}, _payload(2, False), [], True) == {"months": 2, "divergence_on": False}
