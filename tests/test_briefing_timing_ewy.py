"""브리핑 생성 시각 조건(morning_report) + EWY 분배락 보정(ewy_quote) + 시초가 예측의 EWY 반영."""

import json
import os
import sys
from datetime import datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

import ewy_quote as EQ
import morning_report as MR


def K(*a):
    return datetime(*a, tzinfo=MR.KST)


# ── 브리핑 ──
def test_us_close_follows_dst():
    assert MR.us_close_kst(K(2026, 12, 16, 0, 3)) == K(2026, 12, 16, 6, 0)
    assert MR.us_close_kst(K(2026, 7, 16, 7, 0)) == K(2026, 7, 16, 5, 0)


def test_wait_reason():
    fresh, intraday = K(2026, 12, 16, 6, 35), K(2026, 12, 15, 23, 35)
    assert "마감 전" in MR.wait_reason(K(2026, 12, 16, 0, 3), intraday)        # 실제로 있었던 일
    assert MR.wait_reason(K(2026, 12, 16, 6, 5), fresh)                        # 겨울 06:05 는 이르다
    assert MR.wait_reason(K(2026, 7, 16, 5, 40), K(2026, 7, 16, 5, 35)) is None
    assert MR.wait_reason(K(2026, 12, 16, 7, 5), fresh) is None
    assert "해외 자료" in MR.wait_reason(K(2026, 12, 16, 7, 5), intraday)
    assert MR.wait_reason(K(2026, 12, 16, 8, 5), intraday) is None             # 마감 시한 뒤엔 만든다
    assert MR.wait_reason(K(2026, 12, 16, 8, 5), None) is None


def test_main_skips_before_us_close(monkeypatch, tmp_path, capsys):
    class FakeDT(datetime):
        @classmethod
        def now(cls, tz=None):
            return K(2026, 12, 16, 0, 3)
    monkeypatch.setattr(MR, "DOCS", str(tmp_path))
    monkeypatch.setattr(MR, "datetime", FakeDT)
    monkeypatch.setattr(sys, "argv", ["morning_report.py"])
    (tmp_path / "morning_report.json").write_text(json.dumps({"date": "2026-12-15"}), encoding="utf-8")
    assert MR.main() == 0
    assert "[SKIP] 미국장 마감 전" in capsys.readouterr().out
    assert json.loads((tmp_path / "morning_report.json").read_text(encoding="utf-8")) == {"date": "2026-12-15"}


def test_ewy_tag():
    t = MR.ewy_tag({"ex_dividend": "confirmed", "distribution": 16.081677, "raw_change_pct": -14.45})
    assert "$16.08" in t and "-14.45%" in t
    u = MR.ewy_tag({"ex_dividend": "unconfirmed", "flkr_change_pct": -2.86})
    assert "미확인" in u and "-2.86%" in u and MR.ewy_tag({}) == ""


# ── EWY 분배락 (2026-12-15 실제 값) ──
EWY = {"date": "2026-12-15", "close": 119.32, "prev": 139.47, "dist": 0.0}
FLKR = {"date": "2026-12-15", "close": 45.21, "prev": 46.54, "dist": 0.0}
HTML = ("<tr><td>Dec 15, 2026</td><td>Dec 15, 2026</td><td>Dec 18, 2026</td><td>$16.081677</td><td>$5.98</td></tr>"
        "<tr><td>Dec 16, 2025</td><td>Dec 16, 2025</td><td>Dec 19, 2025</td><td>$2.037071</td></tr>")


def boom():
    raise OSError("net")


def test_parse_distribution():
    assert EQ.parse_distribution(HTML, "2026-12-15") == 16.081677
    assert EQ.parse_distribution(HTML, "2026-12-14") is None and EQ.parse_distribution("", "2026-12-15") is None


def test_confirmed_from_ishares():
    r = EQ.ewy_change(EWY, FLKR, get_html=lambda: HTML)
    assert r["ex_dividend"] == "confirmed" and round(r["change_pct"], 2) == -2.92 and round(r["raw_change_pct"], 2) == -14.45


def test_yahoo_dividend_needs_no_web():
    r = EQ.ewy_change({**EWY, "dist": 16.081677}, FLKR, get_html=boom)
    assert r["ex_dividend"] == "confirmed" and round(r["change_pct"], 2) == -2.92


@pytest.mark.parametrize("get", [boom, lambda: "", lambda: HTML.replace("16.081677", "1.608167")])
def test_unconfirmed_keeps_raw_value(get):
    r = EQ.ewy_change(EWY, FLKR, get_html=get, log=lambda *a: None)
    assert r["ex_dividend"] == "unconfirmed" and round(r["change_pct"], 2) == -14.45 and round(r["flkr_change_pct"], 2) == -2.86


def test_real_crash_is_not_masked():
    """한국 시장 전체가 급락하면 FLKR 도 같이 빠진다 — 보정하지 않는다."""
    r = EQ.ewy_change(EWY, {**FLKR, "close": 40.0}, get_html=boom)
    assert r["ex_dividend"] is None and round(r["change_pct"], 2) == -14.45


def test_no_reference_or_other_day_uses_raw():
    for f in (None, {**FLKR, "date": "2026-12-14"}):
        assert EQ.ewy_change(EWY, f, get_html=boom)["ex_dividend"] is None
    assert EQ.ewy_change(None, FLKR) is None


def test_last_session():
    pd = pytest.importorskip("pandas")
    ix = pd.to_datetime(["2026-12-11", "2026-12-14", "2026-12-15"])
    h = pd.DataFrame({"Close": [142.39, 139.47, 119.32], "Dividends": [0, 0, 16.08]}, index=ix)
    assert EQ.last_session(h) == {"date": "2026-12-15", "close": 119.32, "prev": 139.47, "dist": 16.08}
    assert EQ.last_session(h[:1]) is None and EQ.last_session(None) is None


def test_prediction_uses_ewy(monkeypatch):
    pd = pytest.importorskip("pandas")
    OM = pytest.importorskip("overseas_market_monitor")
    ix = pd.to_datetime(["2026-12-14", "2026-12-15"])
    px = {"EWY": [139.47, 119.32], "FLKR": [46.54, 45.21]}

    class T:
        fast_info = type("F", (), {"last_price": 119.32, "previous_close": 141.04})()

        def __init__(self, t):
            self.t = t

        def history(self, period, auto_adjust=True):
            if period == "1y":
                raise RuntimeError("skip")
            return pd.DataFrame({"Close": px[self.t], "Dividends": [0, 0]}, index=ix)
    monkeypatch.setattr(OM.yf, "Ticker", T)
    monkeypatch.setitem(OM.ewy_change.__globals__, "fetch_ishares_html", boom)
    monkeypatch.setattr(OM, "ewy_change", lambda a, b: EQ.ewy_change(a, b, get_html=lambda: HTML))
    ewy = OM.fetch_market_data({"ticker": "EWY", "name": "iShares MSCI 한국 ETF", "is_korea_proxy": True})
    assert (ewy["change_pct"], ewy["previous"], ewy["ex_dividend"]) == (-2.92, 139.47, "confirmed")
    comp, e, f = OM.kospi_open_signal([ewy, {"is_futures": True, "change_pct": -2.0}])
    assert OM.kospi_open_signal([{**ewy, "ex_dividend": "unconfirmed"}, {"is_futures": True, "change_pct": -2.0}]) == (-2.0, None, -2.0)
    assert e == -2.92 and f == -2.0 and round(comp, 3) == round(0.2 * -2.92 + 0.8 * -2.0, 3)
