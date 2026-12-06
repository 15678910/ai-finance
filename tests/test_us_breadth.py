"""us_breadth.py — 구성종목·이름 파싱, 분석(게이트·지수 맥락·모멘텀), 차트 페이로드(소수 2자리), 미너비니 --market us 스위치."""

import os
import sys
import json
from datetime import datetime, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

UB = pytest.importorskip("us_breadth")


def _hist(start, days, trend, last_date="2026-12-05", vol=1e6):
    base = datetime.strptime(last_date, "%Y-%m-%d") - timedelta(days=days - 1)
    dates = [(base + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(days)]
    closes, p = [], start
    for _ in range(days):
        closes.append(round(p, 4)); p *= trend
    return {"dates": dates, "close": closes, "open": [c * 0.995 for c in closes], "high": [c * 1.01 for c in closes], "low": [c * 0.99 for c in closes], "volume": [vol] * days}


def test_parse_names_and_universe():
    csv = "Symbol,Name,Sector\nAAPL,Apple Inc.,Information Technology\nBRK.B,Berkshire Hathaway,Financials\n"
    names = UB.parse_sp500_names(csv)
    assert names["BRK-B"]["name"] == "Berkshire Hathaway" and names["AAPL"]["sector"] == "Information Technology"
    u = UB.build_universe({"sp500": ["AAPL", "BRK-B"], "ndx": ["AAPL", "NVDA"]}, names)
    assert [x["code"] for x in u] == ["AAPL", "BRK-B", "NVDA"] and u[0]["market"] == "S&P500·NASDAQ100" and u[2]["market"] == "NASDAQ100" and u[2]["name"] == "NVDA"


def test_analyze_gate_index_and_momentum():
    universe = [{"code": f"T{i}", "name": f"Tick {i}", "market": "S&P500" if i % 2 else "NASDAQ100", "sector": "Tech"} for i in range(40)]
    hist = {f"T{i}": _hist(100, 300, 1.002 if i % 4 else 0.998) for i in range(40)}
    hist["T1"]["dates"][-1] = "2026-12-04"                                # 하루 지연 종목 → 상승/하락 집계 제외
    index_hist = {"^GSPC": _hist(6000, 300, 0.999), "SPY": _hist(600, 300, 0.999, vol=5e7), "^NDX": _hist(20000, 300, 1.001), "QQQ": _hist(500, 300, 1.001, vol=4e7)}
    out = UB.analyze(universe, hist, index_hist)
    assert out["as_of"] == "2026-12-05" and out["universe"]["fetched"] == 40 and out["counts"]["stale"] == 1
    assert out["breadth"]["pct_above_200"] == 75.0 and out["gate"]["open"] is True and out["score"] is not None
    assert set(out["by_market"]) == {"S&P500", "NASDAQ100"} and out["index"]["SPX"]["bounce_major"] is not None and out["index"]["SPX"]["volume_proxy"] == "SPY"
    assert out["index"]["NDX"]["above_200dma"] is True and out["index"]["SPX"]["above_200dma"] is False
    mom = out["momentum"]
    assert mom and all(r["streak"] >= 3 and r["d20"] > 0 for r in mom) and mom[0]["rs_spx30"] is not None
    assert out["stocks"][0]["mcap_b"] is None and out["stocks"][0]["close"] > 0


def test_chart_payload_keeps_cents():
    hist = {"AAPL": _hist(123.456, 300, 1.001)}
    ch = UB.build_chart_payload(hist, ["AAPL", "MISSING"])
    assert list(ch) == ["AAPL"] and len(ch["AAPL"]["c"]) == 60 and len(ch["AAPL"]["cpre"]) == 200
    assert ch["AAPL"]["c"][0] == round(hist["AAPL"]["close"][240], 2) and isinstance(ch["AAPL"]["c"][0], float)


def test_minervini_us_switch(monkeypatch, tmp_path):
    MV = pytest.importorskip("minervini_screener")
    import importlib
    MV = importlib.reload(MV)
    assert MV.PRICE_DEC == 0 and MV.OUTPUT_FILE.endswith("minervini.json")
    MV.use_market("us")
    assert MV.PRICE_DEC == 2 and MV.OUTPUT_FILE.endswith("minervini_us.json") and MV.CHART_FILE.endswith("us_stock_charts.json") and MV.MARKET_LABEL == "미국"
    hist = _hist(50.0, 300, 1.001)
    d = {"d": hist["dates"][-60:], "o": hist["open"][-60:], "h": hist["high"][-60:], "l": hist["low"][-60:], "c": hist["close"][-60:], "v": [1_000_000] * 60, "cpre": hist["close"][-260:-60]}
    r = MV.vcp_analyze(d)
    assert r["stop"] is None or isinstance(r["stop"], float)                   # 달러 가격은 센트 유지
    importlib.reload(MV)                                                      # 다른 테스트를 위해 한국 설정으로 복구
    assert MV.PRICE_DEC == 0
