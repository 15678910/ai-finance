"""generate_dashboard_data — 분석 파일이 없는 재생성에서 분석 값 보존.

2027-01-01 실측: 00:16에 올린 포트폴리오 7개가 00:38 sao-aggregator 재생성에서 0개가 됐다.
Actions 러너에는 output/daily/가 없어 빈 값이 저장되고, 레짐은 기술적 대체값으로,
분석 기준 시각은 현재 시각으로 바뀌었다.

실행: python -m pytest tests/test_dashboard_carry_over.py -v
"""
import json
import os
import socket
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

G = pytest.importorskip("generate_dashboard_data")

OLD = {
    "date": "2026-12-31",
    "generated_at": "2026-12-31 20:12:55",
    "macro": {"cycle": "정점기", "rate": "인상기"},
    "geopolitical": {
        "risk_score": 42.2, "risk_level": "주의", "summary": "요약",
        "categories": [{"category": "전쟁/군사충돌", "score": 48.0}],
        "safe_haven_assets": [{"name": "금(Gold)"}],
        "top_news": [{"title": "old"}],
    },
    "portfolios": {
        "sectors": [{"name": "방산", "sharpe_ratio": 0.73, "annual_return": "49.4%"}],
        "best_sector": {"name": "방산", "sharpe_ratio": 0.73},
        "worst_sector": {"name": "방산", "sharpe_ratio": 0.73},
    },
    "sectors": [{"name": "전기전자/반도체", "stocks": [
        {"name": "삼성전자", "ticker": "005930", "regime": "강한상승",
         "sentiment_label": "공포", "sentiment_score": "-30.2"}]}],
}


@pytest.fixture
def regenerate(tmp_path, monkeypatch):
    """분석 폴더가 없는 러너처럼 generate()를 돌리고 저장된 JSON을 돌려준다 (외부 통신 차단)."""
    monkeypatch.setitem(sys.modules, "yfinance", None)

    def blocked(*a, **k):
        raise OSError("시험 중 외부 통신 차단")
    monkeypatch.setattr(socket, "getaddrinfo", blocked)
    out = tmp_path / "docs" / "data.json"
    out.parent.mkdir()

    def run(old):
        out.write_text(json.dumps(old, ensure_ascii=False), encoding="utf-8")
        assert G.generate("20270101", str(tmp_path / "missing"), str(out))
        return json.loads(out.read_text(encoding="utf-8"))
    return run


def test_portfolios_survive_regeneration_without_analysis(regenerate):
    assert regenerate(OLD)["portfolios"] == OLD["portfolios"]


def test_geopolitical_details_survive_regeneration_without_analysis(regenerate):
    geo = regenerate(OLD)["geopolitical"]
    assert geo["categories"] == OLD["geopolitical"]["categories"]
    assert geo["safe_haven_assets"] == OLD["geopolitical"]["safe_haven_assets"]


def test_analysis_time_is_not_replaced_by_regeneration_time(regenerate):
    new = regenerate(OLD)
    assert new["analysis_basis_at"] == new["generated_at"] == OLD["generated_at"]
    assert new["date"] == OLD["date"]
    assert new["data_refreshed_at"] > OLD["generated_at"]


def test_regeneration_without_previous_data_still_works(regenerate):
    new = regenerate({})
    assert new["portfolios"]["sectors"] == []
    assert new["generated_at"]


def _sectors(regime, ticker="005930"):
    return [{"name": "s", "stocks": [{"ticker": ticker, "price": 2, "regime": regime,
                                      "sentiment_label": "약세", "sentiment_score": "-8.9"}]}]


def test_analyzed_stock_keeps_regime_and_sentiment_but_new_price():
    sectors = _sectors("하락")
    G._carry_over_stocks(sectors, OLD["sectors"], {"005930"})
    assert sectors[0]["stocks"][0] == {"ticker": "005930", "price": 2, "regime": "강한상승",
                                       "sentiment_label": "공포", "sentiment_score": "-30.2"}


def test_stock_outside_analysis_keeps_fresh_technical_regime():
    sectors = _sectors("하락")
    G._carry_over_stocks(sectors, OLD["sectors"], set())
    assert sectors[0]["stocks"][0]["regime"] == "하락"


def test_missing_old_regime_does_not_erase_fresh_one():
    sectors = _sectors("하락")
    G._carry_over_stocks(sectors, _sectors("N/A"), {"005930"})
    assert sectors[0]["stocks"][0]["regime"] == "하락"


def test_substitute_mark_does_not_stick_to_a_kept_analysis_regime():
    sectors = _sectors("횡보")
    sectors[0]["stocks"][0]["regime_basis"] = "price"
    G._carry_over_stocks(sectors, OLD["sectors"], {"005930"})
    st = sectors[0]["stocks"][0]
    assert st["regime"] == "강한상승" and "regime_basis" not in st


def test_substitute_mark_moves_with_a_kept_substitute_regime():
    old = _sectors("횡보")
    old[0]["stocks"][0]["regime_basis"] = "price"
    sectors = _sectors("강한상승")
    G._carry_over_stocks(sectors, old, {"005930"})
    st = sectors[0]["stocks"][0]
    assert st["regime"] == "횡보" and st["regime_basis"] == "price"


def test_macro_lists_and_fomc_survive_regeneration_without_analysis(regenerate):
    detail = {"asset_outlook": [{"asset": "미국 달러", "outlook": "긍정", "strategy": "비중 유지"}],
              "key_signals": [{"signal": "장단기금리차 축소"}],
              "fomc": {"target_upper": 4.25}}
    new = regenerate({**OLD, "macro_detail": detail})
    assert {k: new["macro_detail"][k] for k in detail} == detail
    assert "미국 달러" in [o["asset"] for o in new["insights"]["best_opportunities"]]


def test_analyzed_stock_keeps_52w_range():
    old = _sectors("강한상승")
    old[0]["stocks"][0].update(high_52w=200, low_52w=100)
    sectors = _sectors("하락")
    G._carry_over_stocks(sectors, old, {"005930"})
    assert (sectors[0]["stocks"][0]["high_52w"], sectors[0]["stocks"][0]["low_52w"]) == (200, 100)


def test_generate_keeps_analyzed_regime_while_refreshing_price(regenerate, monkeypatch):
    """시세 조회가 되는 러너: 분석 종목은 레짐 유지·가격 갱신, 그 밖의 종목은 새로 계산."""
    import types
    import pandas as pd

    class Ticker:
        def __init__(self, symbol):
            self.fast_info = types.SimpleNamespace(
                last_price=50.0, previous_close=51.0, market_cap=1e12, year_high=120.0, year_low=40.0)
            self.info = {"currentPrice": 50.0, "regularMarketPrice": 50.0,
                         "previousClose": 51.0, "marketCap": 1e12}

        def history(self, *a, **k):
            closes = [110.0 - i for i in range(61)]  # 꾸준한 하락
            return pd.DataFrame({"Close": closes, "Volume": [1] * 61},
                                index=pd.date_range("2026-10-01", periods=61))

    monkeypatch.setitem(sys.modules, "yfinance", types.SimpleNamespace(Ticker=Ticker))
    stocks = {s["ticker"]: s for sec in regenerate(OLD)["sectors"] for s in sec["stocks"]}
    assert stocks["005930"]["regime"] == "강한상승"
    assert stocks["005930"]["price"] == 50.0
    assert "하락" in stocks["005380"]["regime"]  # 현대차: 분석 대상 아님
