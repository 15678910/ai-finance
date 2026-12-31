"""회로 차단기(급락 알림) 시험 — 실제 시세 조회·전송 없음."""
import os
import sys
import types

import pandas as pd
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import daily_sector_analysis as dsa


@pytest.fixture
def run(monkeypatch):
    """run(prices, tickers) → (전송된 메시지 목록, 조회한 심볼 목록)"""
    def _run(prices, tickers, quotes=None):
        sent, asked = [], []

        class Ticker:
            def __init__(self, symbol):
                self.symbol = symbol
                asked.append(symbol)
                self.info = (quotes or {}).get(symbol, {})

            def history(self, period=None):
                value = prices.get(self.symbol, [])
                if isinstance(value, Exception):
                    raise value
                return value if isinstance(value, pd.DataFrame) else pd.DataFrame({"Close": value})

        monkeypatch.setitem(sys.modules, "yfinance", types.SimpleNamespace(Ticker=Ticker))
        monkeypatch.setattr(dsa, "_parse_env_file", lambda path: {
            "TELEGRAM_FINANCE_BOT_TOKEN": "t", "TELEGRAM_FINANCE_CHAT_ID": "c"})
        monkeypatch.setattr(dsa, "_telegram_send_message", lambda token, chat, text: sent.append(text))
        dsa._check_circuit_breakers({"S": {"name": "섹터", "tickers": tickers}}, "2026-12-24")
        return sent, asked
    return _run


def test_kospi_drop_is_alerted(run):
    # 2026-12-23 실제 종가: 접미사 없이 조회해 누락됐던 사례
    sent, _ = run({"006400.KS": [441000, 431500]}, {"006400": "삼성SDI"})
    assert len(sent) == 1
    assert "🟡 주의 삼성SDI (섹터): -2.2%" in sent[0]


@pytest.mark.parametrize("ks", [[], [100], RuntimeError("404")])
def test_kosdaq_fallback(run, ks):
    sent, asked = run({"247540.KS": ks, "247540.KQ": [100, 94]}, {"247540": "에코프로비엠"})
    assert asked == ["247540.KS", "247540.KQ"]
    assert "🔴 긴급 에코프로비엠" in sent[0]


def test_us_and_crypto_symbols_unchanged(run):
    sent, asked = run({"AAPL": [100, 96.5], "BTC-USD": [100, 101]},
                      {"AAPL": "애플", "BTC-USD": "비트코인"})
    assert asked == ["AAPL", "BTC-USD"]
    assert "🟠 경고 애플" in sent[0] and "비트코인" not in sent[0]


def test_missing_price_is_reported_not_hidden(run, capsys):
    sent, _ = run({"005930.KS": [100, 101]}, {"005930": "삼성전자", "000660": "SK하이닉스"})
    out = capsys.readouterr().out
    assert sent == []
    assert "시세 조회 실패 1종목: SK하이닉스" in out


def _bars(**closes):
    """_bars(d1225=1.0) → 날짜 색인이 있는 일봉"""
    return pd.DataFrame({"Close": list(closes.values())},
                        index=pd.to_datetime([f"2026-{k[1:3]}-{k[3:]}" for k in closes]))


def test_korean_nan_close_uses_quote(run):
    # 2026-12-29 00:15 실제 사례: 12-28 국내 종가가 NaN이라 16종목이 알림에서 빠졌다 (삼성전자 -2.72%)
    sent, _ = run({"005930.KS": _bars(d1223=180800, d1224=183700, d1228=float("nan"))}, {"005930": "삼성전자"},
                  {"005930.KS": {"regularMarketPrice": 178700, "regularMarketPreviousClose": 183700}})
    assert "🟡 주의 삼성전자 (섹터): -2.7%" in sent[0]


def test_crypto_missing_day_uses_quote(run):
    # 2026-12-27 실제 사례: 12-26 봉이 통째로 없었다. 이틀치 변동(-10%)을 하루치로 알리면 안 된다
    sent, _ = run({"BTC-USD": _bars(d1225=100, d1227=90)}, {"BTC-USD": "비트코인"},
                  {"BTC-USD": {"regularMarketPrice": 90, "regularMarketPreviousClose": 93}})
    assert "🟠 경고 비트코인 (섹터): -3.2%" in sent[0]


def test_crypto_consecutive_days_use_bars(run):
    sent, _ = run({"BTC-USD": _bars(d1227=100, d1228=94)}, {"BTC-USD": "비트코인"})
    assert "🔴 긴급 비트코인" in sent[0]


def test_unchecked_stocks_are_named_in_alert(run):
    sent, _ = run({"AAPL": [100, 90]}, {"AAPL": "애플", "000660": "SK하이닉스"})
    assert "점검하지 못한 종목: SK하이닉스" in sent[0]


def test_ticker_script_retries_once(monkeypatch):
    results = [{"success": False}, {"success": True}]
    monkeypatch.setattr(dsa, "run_script", lambda *a: results.pop(0))
    monkeypatch.setattr(dsa.time, "sleep", lambda s: None)
    assert dsa.run_ticker_script("x.py", [])["success"] and results == []


def test_failure_detail_falls_back_to_stdout():
    # 2026-12-24 애플 레짐 실패: 이유가 stdout에만 있어 errors.log에 남지 않았다
    r = {"stderr": "", "stdout": "수집 중\n[오류] 충분한 주가 데이터가 없습니다.\n"}
    assert "충분한 주가 데이터" in dsa.failure_detail(r)
