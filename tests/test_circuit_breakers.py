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
    def _run(prices, tickers):
        sent, asked = [], []

        class Ticker:
            def __init__(self, symbol):
                self.symbol = symbol
                asked.append(symbol)

            def history(self, period=None):
                value = prices.get(self.symbol, [])
                if isinstance(value, Exception):
                    raise value
                return pd.DataFrame({"Close": value})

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
