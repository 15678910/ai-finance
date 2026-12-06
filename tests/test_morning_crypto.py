"""morning_report.crypto_section — 암호화폐 블록 (bitcoin_standard · fear_greed · market_cap_tracker 조합)."""

import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

MR = pytest.importorskip("morning_report")


def test_crypto_section_full():
    bs = {"btc": {"current": 43272.38, "change_1d": -4.6, "change_1w": -27.32, "change_1m": -32.52, "ma200": 70858.73, "above_ma200": False},
          "dominance": {"btc_dominance_pct": 53.08, "eth_dominance_pct": 9.84, "total_market_cap_billion": 1635.44},
          "stablecoins": {"tether": {"market_cap_billion": 172.52, "change_24h_pct": 0.05}, "usd-coin": {"market_cap_billion": 68.78}},
          "etf_flow": {"level": "🟢 약함", "signals": ["IBIT 1주 -18.6% (자금 이탈)"]}, "alerts": ["BTC 200일선 이탈"]}
    fg = {"crypto": {"value": 9, "rating": "Extreme Fear", "yesterday": 6, "week": 10}}
    mct = {"cards": [{"key": "crypto", "value_krw_t": 2195.42, "value_usd_t": 1.6598, "chg_1d_pct": -10.87}]}
    s = MR.crypto_section(bs, fg, mct)
    assert s.startswith("₿ 암호화폐")
    assert "BTC $43,272 1일 -4.60% · 1주 -27.32% · 1개월 -32.52% · 200일선(70,859) 아래" in s
    assert "전체 시총 2,195조원 ($1.66T) 1일 -10.87%" in s
    assert "BTC 도미넌스 53.1% · ETH 9.8%" in s and "USDT+USDC $241B" in s
    assert "현물 ETF 🟢 약함: IBIT 1주 -18.6%" in s and "공포탐욕 9 (Extreme Fear) · 어제 6 · 1주 전 10" in s
    assert "⚠️ BTC 200일선 이탈" in s
    s2 = MR.crypto_section(bs, fg, mct, {"breadth": {"pct_above_50": 14.9, "pct_above_200": 19.4}, "gate": {"open": False}, "score": 12.8, "grade": "극약세"})
    assert "시장폭 게이트 차단 12.8점 (극약세) · 상위 100 중 50일선 위 14.9% · 200일선 위 19.4%" in s2


def test_crypto_section_partial_and_empty():
    assert MR.crypto_section({}, {}, {}) == ""
    s = MR.crypto_section({"dominance": {"total_market_cap_billion": 1635.44}}, {}, {})   # 시총 카드 없으면 도미넌스 파일의 시총
    assert "전체 시총 $1.64T" in s and "BTC $" not in s


def test_us_section():
    ub = {"as_of": "2026-12-05", "score": 52.3, "grade": "중립", "gate": {"open": True},
          "breadth": {"pct_above_20": 60.1, "pct_above_50": 48.2, "pct_above_200": 55.0, "new_highs": 12, "new_lows": 4, "advancers": 300, "decliners": 210},
          "index": {"SPX": {"close": 6012.3, "change_pct": 0.42, "drawdown_from_high_pct": -3.1, "rebound_from_low_pct": 5.2, "distribution_days_25": 3, "bounce_major": {"retrace_pct": 61.0, "levels": {"r33": 1}}}},
          "momentum": [{"code": "NVDA", "streak": 5}, {"code": "AAPL", "streak": 3}]}
    mu = {"counts": {"template_pass": 40, "setups": 6, "breakouts": 1}, "setups": [{"name": "NVIDIA", "code": "NVDA", "vcp": {"score": 85}}]}
    s = MR.us_section(ub, mu)
    assert s.startswith("🇺🇸 미국 시장폭 게이트 (기준 2026-12-05)") and "게이트 열림 52.3점 (중립)" in s
    assert "S&P 500 6,012 (+0.42%)" in s and "큰 파동 61.0% 회복 · 분배일 3/25" in s and "NVDA +5일" in s and "NVIDIA VCP 85" in s
    assert MR.us_section({}, {}) == ""
