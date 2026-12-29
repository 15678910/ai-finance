import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import telegram_detail as td

SECTORS = {"IT": {"name": "IT/반도체", "tickers": {"005930": "삼성전자", "AAPL": "애플", "X": "없음"}}}
DATA = {
    "generated_at": "2026-12-10 09:45:36",
    "ai_commentary": {"market_overview": "방어적", "sector_picks": [{"sector": "금융", "signal": "긍정"}],
                      "risk_assessment": [{"type": "지정학", "severity": "중간", "description": "주의"}],
                      "action_items": [{"priority": "높음", "action": "축소", "detail": "검토"}]},
    "geopolitical": {"risk_score": 49.9, "risk_level": "주의", "categories": [{"category": "전쟁", "score": 39.0}]},
    "sectors": [{"stocks": [{"ticker": "005930", "price": 188600.0, "change_pct": 3.4, "regime": "상승"},
                            {"ticker": "AAPL", "price": 352.27, "change_pct": -0.5}]}],
    "portfolios": {"sectors": [{"name": "IT_반도체", "sharpe_ratio": 1.14, "allocations": {
        "stable": {"weights": {"Samsung ": "26%", "Apple In": "70%", "X": "4%"}}}}]},
}


def test_all_sections_present():
    text = "\n".join(td.build_messages(DATA, SECTORS, prev_geo=48.7))
    for want in ("방어적", "섹터 긍정: 금융", "권고(높음)", "49.9/100 [주의] (직전 48.7, +1.2)",
                 "삼성전자 188,600원 (+3.40%)", "애플 $352.27 (-0.50%)", "없음 주가 없음", "삼성전자 26%"):
        assert want in text


def test_missing_data_does_not_crash():
    assert td.build_messages({}, SECTORS)
    assert "직전 값 없음" in "\n".join(td.build_messages(DATA, SECTORS))


def test_stale_data_detected():
    assert td.is_current(DATA, "20261210")
    assert not td.is_current(DATA, "20261211")
    assert not td.is_current({}, "20261210")


def test_split_respects_limit_and_keeps_text():
    text = "\n".join(f"줄{i}" * 5 for i in range(500)) + "\n" + "x" * 9000
    parts = td.split_text(text)
    assert all(len(p) <= td.LIMIT for p in parts)
    assert "".join(parts).replace("\n", "") == text.replace("\n", "")


def test_substituted_regime_is_marked():
    data = {"sectors": [{"stocks": [{"ticker": "AAPL", "price": 1, "regime": "약한상승", "regime_basis": "price"}]}]}
    text = "\n".join(td.build_messages(data, SECTORS))
    assert "약한상승*" in text and "레짐 분석에 실패해" in text
    assert "레짐 분석에 실패해" not in "\n".join(td.build_messages(DATA, SECTORS))


def test_portfolio_metrics_match_recommended_weights():
    # 2026-12-29: 동일 비중 샤프(0.74) 옆에 안정형 비중(샤프 0.88)을 붙여 기준이 엇갈렸다
    data = {"portfolios": {"sectors": [{"name": "IT_반도체", "sharpe_ratio": 0.74, "annual_return": "50.1%",
            "max_drawdown": "-68.4%", "allocations": {"stable": {
                "weights": {"a": "52%", "b": "4%", "c": "44%"}, "sharpe": 0.88, "return": "56.6%", "volatility": "60.6%"}}}]}}
    text = "\n".join(td.build_messages(data, SECTORS))
    assert "안정형: 샤프 0.88, 연 56.6%, 변동성 60.6%" in text
    assert "(동일 비중이면 샤프 0.74, 연 50.1%, 최대낙폭 -68.4%)" in text
