"""evening_report.py — 저녁 시장 보고 메시지 조립·중복 발송 방지 테스트."""

import os
import sys
import json
from datetime import datetime, timezone, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

ER = pytest.importorskip("evening_report")
KST = timezone(timedelta(hours=9))
NOW = datetime(2026, 12, 4, 18, 45, tzinfo=KST)

MB = {"as_of": "2026-12-04", "score": 40.9, "grade": "약세", "gate": {"open": True},
      "breadth": {"pct_above_20": 64.6, "pct_above_50": 35.9, "pct_above_200": 18.5, "new_highs": 8, "new_lows": 10, "advancers": 77, "decliners": 704},
      "by_market": {"KOSPI": {"pct_above_50": 29.5}, "KOSDAQ": {"pct_above_50": 42.3}},
      "index": {"KOSPI": {"close": 5241.55, "change_pct": -5.01, "drawdown_from_high_pct": -42.49, "rebound_from_low_pct": 11.58, "days_since_low": 7,
                          "distribution_days_25": 7, "ftd": {"date": "2026-12-03", "day_n": 6, "gain_pct": 3.17}, "above_50dma": False, "above_200dma": False,
                          "bounce_major": {"retrace_pct": 22.8, "close": 5241.55, "levels": {"r33": 5491.98, "r50": 5889.21, "r67": 6286.45}, "rebound_vol_ratio": 0.85},
                          "bounce": {"retrace_pct": 41.4, "levels": {"r33": 5135.82, "r50": 5354.97, "r67": 5574.13}, "rebound_vol_ratio": 0.88}}}}
FS = {"counts": {"buy": 281, "joint2": 40, "sell": 18},
      "buy": [{"name": "한솔아이원스", "f_streak": 12, "i_streak": 8, "f5_eok": 17.6, "i5_eok": 13.7, "chg_pct": -4.29}],
      "sell": [{"name": "A"}, {"name": "B"}]}
MN = {"counts": {"template_pass": 38, "setups": 8, "breakouts": 1, "universe": 789}, "gate_blocked": False,
      "breakouts": [{"name": "돌파주", "vcp": {"score": 80, "pivot": 1000}}],
      "setups": [{"name": "롯데손해보험", "rs": 91, "vcp": {"score": 90, "pivot": 2715, "stop": 2635, "dist_to_pivot_pct": 2.21}}]}
SP = {"generated_at": "2026-12-04 18:30:00 KST", "asof_volume": "2026-12-03", "asof_balance": "2026-12-02",
      "counts": {"pressure": 20, "cover": 41}, "pressure": [{"name": "명신산업", "reasons": ["거래비중 18.57%", "잔고 5.91%"]}], "cover": [{"name": "보령", "reasons": ["잔고 7.67%", "20일선 위"]}]}


def test_build_message_contains_every_block():
    t = ER.build_message(MB, FS, MN, SP, NOW)
    assert t.startswith("🌆 저녁 시장 보고 — 2026-12-04 종가 기준")
    assert "🚦 시장폭 게이트 열림 · 40.9점 (약세)" in t and "20일선 위 64.6% · 50일선 위 35.9% · 200일선 위 18.5%" in t
    assert "📉 코스피 5,242 (-5.01%)" in t and "FTD 확인 2026-12-03 (6일차 +3.17%) · 분배일 7/25 ⚠️ · 50일선 아래 · 200일선 아래" in t
    assert "반등 큰 파동 15%: 22.8% 회복 (⅓ 5,492 · ½ 5,889 · ⅔ 6,286) · 거래량 0.85× 데드캣 특징" in t
    assert "1. 한솔아이원스 외인 +12일 · 기관 +8일 · 5일 +31억 · 당일 -4.3%" in t and "동반 순매도: A · B" in t
    assert "📈 미너비니: 템플릿 8/8 38 · VCP 셋업 8 · 오늘 돌파 1" in t and "🚀 돌파 돌파주" in t
    assert "1. 롯데손해보험 VCP 90 · RS 91 · 피벗 2,715 (−2.2%) · 손절 2,635" in t
    assert "🩳 공매도 (거래 2026-12-03" in t and "▼ 명신산업" in t and "▲ 보령" in t
    assert "🧭 해석: 게이트 열림이지만 약세 — 소량·선별·분할, 추격 금지 · 코스피 큰 파동 22.8% 회복, ⅓선 5,492 아래 · 반등 거래량 0.85×" in t
    assert len(t) < 4096


def test_blocks_degrade_gracefully():
    assert ER.build_message({}, FS, MN, SP, NOW) == ""
    t = ER.build_message(MB, {}, {}, {}, NOW)
    assert "💰" not in t and "📈" not in t and "🩳" not in t and "🚦" in t
    stale = dict(SP, generated_at="2026-11-30 18:30:00 KST")                 # 2일 넘은 공매도 파일은 뺀다
    assert "🩳" not in ER.build_message(MB, FS, MN, stale, NOW)
    closed = json.loads(json.dumps(MB)); closed["gate"]["open"] = False
    assert "게이트 차단 — 신규 진입 보류" in ER.build_message(closed, {}, {}, {}, NOW)


def test_main_sends_once_per_as_of(monkeypatch, tmp_path):
    docs = tmp_path / "docs"; docs.mkdir()
    for name, d in (("market_breadth", MB), ("flow_streak", FS), ("minervini", MN)):
        (docs / f"{name}.json").write_text(json.dumps(d), encoding="utf-8")
    monkeypatch.setattr(ER, "DOCS", str(docs))
    monkeypatch.setattr(ER, "OUTPUT_FILE", str(docs / "evening_report.json"))
    sent = []
    monkeypatch.setattr(ER, "send_message", lambda text: sent.append(text) or True)
    monkeypatch.setattr(ER, "get_secret", lambda k: "token")
    monkeypatch.setattr(ER, "load_state", lambda name: json.load(open(docs / f"{name}_state.json", encoding="utf-8")) if (docs / f"{name}_state.json").exists() else {})
    monkeypatch.setattr(ER, "save_state", lambda name, data: (docs / f"{name}_state.json").write_text(json.dumps(data), encoding="utf-8") or True)
    monkeypatch.setattr(sys, "argv", ["evening_report.py"])
    assert ER.main() == 0 and len(sent) == 1
    assert json.load(open(docs / "evening_report.json", encoding="utf-8"))["as_of"] == "2026-12-04"
    assert ER.main() == 0 and len(sent) == 1                                   # 같은 기준일 → 건너뜀
    monkeypatch.setattr(sys, "argv", ["evening_report.py", "--force"])
    assert ER.main() == 0 and len(sent) == 2


def test_short_block_collapses_when_local_summary_already_sent():
    full = ER.short_block(SP, NOW)
    assert "▼ 명신산업" in full
    one = ER.short_block(SP, NOW, sent_asof="2026-12-03")
    assert one.startswith("🩳 공매도 (거래 2026-12-03): 압력 상승 20 · 숏커버 후보 41") and "▼" not in one and "18:30 공매도 요약 참조" in one
    assert "▼ 명신산업" in ER.short_block(SP, NOW, sent_asof="2026-12-02")                 # 다른 기준일이면 전체
