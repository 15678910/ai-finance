"""speech_card.py — 텔레그램 HTML 카드, 이스케이프, 링크 스킴, 4096자."""
from datetime import datetime, timedelta, timezone

from speech_card import safe_link, render_card, render_digest

KST = timezone(timedelta(hours=9))


def _event(**card_over):
    card = {"headline": "관세 25% 인상 예고", "summary": ["중국산 관세 25%로", "다음 주 서명"],
            "key_numbers": ["25%"], "checkpoints": ["서명 시점"], "themes": ["관세"], "tickers": ["SPY"]}
    card.update(card_over)
    return {"key": "k1", "speaker": "trump", "links": ["https://news.google.com/a"],
            "official_link": None, "card": card}


def test_safe_link():
    assert safe_link("https://a.com/x") == "https://a.com/x"
    assert safe_link("http://a.com") == "http://a.com"
    assert safe_link("javascript:alert(1)") is None
    assert safe_link("data:text/html,x") is None
    assert safe_link("https://") is None
    assert safe_link(None) is None


def test_card_bold_title_and_sections():
    t = render_card(_event(), "트럼프")
    assert t.startswith("🎙 <b>트럼프 | 관세 25% 인상 예고</b>")
    assert "• 중국산 관세 25%로" in t and "<b>핵심 숫자</b>" in t and "<b>체크포인트</b>" in t
    assert '<a href="https://news.google.com/a">원문</a>' in t


def test_card_escapes_html():
    t = render_card(_event(headline="<script>x</script>", summary=["a & b <i>"]), "트럼프")
    assert "<script>" not in t and "&lt;script&gt;" in t and "a &amp; b &lt;i&gt;" in t


def test_javascript_link_dropped():
    ev = _event()
    ev["links"] = ["javascript:alert(1)"]
    assert "<a " not in render_card(ev, "트럼프")


def test_quote_in_url_escaped():
    ev = _event()
    ev["links"] = ['https://a.com/x"onmouseover="y']
    t = render_card(ev, "트럼프")
    assert '"onmouseover' not in t and "&quot;onmouseover" in t


def test_official_link_preferred():
    ev = _event()
    ev["official_link"] = "https://www.whitehouse.gov/x"
    assert 'href="https://www.whitehouse.gov/x"' in render_card(ev, "트럼프")


def test_card_has_disclaimer():
    assert render_card(_event(), "트럼프").rstrip().endswith("<i>자동 요약·참고용</i>")


def test_card_truncated_under_4096():
    t = render_card(_event(summary=["가" * 3000] * 3, checkpoints=["나" * 3000]), "트럼프")
    assert len(t) <= 4096
    assert t.count("<b>") == t.count("</b>") and t.count("<i>") == t.count("</i>")
    assert t.count("<a ") == t.count("</a>")


def test_digest_groups_by_speaker():
    t = render_digest([{"speaker_label": "트럼프", "lines": ["관세 <인상>"]},
                       {"speaker_label": "Fed", "lines": ["동결"]}],
                      ["CPI 발표"], datetime(2026, 12, 18, 8, 0, tzinfo=KST))
    assert "<b>트럼프</b>" in t and "<b>Fed</b>" in t and "관세 &lt;인상&gt;" in t
    assert "12/18 08:00" in t and "CPI 발표" in t and len(t) <= 4096
