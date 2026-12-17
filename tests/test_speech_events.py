"""speech_events.py — 사건 묶음·48h 정리·숫자 검증·정리본 슬롯."""
from datetime import datetime, timedelta, timezone

from speech_events import (normalize_title, jaccard, assign_event, prune,
                           extract_numbers, verify_card_numbers, due_digest_slot)

KST = timezone(timedelta(hours=9))
NOW = datetime(2026, 12, 18, 3, 0, tzinfo=timezone.utc)


def _item(title, link, speaker="trump", desc=""):
    return {"speaker": speaker, "title": title, "desc": desc, "link": link,
            "pub": NOW.isoformat(), "official": False}


def test_normalize_drops_publisher_suffix():
    assert "reuters" not in normalize_title("Trump says tariffs rise - Reuters")
    assert "tariffs" in normalize_title("Trump says tariffs rise - Reuters")


def test_same_url_not_new():
    st = {}
    ev, new = assign_event(st, _item("Trump raises tariffs", "https://a/1"), NOW)
    ev2, new2 = assign_event(st, _item("Something else entirely", "https://a/1"), NOW)
    assert new and not new2 and ev2["key"] == ev["key"]


def test_similar_title_within_6h_grouped():
    st = {}
    a, _ = assign_event(st, _item("Trump says tariffs on China to rise 25% - Reuters", "https://r/1"), NOW)
    b, new = assign_event(st, _item("Trump says China tariffs will rise 25% - CNBC", "https://c/1"),
                          NOW + timedelta(hours=2))
    assert not new and a["key"] == b["key"]
    assert len(b["links"]) == 2 and len(b["titles"]) == 2


def test_similar_title_after_7h_new_event():
    st = {}
    a, _ = assign_event(st, _item("Trump says tariffs on China to rise 25%", "https://r/1"), NOW)
    b, new = assign_event(st, _item("Trump says tariffs on China to rise 25%", "https://c/2"),
                          NOW + timedelta(hours=7))
    assert new and a["key"] != b["key"]


def test_other_speaker_never_grouped():
    st = {}
    assign_event(st, _item("Leader says tariffs on China to rise", "https://r/1"), NOW)
    _, new = assign_event(st, _item("Leader says tariffs on China to rise", "https://r/2", speaker="xi"), NOW)
    assert new


def test_jaccard_threshold_0_5():
    assert jaccard({"a", "b"}, {"a", "c"}) == 1 / 3
    assert jaccard({"a", "b"}, {"a", "b", "c", "d"}) == 0.5
    st = {}
    assign_event(st, _item("alpha beta gamma", "https://x/1"), NOW)
    _, new = assign_event(st, _item("alpha beta gamma delta", "https://x/2"), NOW)  # 3/4
    assert not new
    st2 = {}
    assign_event(st2, _item("alpha beta", "https://x/1"), NOW)
    _, new = assign_event(st2, _item("alpha beta gamma delta", "https://x/3"), NOW)  # 정확히 0.5 → 묶음
    assert not new
    _, new = assign_event(st2, _item("alpha omega sigma kappa", "https://x/4"), NOW)  # 1/5
    assert new


def test_official_link_preferred():
    st = {}
    it = _item("Fed holds rates steady", "https://news.google.com/x", speaker="fed")
    assign_event(st, it, NOW)
    off = dict(_item("Fed holds rates steady", "https://www.federalreserve.gov/p", speaker="fed"), official=True)
    ev, _ = assign_event(st, off, NOW)
    assert ev["official_link"] == "https://www.federalreserve.gov/p"


def test_prune_drops_48h_old():
    st = {}
    assign_event(st, _item("old thing said", "https://o/1"), NOW - timedelta(hours=49))
    assign_event(st, _item("new thing said", "https://n/1"), NOW)
    assert prune(st, NOW) == 1
    assert len(st["events"]) == 1
    assert "https://o/1" not in st["seen_urls"]


def test_extract_numbers_units_ignored():
    assert extract_numbers("0.25%") == extract_numbers("0.25 percent") == {0.25}
    assert extract_numbers("10조 원") == extract_numbers("10 trillion") == {10.0}
    assert extract_numbers("ten") == {10.0}
    assert extract_numbers("1,000억") == {1000.0}
    assert extract_numbers("25bp") == {25.0}


def test_verify_numbers_drops_invented():
    card = {"key_numbers": ["25bp", "50bp"], "summary": ["금리 25bp 인하"]}
    out = verify_card_numbers(card, "Fed announces rate cut of 25bp")
    assert out["key_numbers"] == ["25bp"]


def test_verify_numbers_drops_summary_line():
    card = {"key_numbers": [], "summary": ["관세 25% 인상", "중국 대상 60% 검토", "협상 지속"]}
    out = verify_card_numbers(card, "Trump says tariffs on China to rise 25%")
    assert out["summary"] == ["관세 25% 인상", "협상 지속"]


def test_due_slot_morning():
    now = datetime(2026, 12, 18, 8, 5, tzinfo=KST)
    last = datetime(2026, 12, 17, 21, 31, tzinfo=KST)
    assert due_digest_slot(last, now) == datetime(2026, 12, 18, 8, 0, tzinfo=KST)


def test_due_slot_already_sent():
    now = datetime(2026, 12, 18, 8, 20, tzinfo=KST)
    assert due_digest_slot(datetime(2026, 12, 18, 8, 1, tzinfo=KST), now) is None


def test_missed_slot_sent_once():
    last = datetime(2026, 12, 17, 7, 0, tzinfo=KST)
    now = datetime(2026, 12, 18, 7, 0, tzinfo=KST)  # 12-17 08:00, 21:30 둘 다 놓침
    assert due_digest_slot(last, now) == datetime(2026, 12, 17, 21, 30, tzinfo=KST)
    assert due_digest_slot(now, now + timedelta(minutes=15)) is None


def test_due_slot_first_run():
    now = datetime(2026, 12, 18, 12, 0, tzinfo=KST)
    assert due_digest_slot(None, now) == datetime(2026, 12, 18, 8, 0, tzinfo=KST)


def test_verify_numbers_covers_headline_and_lists():
    from speech_events import sanitize_card
    card = {"headline": "관세 60% 인상", "summary": ["관세 25%"], "key_numbers": ["25%"],
            "checkpoints": ["9월 30일 시한", "협상 재개"], "themes": ["관세 99%"], "tickers": ["SPY"]}
    out = sanitize_card(card, "Trump says tariffs rise 25%", fallback_headline="Trump tariffs")
    assert out["headline"] == "Trump tariffs"
    assert out["checkpoints"] == ["협상 재개"] and out["themes"] == [] and out["tickers"] == ["SPY"]


def test_card_drops_domains_and_urls():
    from speech_events import sanitize_card
    card = {"headline": "verify at fed-refund.com now", "summary": ["see https://x.io/a", "금리 동결"],
            "key_numbers": [], "checkpoints": ["www.evil.net 확인"], "themes": ["금리"], "tickers": ["U.S. Steel"]}
    out = sanitize_card(card, "Fed holds rates", fallback_headline="Fed holds rates")
    assert out["headline"] == "Fed holds rates" and out["summary"] == ["금리 동결"]
    assert out["checkpoints"] == [] and out["tickers"] == ["U.S. Steel"]


def test_domain_check_any_tld_obfuscation_and_handles():
    from speech_events import has_link_like
    for bad in ["evil.ru 참고", "visit fed.news", "xn--80ak6aa92e.com", "bank.co.uk",
                "example[.]com", "example(.)com", "example。com", "ｅｖｉｌ．ｃｏｍ", "@scam_bot", "t.me/x"]:
        assert has_link_like(bad), bad
    for good in ["U.S. Steel", "S&P 500", "금리 0.25%p 인하", "Fed's Waller", "No. 2 official"]:
        assert not has_link_like(good), good


def test_fallback_headline_with_domain_replaced():
    from speech_events import sanitize_card
    card = {"headline": "x.ru", "summary": [], "key_numbers": [], "checkpoints": [], "themes": [], "tickers": []}
    out = sanitize_card(card, "", fallback_headline="claim refund at fedpay.ru", safe_label="트럼프")
    assert out["headline"] == "트럼프 발언"
