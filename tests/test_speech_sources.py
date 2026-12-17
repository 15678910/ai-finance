"""speech_sources.py — RSS 파싱, 인물 매칭, 제외어."""
from speech_sources import parse_feed, match_speaker, SPEAKERS, SOURCES

RSS = b"""<?xml version="1.0"?><rss><channel>
<item><title>Trump says tariffs rise 25% - Reuters</title><link>https://r.example/1</link>
<description>&lt;a href="x"&gt;Trump&lt;/a&gt; said &amp;nbsp;tariffs</description>
<pubDate>Thu, 18 Dec 2026 01:00:00 GMT</pubDate></item>
</channel></rss>"""

ATOM = b"""<?xml version="1.0"?><feed xmlns="http://www.w3.org/2005/Atom">
<entry><title>Powell remarks</title><link href="https://fed.example/s"/>
<summary>Rates</summary><published>2026-12-18T01:00:00Z</published></entry></feed>"""

RDF = """<?xml version="1.0" encoding="UTF-8"?>
<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#" xmlns="http://purl.org/rss/1.0/"
 xmlns:dc="http://purl.org/dc/elements/1.1/">
<item><title>高市総理の記者会見</title><link>https://www.kantei.go.jp/x</link>
<description>会見</description><dc:date>2026-12-18T10:00:00+09:00</dc:date></item></rdf:RDF>""".encode("utf-8")

XXE = b"""<?xml version="1.0"?><!DOCTYPE r [<!ENTITY x SYSTEM "file:///etc/passwd">]>
<rss><channel><item><title>&x;</title><link>https://a/1</link></item></channel></rss>"""


def test_parse_rss_and_atom():
    r = parse_feed(RSS)
    assert r[0]["title"].startswith("Trump says") and r[0]["link"] == "https://r.example/1"
    assert r[0]["pub"]
    a = parse_feed(ATOM)
    assert a[0]["link"] == "https://fed.example/s" and a[0]["desc"] == "Rates"


def test_parse_rdf():
    r = parse_feed(RDF)
    assert r[0]["title"] == "高市総理の記者会見" and r[0]["pub"].startswith("2026-12-18")


def test_desc_html_stripped():
    d = parse_feed(RSS)[0]["desc"]
    assert "<" not in d and "Trump" in d and "&nbsp;" not in d


def test_desc_length_capped():
    big = b"<rss><channel><item><title>t</title><link>https://a/1</link><description>" + b"x" * 2000 + b"</description></item></channel></rss>"
    assert len(parse_feed(big)[0]["desc"]) == 500


def test_xxe_entity_rejected():
    assert parse_feed(XXE) == []


def test_broken_xml_empty():
    assert parse_feed(b"<rss><oops") == []


def test_match_alias_ko_en():
    assert match_speaker("트럼프, 관세 인상 시사", None) == "trump"
    assert match_speaker("Xi Jinping meets envoy", None) == "xi"
    assert match_speaker("이재명 대통령 \"환율 안정\"", None) == "lee"
    assert match_speaker("Takaichi signals stimulus", None) == "takaichi"
    assert match_speaker("高市総理の記者会見", None) == "takaichi"
    assert match_speaker("Unrelated market wrap", None) is None


def test_ascii_alias_word_boundary():
    assert match_speaker("Trumpet sales rise", None) is None
    assert match_speaker("Taxi demand", None) is None


def test_exclude_trump_media():
    assert match_speaker("Trump Media shares jump", None) is None
    assert match_speaker("Trump Tower lease signed", None) is None
    assert match_speaker("트럼프 미디어 주가 급등", None) is None


def test_fed_member_name_matches_fed():
    assert match_speaker("Waller says further cuts possible", None) == "fed"
    assert match_speaker("파월 의장 기자회견", None) == "fed"
    assert match_speaker("John Williams on inflation", None) == "fed"


def test_source_speaker_used_for_official_feed():
    assert match_speaker("Board announces discount rate", "fed") == "fed"


def test_sources_and_speakers_shape():
    assert set(SPEAKERS) == {"trump", "xi", "lee", "takaichi", "fed"}
    for s in SOURCES:
        assert s["url"].startswith("https://") and isinstance(s["official"], bool)
