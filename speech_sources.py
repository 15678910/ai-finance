"""주요 인사 발언 — 출처(RSS)와 인물 사전.

기사 본문은 긁지 않는다. RSS 제목·설명·링크·발행 시각만 쓴다(저작권: 요약과 링크만).

출처 생존 확인(2026-12-18, urllib + defusedxml로 1회 수신):
  OK   Fed press_all(20)·speeches(15), 백악관 news/feed(30), CGTN china(50), 총리관저 index-jnews.rdf,
       연합뉴스 international·economy(120), SCMP China(50), Google News 검색(100)
  제외 중국 외교부 eng rss·신화 영문 rss — SSL 인증서 검증 실패(검증을 끄지 않는다)
       korea.kr president/policy/briefing rss·총리관저 영문 rdf·whitehouse.gov/feed — 404
       → 대통령실·이재명은 Google News 검색과 연합뉴스로 대신한다.
"""
import html
import re
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from typing import Optional

from defusedxml import ElementTree as ET
from defusedxml.common import DefusedXmlException

UA = "Mozilla/5.0 (compatible; ai-finance-speech-monitor)"
DESC_MAX = 500

# Fed: 이사(2026-12-18 federalreserve.gov 이사 소개 페이지·연설 RSS) + 지역 연은 총재.
# 흔한 성(Cook·Daly·Williams 등)은 오탐을 막으려고 전체 이름만 쓴다.
SPEAKERS = {
    "trump": {"label": "트럼프", "aliases": ["트럼프", "Trump"],
              "exclude": ["Trump Media", "Trump Tower", "Trump Organization", "TMTG",
                          "Trump Jr", "Eric Trump", "Lara Trump", "Melania",
                          "트럼프 미디어", "트럼프 타워", "트럼프 주니어"]},
    "xi": {"label": "시진핑", "aliases": ["시진핑", "Xi Jinping", "President Xi", "习近平"],
           "exclude": []},
    "lee": {"label": "이재명", "aliases": ["이재명", "Lee Jae-myung", "Lee Jae Myung"],
            "exclude": []},
    "takaichi": {"label": "다카이치", "aliases": ["다카이치", "Takaichi", "高市"],
                 "exclude": ["総理の動静"]},  # 관저 일정 공지는 발언이 아님
    "fed": {"label": "Fed", "aliases": [
        "Federal Reserve", "FOMC", "연준", "연방준비제도", "Fed chair", "Fed's",
        "Powell", "파월", "Warsh", "워시", "Waller", "월러", "Bowman", "보먼",
        "Michael Barr", "Lisa Cook", "Philip Jefferson",
        "John Williams", "Lorie Logan", "Austan Goolsbee", "Mary Daly", "Alberto Musalem",
        "Beth Hammack", "Neel Kashkari", "Jeffrey Schmid", "Tom Barkin", "Thomas Barkin",
        "Susan Collins", "Anna Paulson"],
        "exclude": []},
}


def _gn(query: str, lang: str) -> str:
    q = urllib.parse.quote(query + " when:1d")
    loc = {"ko": "hl=ko&gl=KR&ceid=KR:ko", "en": "hl=en-US&gl=US&ceid=US:en"}[lang]
    return f"https://news.google.com/rss/search?q={q}&{loc}"


SOURCES = [
    {"name": "Fed 보도자료", "url": "https://www.federalreserve.gov/feeds/press_all.xml", "official": True, "speaker": "fed"},
    {"name": "Fed 연설", "url": "https://www.federalreserve.gov/feeds/speeches.xml", "official": True, "speaker": "fed"},
    {"name": "백악관", "url": "https://www.whitehouse.gov/news/feed/", "official": True, "speaker": None},
    {"name": "CGTN 중국", "url": "https://www.cgtn.com/subscribe/rss/section/china.xml", "official": True, "speaker": None},
    {"name": "총리관저", "url": "https://www.kantei.go.jp/index-jnews.rdf", "official": True, "speaker": None},
    {"name": "연합뉴스 국제", "url": "https://www.yna.co.kr/rss/international.xml", "official": False, "speaker": None},
    {"name": "연합뉴스 경제", "url": "https://www.yna.co.kr/rss/economy.xml", "official": False, "speaker": None},
    {"name": "SCMP 중국", "url": "https://www.scmp.com/rss/4/feed", "official": False, "speaker": None},
    {"name": "GN 트럼프 en", "url": _gn("Trump", "en"), "official": False, "speaker": None},
    {"name": "GN 트럼프 ko", "url": _gn("트럼프", "ko"), "official": False, "speaker": None},
    {"name": "GN 시진핑 en", "url": _gn('"Xi Jinping"', "en"), "official": False, "speaker": None},
    {"name": "GN 시진핑 ko", "url": _gn("시진핑", "ko"), "official": False, "speaker": None},
    {"name": "GN 이재명 ko", "url": _gn("이재명 대통령", "ko"), "official": False, "speaker": None},
    {"name": "GN 이재명 en", "url": _gn('"Lee Jae-myung"', "en"), "official": False, "speaker": None},
    {"name": "GN 다카이치 en", "url": _gn("Takaichi", "en"), "official": False, "speaker": None},
    {"name": "GN 다카이치 ko", "url": _gn("다카이치", "ko"), "official": False, "speaker": None},
    {"name": "GN Fed en", "url": _gn('"Federal Reserve" OR Powell OR Warsh OR FOMC', "en"), "official": False, "speaker": None},
    {"name": "GN 연준 ko", "url": _gn("연준 OR 파월 OR FOMC", "ko"), "official": False, "speaker": None},
]

_TAG = re.compile(r"<[^>]+>")
_WS = re.compile(r"\s+")
_NS = {"atom": "http://www.w3.org/2005/Atom", "rss1": "http://purl.org/rss/1.0/",
       "dc": "http://purl.org/dc/elements/1.1/"}


def _clean(text: Optional[str], limit: int) -> str:
    t = html.unescape(_TAG.sub(" ", html.unescape(text or "")))
    return _WS.sub(" ", t.replace("\xa0", " ")).strip()[:limit]


def parse_feed(content: bytes) -> list:
    """RSS 2.0·RSS 1.0(RDF)·Atom → [{title, desc, link, pub}]. XXE·깨진 XML이면 []."""
    try:
        root = ET.fromstring(content)
    except (ET.ParseError, DefusedXmlException, ValueError):
        return []
    out = []
    for it in root.iter("item"):
        out.append({"title": it.findtext("title"), "link": it.findtext("link"),
                    "desc": it.findtext("description"), "pub": it.findtext("pubDate")})
    for it in root.iter("{%s}item" % _NS["rss1"]):
        out.append({"title": it.findtext("rss1:title", namespaces=_NS),
                    "link": it.findtext("rss1:link", namespaces=_NS),
                    "desc": it.findtext("rss1:description", namespaces=_NS),
                    "pub": it.findtext("dc:date", namespaces=_NS)})
    for e in root.iter("{%s}entry" % _NS["atom"]):
        link_el = e.find("atom:link", _NS)
        out.append({"title": e.findtext("atom:title", namespaces=_NS),
                    "link": link_el.get("href") if link_el is not None else "",
                    "desc": e.findtext("atom:summary", namespaces=_NS) or e.findtext("atom:content", namespaces=_NS),
                    "pub": e.findtext("atom:published", namespaces=_NS) or e.findtext("atom:updated", namespaces=_NS)})
    items = []
    for o in out:
        title, link = _clean(o["title"], 300), (o["link"] or "").strip()
        if title and link:
            items.append({"title": title, "link": link, "desc": _clean(o["desc"], DESC_MAX),
                          "pub": (o["pub"] or "").strip()})
    return items


def parse_pub(pub: str) -> Optional[datetime]:
    """RFC822·ISO8601 → UTC datetime. 실패하면 None."""
    if not pub:
        return None
    try:
        dt = parsedate_to_datetime(pub)
    except (TypeError, ValueError):
        try:
            dt = datetime.fromisoformat(pub.replace("Z", "+00:00"))
        except ValueError:
            return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(timezone.utc)


def _has(text: str, alias: str) -> bool:
    if alias.isascii():
        return re.search(r"(?<![A-Za-z])" + re.escape(alias) + r"(?![A-Za-z])", text, re.I) is not None
    return alias in text


def match_speaker(text: str, source_speaker: Optional[str]) -> Optional[str]:
    """제외어가 있으면 None. 인물 전용 공식 피드면 그 인물. 아니면 별칭이 처음 맞는 인물."""
    for spec in SPEAKERS.values():
        if any(_has(text, x) for x in spec["exclude"]):
            return None
    if source_speaker in SPEAKERS:
        return source_speaker
    for key, spec in SPEAKERS.items():
        if any(_has(text, a) for a in spec["aliases"]):
            return key
    return None


def fetch_feed(url: str, timeout: int = 10) -> Optional[bytes]:
    """https 피드 1개를 받는다. 실패하면 None(다른 출처는 계속)."""
    if not url.startswith("https://"):
        return None
    try:
        req = urllib.request.Request(url, headers={"User-Agent": UA})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.read(2_000_000)
    except Exception as e:  # noqa: BLE001 — 출처 하나 실패가 전체를 멈추지 않게
        print(f"  [RSS 실패] {url[:80]}: {type(e).__name__}")
        return None
