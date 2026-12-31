"""주요 인사 발언 — 사건 묶음·정리·숫자 검증·정리본 슬롯 (순수 함수).

상태 구조(docs/speech_monitor_state.json, 손으로 고치지 않는다):
  {"events": {key: 사건}, "seen_urls": {url: ISO 시각}, "last_digest_at": ISO | None, ...}
사건: {key, speaker, first_seen, titles[], links[], official_link, desc, notified,
       classified, market_moving, confidence, topics, same_as_recent, card_attempts, card}
"""
import hashlib
import re
import unicodedata
from datetime import datetime, timedelta, timezone
from typing import Optional

KST = timezone(timedelta(hours=9))
GROUP_HOURS = 6
JACCARD_MIN = 0.5
DIGEST_SLOTS = ((8, 0), (21, 30))  # KST

_PUBLISHER_SUFFIX = re.compile(r"\s+[-–—|]\s+[^-–—|]{1,40}$")
_PUNCT = re.compile(r"[^\w\s%.]", re.U)
_NUM = re.compile(r"\d[\d,]*(?:\.\d+)?")
_WORDS = {
    "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7,
    "eight": 8, "nine": 9, "ten": 10, "eleven": 11, "twelve": 12, "thirteen": 13,
    "fourteen": 14, "fifteen": 15, "sixteen": 16, "seventeen": 17, "eighteen": 18,
    "nineteen": 19, "twenty": 20, "thirty": 30, "forty": 40, "fifty": 50,
    "sixty": 60, "seventy": 70, "eighty": 80, "ninety": 90, "hundred": 100,
}
_WORD_RE = re.compile(r"\b(" + "|".join(_WORDS) + r")\b", re.I)


def _iso(dt: datetime) -> str:
    return dt.astimezone(timezone.utc).isoformat()


def _parse(ts: str) -> datetime:
    return datetime.fromisoformat(ts)


def normalize_title(title: str) -> set:
    """소문자, 끝의 ' - 매체명' 제거, 구두점 제거, 공백 분리. 1글자 영문 토큰은 버린다."""
    t = _PUBLISHER_SUFFIX.sub("", (title or "").strip()).lower()
    t = _PUNCT.sub(" ", t)
    return {w.strip(".") for w in t.split()
            if w.strip(".") and not (len(w.strip(".")) == 1 and w.strip(".").isascii() and w.isalpha())}


def jaccard(a: set, b: set) -> float:
    if not a or not b:
        return 0.0
    return len(a & b) / len(a | b)


def _new_event(item: dict, now: datetime) -> dict:
    key = hashlib.sha1((item["speaker"] + "|" + item["title"]).encode("utf-8"), usedforsecurity=False).hexdigest()[:12]
    return {
        "key": key, "speaker": item["speaker"], "first_seen": _iso(now),
        "titles": [item["title"]], "links": [item["link"]],
        "official_link": item["link"] if item.get("official") else None,
        "desc": (item.get("desc") or "")[:500],
        "notified": False, "classified": False, "market_moving": False,
        "confidence": 0.0, "topics": [], "same_as_recent": False,
        "card_attempts": 0, "card": None,
    }


def assign_event(state: dict, item: dict, now: datetime) -> tuple:
    """항목을 사건에 붙이거나 새 사건을 만든다. 반환 (사건, 새 사건 여부)."""
    events = state.setdefault("events", {})
    seen = state.setdefault("seen_urls", {})
    link = item["link"]
    if link in seen:
        for ev in events.values():
            if link in ev["links"]:
                return ev, False
    seen[link] = _iso(now)
    toks = normalize_title(item["title"])
    for ev in events.values():
        if ev["speaker"] != item["speaker"]:
            continue
        if now - _parse(ev["first_seen"]) > timedelta(hours=GROUP_HOURS):
            continue
        if any(jaccard(toks, normalize_title(t)) >= JACCARD_MIN for t in ev["titles"]):
            if link not in ev["links"]:
                ev["links"].append(link)
                ev["titles"].append(item["title"])
            if item.get("official") and not ev.get("official_link"):
                ev["official_link"] = link
            if not ev.get("desc") and item.get("desc"):
                ev["desc"] = item["desc"][:500]
            return ev, False
    ev = _new_event(item, now)
    while ev["key"] in events:  # 같은 제목이 6시간 뒤 다시 나온 경우
        ev["key"] = hashlib.sha1((ev["key"] + ev["first_seen"]).encode(), usedforsecurity=False).hexdigest()[:12]
    events[ev["key"]] = ev
    return ev, True


def prune(state: dict, now: datetime, hours: int = 48) -> int:
    """hours보다 오래된 사건과 본 URL을 지운다. 지운 사건 수를 돌려준다."""
    cut = now - timedelta(hours=hours)
    events = state.get("events", {})
    old = [k for k, ev in events.items() if _parse(ev["first_seen"]) < cut]
    for k in old:
        del events[k]
    seen = state.get("seen_urls", {})
    for url in [u for u, ts in seen.items() if _parse(ts) < cut]:
        del seen[url]
    return len(old)


def extract_numbers(text: str) -> set:
    """숫자 값만 뽑는다. 쉼표 제거, 단위(%·bp·조·억·trillion 등)는 무시, 영문 숫자어 변환."""
    vals = set()
    for m in _NUM.finditer(text or ""):
        try:
            vals.add(float(m.group(0).replace(",", "")))
        except ValueError:
            pass
    for m in _WORD_RE.finditer(text or ""):
        vals.add(float(_WORDS[m.group(1).lower()]))
    return vals


def verify_card_numbers(card: dict, source_text: str) -> dict:
    """원문에 없는 수가 든 key_numbers 항목과 summary 줄을 뺀다(숫자를 지어내지 않는다)."""
    allowed = extract_numbers(source_text)

    def ok(s: str) -> bool:
        return extract_numbers(s) <= allowed

    out = dict(card)
    out["key_numbers"] = [x for x in card.get("key_numbers") or [] if ok(x)]
    out["summary"] = [x for x in card.get("summary") or [] if ok(x)]
    return out


_LINKLIKE = re.compile(r"https?://|www\.|xn--|@\w{4,}|\b[a-z0-9-]+\.[a-z]{2,}\b", re.I)
_DOTS = (("[.]", "."), ("(.)", "."), ("\u3002", "."), ("\uff61", "."))


def has_link_like(text: str) -> bool:
    """텔레그램이 링크로 바꿀 만한 것(URL·도메인·@핸들). TLD 목록 없이 넓게 잡는다(실패 시 항목을 빼는 쪽).
    2026-12-18 security re-review: 좁은 TLD 목록·[.] 같은 우회·전각 점·punycode·@핸들."""
    t = unicodedata.normalize("NFKC", str(text or ""))
    for a, b in _DOTS:
        t = t.replace(a, b)
    return _LINKLIKE.search(t) is not None


def filter_lines(lines, source_text: str) -> list:
    """원문에 없는 수가 있거나 링크처럼 보이는 줄을 뺀다."""
    allowed = extract_numbers(source_text)
    return [str(x) for x in lines or [] if extract_numbers(str(x)) <= allowed and not has_link_like(x)]


def sanitize_card(card: dict, source_text: str, fallback_headline: str, safe_label: str = None) -> dict:
    """모델 카드의 모든 텍스트 필드 검사(2026-12-18 security-review MEDIUM).
    원문에 없는 수가 있거나 링크처럼 보이는 항목은 뺀다(텔레그램은 도메인 글자를 링크로 만든다).
    headline이 걸리면 원문 제목으로, 원문 제목도 링크처럼 보이면 '<인물> 발언'으로 바꾼다."""
    out = {k: filter_lines(card.get(k), source_text)
           for k in ("summary", "key_numbers", "checkpoints", "themes", "tickers")}
    head = str(card.get("headline") or "")
    if head and filter_lines([head], source_text):
        out["headline"] = head
    elif fallback_headline and not has_link_like(fallback_headline):
        out["headline"] = fallback_headline[:40]
    else:
        out["headline"] = f"{safe_label or '주요 인사'} 발언"
    return out


def due_digest_slot(last_digest_at: Optional[datetime], now: datetime) -> Optional[datetime]:
    """가장 최근 정리본 슬롯(KST 08:00·21:30)이 last 이후면 그 슬롯, 아니면 None.
    PC가 꺼져 여러 슬롯을 놓쳐도 가장 최근 하나만 돌려준다(1회 발송)."""
    n = now.astimezone(KST)
    slots = [datetime(d.year, d.month, d.day, h, m, tzinfo=KST)
             for d in (n - timedelta(days=1), n) for h, m in DIGEST_SLOTS]
    past = [s for s in slots if s <= n]
    latest = max(past)
    if last_digest_at is None or last_digest_at < latest:
        return latest
    return None
