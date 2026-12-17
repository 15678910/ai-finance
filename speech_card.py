"""주요 인사 발언 — 텔레그램 HTML 카드·정리본 문자열.

텔레그램 parse_mode=HTML: 기사·모델에서 온 모든 텍스트는 html.escape(quote=True)를 거친다.
링크는 http(s)만 허용한다. 4096자를 넘으면 본문 줄을 뒤에서부터 빼서 태그 짝을 지킨다.
"""
import html
import urllib.parse
from datetime import datetime, timedelta, timezone
from typing import Optional

LIMIT = 4096
DISCLAIMER = "<i>자동 요약·참고용</i>"
KST = timezone(timedelta(hours=9))


def _e(s) -> str:
    return html.escape(str(s or ""), quote=True)


def safe_link(url: Optional[str]) -> Optional[str]:
    """http/https이고 호스트가 있을 때만 돌려준다."""
    if not url or not isinstance(url, str):
        return None
    try:
        p = urllib.parse.urlsplit(url.strip())
    except ValueError:
        return None
    if p.scheme not in ("http", "https") or not p.netloc:
        return None
    return url.strip()


def _pick_link(event: dict) -> Optional[str]:
    for u in [event.get("official_link")] + list(event.get("links") or []):
        ok = safe_link(u)
        if ok:
            return ok
    return None


def _fit(head: list, body: list, tail: list) -> str:
    """head + body + tail을 4096자 안에 맞춘다. body 줄을 뒤에서부터 빼고, 그래도 넘으면 줄을 자른다."""
    body = list(body)
    while body and len("\n".join(head + body + tail)) > LIMIT:
        body.pop()
    text = "\n".join(head + body + tail)
    if len(text) > LIMIT:  # head 자체가 너무 긴 경우: 이스케이프 전 원문을 이미 잘라 넣으므로 드묾
        text = "\n".join(tail)
    return text


def _section(title: str, items: list, bullet: str = "• ") -> list:
    items = [x for x in items or [] if str(x).strip()]
    if not items:
        return []
    return ["", f"<b>{_e(title)}</b>"] + [bullet + _e(x) for x in items]


def render_card(event: dict, speaker_label: str) -> str:
    card = event.get("card") or {}
    head = [f"🎙 <b>{_e(speaker_label)} | {_e(str(card.get('headline', ''))[:200])}</b>"]
    body = ["• " + _e(x) for x in card.get("summary") or [] if str(x).strip()]
    body += _section("핵심 숫자", card.get("key_numbers"))
    body += _section("체크포인트", card.get("checkpoints"))
    tags = list(card.get("themes") or []) + list(card.get("tickers") or [])
    if tags:
        body += ["", "<b>테마·종목</b>", _e(" · ".join(str(t) for t in tags))]
    tail = [""]
    link = _pick_link(event)
    if link:
        tail.append(f'<a href="{_e(link)}">원문</a>')
    tail.append(DISCLAIMER)
    return _fit(head, body, tail)


def render_digest(sections: list, checkpoints: list, slot: datetime) -> str:
    """sections = [{speaker_label, lines[]}]."""
    head = [f"🗞 <b>주요 인사 발언 정리 — {slot.astimezone(KST):%m/%d %H:%M} KST</b>"]
    body = []
    for s in sections:
        body += _section(s.get("speaker_label", ""), s.get("lines"))
    body += _section("오늘의 체크포인트", checkpoints)
    return _fit(head, body, ["", DISCLAIMER])
