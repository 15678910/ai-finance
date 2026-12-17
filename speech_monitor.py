"""주요 인사 발언 요약 — 사용자 PC에서 15분마다 (speech_monitor.bat, 작업 스케줄러 "Speech Monitor").

수집(RSS) → 인물 필터 → 사건 묶음 → 1차 분류(haiku, 1회 배치) → 카드(sonnet) → 텔레그램 HTML
→ 정리본(KST 08:00·21:30 슬롯, 놓치면 다음 실행에 1회) → docs/speech_digest.json.
요약은 Claude Code 구독의 claude -p(core/claude_cli.py)로 만든다. Claude API 종량제 금지(비용금지).
설계: docs/superpowers/specs/2026-12-18-speech-summary-design.md
사용: python speech_monitor.py [--dry-run] [--digest]
"""
import argparse
import json
import os
import sys
import time
from datetime import datetime, timedelta, timezone
from functools import partial
from pathlib import Path

from core import get_secret, send_message, load_state, save_state
from core.claude_cli import run_claude_json, MODEL_CLASSIFY, MODEL_CARD
from speech_card import render_card, render_digest, safe_link
from speech_events import (KST, assign_event, prune, verify_card_numbers, sanitize_card,
                           due_digest_slot)
from speech_prompts import (CLASSIFY_SCHEMA, CARD_SCHEMA, DIGEST_SCHEMA, SYSTEM, CLASSIFY_TASK,
                            CARD_TASK, DIGEST_TASK, build_prompt, extract_data, dry_llm)
from speech_sources import SOURCES, SPEAKERS, fetch_feed, parse_feed, parse_pub, match_speaker

REPO = Path(__file__).resolve().parent
STATE_NAME = "speech_monitor"
OUT_PATH = str(REPO / "docs" / "speech_digest.json")
LOCK_PATH = str(REPO / "speech_monitor.lock")
ALERT_PATH = str(REPO / "speech_monitor_alerts.json")  # .gitignore: 로컬 전용
ALERT_REPEAT_H = 6
MAX_CLASSIFY, MAX_CARDS, BUDGET_S = 25, 5, 600
CONF_MIN, FRESH_H, CLASSIFY_MAX_AGE_H, ITEM_MAX_AGE_H = 0.6, 3, 12, 24
MAX_CARD_ATTEMPTS, HEARTBEAT_MIN, LOCK_STALE_S = 3, 60, 30 * 60
ALERT_WARN_PER_DAY = 10
SECRETS = ("TELEGRAM_FINANCE_BOT_TOKEN", "TELEGRAM_FINANCE_CHAT_ID")
__all__ = ["run", "main", "acquire_lock", "release_lock", "send_alert", "extract_data", "SOURCES"]


def acquire_lock(path: str = LOCK_PATH) -> bool:
    if os.path.exists(path) and time.time() - os.path.getmtime(path) > LOCK_STALE_S:
        os.remove(path)
    try:
        fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError:
        return False
    os.write(fd, str(os.getpid()).encode())
    os.close(fd)
    return True


def release_lock(path: str = LOCK_PATH) -> None:
    try:
        os.remove(path)
    except FileNotFoundError:
        pass


def send_alert(msg: str, *, now: datetime = None, path: str = ALERT_PATH, send=send_message) -> bool:
    """.bat 운영 알림. 15분마다 같은 git 문제를 보내지 않도록 같은 문구는 6시간에 1번만."""
    now = now or datetime.now(timezone.utc)
    try:
        seen = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        seen = {}
    last = seen.get(msg)
    if last and now - datetime.fromisoformat(last) < timedelta(hours=ALERT_REPEAT_H):
        return False
    if not send(msg):
        return False
    seen = {k: v for k, v in seen.items() if now - datetime.fromisoformat(v) < timedelta(hours=48)}
    seen[msg] = now.isoformat()
    Path(path).write_text(json.dumps(seen, ensure_ascii=False), encoding="utf-8")
    return True


def _ts(s: str) -> datetime:
    return datetime.fromisoformat(s)


def _passed(ev: dict) -> bool:
    return ev["classified"] and ev["market_moving"] and ev["confidence"] >= CONF_MIN


def _source_text(ev: dict) -> str:
    return " ".join(ev["titles"]) + " " + (ev.get("desc") or "")


def _collect(state: dict, fetch, now: datetime) -> tuple:
    fetched = new = 0
    for src in SOURCES:
        raw = fetch(src["url"])
        for it in parse_feed(raw) if raw else []:
            fetched += 1
            sp = match_speaker(it["title"] + " " + it["desc"], src["speaker"])
            pub = min(parse_pub(it["pub"]) or now, now)  # 미래 시각은 영원히 '신선'해지므로 지금으로
            if not sp or now - pub > timedelta(hours=ITEM_MAX_AGE_H):
                continue
            ev, is_new = assign_event(state, {**it, "speaker": sp, "official": src["official"]}, now)
            if is_new:
                ev["pub"] = pub.isoformat()
                new += 1
    return fetched, new


def _classify(state, llm, out_of_time) -> tuple:
    evs = state["events"].values()
    todo = sorted((e for e in evs if not e["classified"]
                   and _ts(e["first_seen"]) - _ts(e["pub"]) <= timedelta(hours=CLASSIFY_MAX_AGE_H)),
                  key=lambda e: e["pub"], reverse=True)
    if not todo:
        return 0, 0
    if out_of_time():
        return 0, len(todo)
    batch = todo[:MAX_CLASSIFY]
    recent = [{"speaker": e["speaker"], "headline": (e.get("card") or {}).get("headline", e["titles"][0])}
              for e in evs if e["notified"]]
    data = {"events": [{"key": e["key"], "speaker": e["speaker"], "titles": e["titles"][:3],
                        "desc": (e.get("desc") or "")[:300]} for e in batch], "recent_sent": recent[-30:]}
    out = llm(build_prompt(CLASSIFY_TASK, data), model=MODEL_CLASSIFY, schema=CLASSIFY_SCHEMA, system=SYSTEM)
    done = 0
    keys = {e["key"]: e for e in batch}
    for r in (out or {}).get("results", []):
        ev = keys.get(r.get("key")) if isinstance(r, dict) else None
        if not ev or not isinstance(r.get("confidence"), (int, float)):
            continue
        ev.update(classified=True, relevant=bool(r.get("relevant")),
                  market_moving=bool(r.get("market_moving")),
                  confidence=max(0.0, min(1.0, float(r["confidence"]))),
                  topics=[str(t) for t in r.get("topics") or []][:4],
                  same_as_recent=bool(r.get("same_as_recent")))
        done += 1
    return done, len(todo) - len(batch)


def _cards(state, llm, send, now, out_of_time, save) -> tuple:
    todo = [e for e in state["events"].values() if _passed(e) and not e["notified"]
            and not e["same_as_recent"] and e["card_attempts"] < MAX_CARD_ATTEMPTS
            and now - _ts(e["pub"]) <= timedelta(hours=FRESH_H)]
    sent = 0
    for i, ev in enumerate(todo):
        if i >= MAX_CARDS or out_of_time():
            return sent, len(todo) - i
        if not ev.get("card"):
            data = {"speaker": SPEAKERS[ev["speaker"]]["label"], "titles": ev["titles"][:3],
                    "desc": (ev.get("desc") or "")[:500]}
            card = llm(build_prompt(CARD_TASK, data), model=MODEL_CARD, schema=CARD_SCHEMA, system=SYSTEM)
            if card:
                card = sanitize_card(card, _source_text(ev), ev["titles"][0])
                for k in ("summary", "key_numbers", "checkpoints", "themes", "tickers"):
                    card[k] = card[k][:4 if k == "summary" else 5]
                ev["card"] = card
        if ev.get("card") and send(render_card(ev, SPEAKERS[ev["speaker"]]["label"]), parse_mode="HTML"):
            ev["notified"] = True
            state.setdefault("sent_log", []).append(now.isoformat())
            sent += 1
        else:
            ev["card_attempts"] += 1
        save()
    return sent, 0


def _digest(state, llm, send, now, force) -> bool:
    last = state.get("last_digest_at")
    slot = now.astimezone(KST) if force else due_digest_slot(_ts(last) if last else None, now)
    if not slot:
        return False
    since = _ts(last) if last else now - timedelta(hours=24)
    evs = [e for e in state["events"].values() if e["classified"] and e.get("relevant")
           and _ts(e["first_seen"]) > since]
    if not evs:
        state["last_digest_at"] = now.isoformat()
        return False
    by = {}
    for e in evs:
        by.setdefault(e["speaker"], []).append(e)
    data = {"speakers": [{"speaker": sp, "label": SPEAKERS[sp]["label"],
                          "events": [{"title": e["titles"][0], "topics": e["topics"]} for e in es[:15]]}
                         for sp, es in by.items()]}
    out = llm(build_prompt(DIGEST_TASK, data), model=MODEL_CARD, schema=DIGEST_SCHEMA, system=SYSTEM)
    if not out:
        return False  # 다음 실행에서 재시도
    sections = []
    for s in out.get("sections", []):
        sp = s.get("speaker") if isinstance(s, dict) else None
        if sp in by:
            src = " ".join(_source_text(e) for e in by[sp])
            lines = verify_card_numbers({"summary": [str(x) for x in s.get("lines") or []]}, src)["summary"]
            sections.append({"speaker": sp, "speaker_label": SPEAKERS[sp]["label"], "lines": lines[:3]})
    all_src = " ".join(_source_text(e) for e in evs)
    cps = verify_card_numbers({"summary": [str(x) for x in out.get("checkpoints") or []]}, all_src)["summary"][:5]
    if not send(render_digest(sections, cps, slot), parse_mode="HTML"):
        return False
    state["last_digest_at"] = now.isoformat()
    state["last_digest"] = {"at": slot.isoformat(), "sections": sections, "checkpoints": cps}
    return True


def _write_digest_json(state: dict, now: datetime, deferred: int, out_path: str) -> None:
    cut = now - timedelta(hours=24)
    sent_24h = sum(1 for t in state.get("sent_log", []) if _ts(t) > cut)
    items = []
    for e in sorted(state["events"].values(), key=lambda e: e["first_seen"], reverse=True):
        if not (e["classified"] and e.get("relevant")):
            continue
        c = e.get("card") or {}
        items.append({"key": e["key"], "speaker": e["speaker"], "speaker_label": SPEAKERS[e["speaker"]]["label"],
                      "first_seen": e["first_seen"], "headline": c.get("headline") or e["titles"][0],
                      "summary": c.get("summary", []), "key_numbers": c.get("key_numbers", []),
                      "checkpoints": c.get("checkpoints", []), "themes": c.get("themes", []),
                      "tickers": c.get("tickers", []),
                      "link": safe_link(e.get("official_link")) or next(
                          (u for u in map(safe_link, e["links"]) if u), None),
                      "topics": e["topics"], "confidence": e["confidence"], "notified": e["notified"]})
    content = {"items": items, "last_digest": state.get("last_digest"),
               "stats": {"sent_24h": sent_24h, "deferred": deferred}}
    try:
        prev = json.loads(Path(out_path).read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        prev = None
    if prev and {k: prev.get(k) for k in content} == content and \
            now - _ts(prev["generated_at"]) < timedelta(minutes=HEARTBEAT_MIN):
        return
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    Path(out_path).write_text(json.dumps({"generated_at": now.astimezone(KST).isoformat(), **content},
                                         ensure_ascii=False, indent=1), encoding="utf-8")


def run(now: datetime, *, dry_run=False, force_digest=False, fetch=fetch_feed, llm=None,
        send=send_message, state_dir=None, out_path=OUT_PATH, clock=time.monotonic) -> dict:
    if not dry_run and not all(get_secret(k) for k in SECRETS):
        raise RuntimeError("TELEGRAM_FINANCE_BOT_TOKEN / TELEGRAM_FINANCE_CHAT_ID 없음")
    if dry_run:
        llm, send = dry_llm, (lambda text, parse_mode=None: print(text) or True)
    llm = llm or partial(run_claude_json)
    start = clock()
    out_of_time = lambda: clock() - start > BUDGET_S  # noqa: E731
    state = {} if dry_run else load_state(STATE_NAME, state_dir=state_dir)
    state.setdefault("events", {})
    save = (lambda: None) if dry_run else (lambda: save_state(STATE_NAME, state, state_dir=state_dir))
    fetched, new = _collect(state, fetch, now)
    prune(state, now)
    state["sent_log"] = [t for t in state.get("sent_log", []) if now - _ts(t) < timedelta(hours=48)]
    classified, d1 = _classify(state, llm, out_of_time)
    save()
    sent, d2 = _cards(state, llm, send, now, out_of_time, save)
    digest_sent = False if out_of_time() else _digest(state, llm, send, now, force_digest)
    _write_digest_json(state, now, d1 + d2, out_path)
    save()
    if sum(1 for t in state["sent_log"] if now - _ts(t) < timedelta(hours=24)) > ALERT_WARN_PER_DAY:
        print(f"  [경고] 즉시 알림이 24시간 {ALERT_WARN_PER_DAY}건 초과 — CONF_MIN 상향 검토")
    summary = {"fetched": fetched, "new_events": new, "classified": classified,
               "cards_sent": sent, "deferred": d1 + d2, "digest_sent": digest_sent}
    print(f"[speech_monitor] {now.astimezone(KST):%Y-%m-%d %H:%M} {summary}")
    return summary


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="주요 인사 발언 요약")
    ap.add_argument("--dry-run", action="store_true", help="고정 응답, 전송·상태 저장 없음, JSON만 생성")
    ap.add_argument("--digest", action="store_true", help="정리본 강제 발송")
    ap.add_argument("--alert", metavar="MSG", help="운영 알림 1건(같은 문구는 6시간에 1번)")
    args = ap.parse_args(argv)
    if args.alert:
        send_alert(args.alert)
        return 0
    if not acquire_lock():
        print("[speech_monitor] 이전 실행이 진행 중 — 건너뜀")
        return 0
    try:
        run(datetime.now(timezone.utc), dry_run=args.dry_run, force_digest=args.digest)
    finally:
        release_lock()
    return 0


if __name__ == "__main__":
    sys.exit(main())
