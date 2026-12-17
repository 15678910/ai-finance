"""
시장 고점 신호 모니터
=====================
① S&P 500 대 AI 주도주 7종 바스켓의 52주 고점 대비 낙폭 괴리
② S&P 500 월간 연속 하락 + 과거 같은 길이 연속 하락 뒤 3·6·12개월 수익률

출력: docs/market_top.json · 상태: docs/market_top_state.json (손으로 고치지 않는다)
알림: 연속 하락이 늘거나 끊길 때, 괴리 표시가 켜지거나 꺼질 때만 텔레그램.
설계: docs/superpowers/specs/2026-12-17-market-top-monitor-design.md
🚨 참고 지표. 투자 결정 단독 사용 금지.
"""
import json
import os
import sys
from datetime import date, datetime, timedelta, timezone
from zoneinfo import ZoneInfo

import pandas as pd

from core import fetch_history, load_state, save_state, send_message
from market_top_calc import (divergence, drawdown_pct, losing_streak,
                             month_closes, streak_episodes)

KST = timezone(timedelta(hours=9))
NY = ZoneInfo("America/New_York")
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_FILE = os.path.join(BASE_DIR, "docs", "market_top.json")
STATE_DIR = None          # None → core 기본(docs/)
STATE_NAME = "market_top"  # → market_top_state.json
INDEX = "^GSPC"
BASKET = ["NVDA", "MSFT", "GOOGL", "AMZN", "META", "AVGO", "TSM"]
DASHBOARD = "https://15678910.github.io/ai-finance/"
MAX_CASES = 10
HISTORY_START = pd.Period("1950-01", freq="M")


def _close(data):
    """fetch_history 결과(DataFrame 또는 Series)에서 종가 Series."""
    if data is None:
        return None
    if hasattr(data, "columns"):
        if "Close" not in data.columns:
            return None
        data = data["Close"]
    s = data.dropna()
    return s if len(s) else None


def build_payload(index_daily, members_daily: dict, today: date):
    if index_daily is None or len(index_daily) < 2:
        return None
    index_dd = drawdown_pct(index_daily)
    member_dds = {t: drawdown_pct(s) for t, s in members_daily.items()}
    dd = {"index_dd": index_dd, "nvda_dd": member_dds.get("NVDA"), **divergence(index_dd, member_dds)}

    mclose = month_closes(index_daily, today)
    mclose = mclose[mclose.index >= HISTORY_START]
    monthly = (mclose.pct_change() * 100).dropna()
    months = losing_streak(monthly)
    cur = None
    if len(mclose):
        last_close = float(index_daily.dropna().iloc[-1])
        cur = (last_close / float(mclose.iloc[-1]) - 1) * 100
    hist = streak_episodes(monthly, months or 3, mclose)
    hist["cases"] = hist["cases"][-MAX_CASES:]
    return {
        "updated_at": datetime.now(KST).isoformat(timespec="seconds"),
        "drawdown": dd,
        "streak": {"months": months, "current_month_pct": cur,
                   "last_closed": str(mclose.index[-1]) if len(mclose) else None},
        "history": hist,
    }


def decide_alerts(prev: dict, payload: dict) -> list:
    if not prev or "months" not in prev:
        return []
    events = []
    m_prev, m_now = prev.get("months") or 0, payload["streak"]["months"]
    if m_now > m_prev:
        events.append("streak_up")
    elif m_prev > 0 and m_now == 0:
        events.append("streak_end")
    d_prev, d_now = prev.get("divergence_on"), payload["drawdown"]["divergence_on"]
    if d_prev is not None and d_now is not None and d_prev != d_now:
        events.append("div_on" if d_now else "div_off")
    return events


def _f(x, suffix="%"):
    return "N/A" if x is None else f"{x:+.1f}{suffix}"


def format_alert(events: list, payload: dict) -> str:
    dd, st, hs = payload["drawdown"], payload["streak"], payload["history"]
    lines = ["📉 시장 고점 신호 (참고 지표)"]
    if "streak_up" in events:
        lines.append(f"• S&P 500 {st['months']}개월 연속 하락 (마감 {st['last_closed']})")
    if "streak_end" in events:
        lines.append("• S&P 500 월간 연속 하락이 끊겼습니다")
    if "div_on" in events:
        lines.append("• ⚠ 2000년형 괴리: 지수는 버티고 AI 주도주가 먼저 빠지는 중")
    if "div_off" in events:
        lines.append("• 2000년형 괴리 해제")
    lines.append(f"낙폭(52주 고점 대비): S&P {_f(dd['index_dd'])} · NVDA {_f(dd['nvda_dd'])} · "
                 f"AI 바스켓({dd['basket_n']}종) {_f(dd['basket_dd'])} · 괴리 {_f(dd['gap_pp'], '%p')}")
    s = hs["summary"]
    if s["n"]:
        lines.append(f"1950년 이후 {hs['min_len']}개월+ 연속 하락 {s['n']}건 → "
                     f"12개월 뒤 중앙값 {_f(s['fwd_12m']['median'])}"
                     + ("" if s["fwd_12m"]["pos_ratio"] is None
                        else f", 상승 {s['fwd_12m']['pos_ratio'] * 100:.0f}%"))
    lines.append("매매 지시가 아닌 참고 지표입니다.")
    lines.append(f"대시보드: {DASHBOARD}")
    return "\n".join(lines)


def market_today(now=None) -> date:
    """뉴욕 기준 날짜. KST로 보면 미국 월말 장중에 다음 달로 넘어가 미완성 봉을 '마감'으로 센다."""
    now = now or datetime.now(timezone.utc)
    return now.astimezone(NY).date()


def next_state(prev: dict, payload: dict, events: list, sent: bool) -> dict:
    """발송 실패면 상태를 그대로 두어 다음 실행에서 재시도. 괴리 판정 보류(None)는 이전 값을 유지."""
    if events and not sent:
        return dict(prev)
    div = payload["drawdown"]["divergence_on"]
    if div is None:
        div = (prev or {}).get("divergence_on")
    return {"months": payload["streak"]["months"], "divergence_on": div}


def main() -> int:
    today = market_today()
    index_daily = _close(fetch_history(INDEX, period="max"))
    members = {}
    for t in BASKET:
        s = _close(fetch_history(t, period="2y"))
        if s is not None:
            members[t] = s
    payload = build_payload(index_daily, members, today)
    if payload is None:
        print("market_top: S&P 500 데이터 없음 — 기존 파일 유지")
        return 1
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)

    prev = load_state(STATE_NAME, default={}, state_dir=STATE_DIR)
    events = decide_alerts(prev, payload)
    sent = bool(send_message(format_alert(events, payload))) if events else True
    if not sent:
        print("market_top: 텔레그램 발송 실패 — 상태 유지, 다음 실행에서 재시도")
    save_state(STATE_NAME, next_state(prev, payload, events, sent), state_dir=STATE_DIR)
    print(f"market_top: streak={payload['streak']['months']} "
          f"div={payload['drawdown']['divergence_on']} events={events}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
