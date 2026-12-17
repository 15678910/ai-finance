"""
시장 고점 신호 계산 (네트워크 없음)
====================================
① 지수 대 AI 주도주 낙폭 괴리 — 2000년형 "지수는 버티고 주도주가 먼저 무너짐"
② S&P 500 월간 연속 하락과 과거 같은 길이 연속 하락 뒤 3·6·12개월 수익률

설계: docs/superpowers/specs/2026-12-17-market-top-monitor-design.md
🚨 참고 지표. 투자 결정 단독 사용 금지.
"""
from datetime import date
from statistics import median
from typing import Optional

import pandas as pd

WINDOW = 252             # 52주 거래일
DIV_GAP_PP = -15.0       # 바스켓 낙폭 − 지수 낙폭이 이 값 이하
IDX_DD_MAX_PCT = -10.0   # 그리고 지수 낙폭이 이 값보다 얕을 때 괴리
MIN_BASKET = 4           # 바스켓 종목이 이보다 적으면 판정 보류
FWD = (3, 6, 12)


def drawdown_pct(closes: Optional[pd.Series], window: int = WINDOW) -> Optional[float]:
    """마지막 종가 / 최근 window개 최고 종가 − 1 (%)."""
    if closes is None:
        return None
    s = pd.Series(closes).dropna()
    if len(s) < 2:
        return None
    peak = float(s.iloc[-window:].max())
    if peak <= 0:
        return None
    return (float(s.iloc[-1]) / peak - 1) * 100


def divergence(index_dd: Optional[float], member_dds: dict) -> dict:
    vals = [float(v) for v in member_dds.values() if v is not None]
    n = len(vals)
    out = {"basket_dd": None, "basket_n": n, "gap_pp": None, "divergence_on": None}
    if n < MIN_BASKET:
        return out
    basket = sum(vals) / n
    out["basket_dd"] = basket
    if index_dd is None:
        return out
    gap = basket - index_dd
    out["gap_pp"] = gap
    out["divergence_on"] = bool(gap <= DIV_GAP_PP and index_dd > IDX_DD_MAX_PCT)
    return out


def month_closes(daily_closes: pd.Series, today: date) -> pd.Series:
    """월말 종가(Period 'M' 인덱스). today가 속한 진행 중인 달은 뺀다."""
    s = pd.Series(daily_closes).dropna()
    idx = pd.DatetimeIndex(s.index)
    if idx.tz is not None:
        idx = idx.tz_localize(None)
    m = s.groupby(idx.to_period("M")).last()
    return m[m.index < pd.Period(today, freq="M")]


def monthly_returns(daily_closes: pd.Series, today: date) -> pd.Series:
    return (month_closes(daily_closes, today).pct_change() * 100).dropna()


def losing_streak(monthly: pd.Series) -> int:
    n = 0
    for v in reversed(list(monthly)):
        if v < 0:
            n += 1
        else:
            break
    return n


def _runs(monthly: pd.Series):
    """연속 음수 구간 [(시작 Period, 끝 Period, 길이)]."""
    runs, start, length, prev = [], None, 0, None
    for p, v in monthly.items():
        if v < 0:
            if length == 0:
                start = p
            length += 1
        elif length:
            runs.append((start, prev, length))
            length = 0
        prev = p
    if length:
        runs.append((start, prev, length))
    return runs


def _stats(xs: list) -> dict:
    xs = [x for x in xs if x is not None]
    if not xs:
        return {"median": None, "pos_ratio": None}
    return {"median": median(xs), "pos_ratio": sum(1 for x in xs if x > 0) / len(xs)}


def streak_episodes(monthly: pd.Series, min_len: int, month_close: pd.Series) -> dict:
    """길이 ≥ min_len 연속 하락 구간마다, min_len번째 달 말 기준 3·6·12개월 뒤 수익률(%)."""
    cases = []
    for start, end, length in _runs(monthly):
        if length < min_len:
            continue
        ref = start + (min_len - 1)
        base = month_close.get(ref)
        case = {"start": str(start), "end": str(end), "length": length}
        for k in FWD:
            fut = month_close.get(ref + k)
            case[f"fwd_{k}m"] = (float(fut) / float(base) - 1) * 100 if base and fut is not None else None
        cases.append(case)
    summary = {"n": len(cases)}
    for k in FWD:
        summary[f"fwd_{k}m"] = _stats([c[f"fwd_{k}m"] for c in cases])
    return {"min_len": min_len, "cases": cases, "summary": summary}
