"""EWY(한국 ETF) 등락률 — 분배락을 걷어낸 값.

2026-12-15 EWY 는 주당 $16.08 분배금이 빠져 -14.45%로 찍혔지만 실제 변동은 -2.92%였다
(같은 날 FLKR -2.86%). 게다가 yfinance fast_info.previous_close 는 시간외 가격(141.04)을
전일 종가로 줘서 -15.4%로 보였다. 그래서 EWY 는 일봉 종가와 분배금으로 직접 계산한다.

분배금 출처 순서
  1) Yahoo 일봉의 Dividends — 분배락 당일에는 아직 안 올라오는 일이 있다(2026-12-16 확인)
  2) EWY 가 FLKR 보다 1.5%p 넘게 뒤지면 iShares 공식 분배 표에서 그날 분배락을 찾는다
     (최근 3년 750일 중 이 조건에 걸린 날은 2026-12-15 하루뿐)
  3) 표에서도 못 찾으면 단순 등락률을 그대로 두고 '미확인'으로 표시한다 — 실제 급락을 가리지 않기 위해서다.
     시초가 예측은 미확인 EWY 를 빼고 선물만 쓴다
"""

import math
import re
import urllib.request
from datetime import datetime

ISHARES_EWY = "https://www.ishares.com/us/products/239681/ishares-msci-south-korea-etf"
LAG_PP = 1.5
MAX_BYTES = 8_000_000
_D = r"([A-Z][a-z]{2} \d{1,2}, \d{4})"
_ROW = re.compile(_D + r" " + _D + r" " + _D + r" \$ ?(\d{1,4}\.\d{2,8})")


def last_session(hist):
    """일봉 DataFrame(auto_adjust=False) → 마지막 봉 {date, close, prev, dist}. 값이 모자라면 None."""
    if hist is None or len(hist) == 0:
        return None
    h = hist.dropna(subset=["Close"])
    if len(h) < 2:
        return None
    close, prev = float(h["Close"].iloc[-1]), float(h["Close"].iloc[-2])
    dist = float(h["Dividends"].iloc[-1]) if "Dividends" in h else 0.0
    if not (math.isfinite(close) and math.isfinite(prev)) or close <= 0 or prev <= 0:
        return None
    return {"date": h.index[-1].strftime("%Y-%m-%d"), "close": close, "prev": prev,
            "dist": dist if math.isfinite(dist) and dist > 0 else 0.0}


def chg(s, dist=None):
    return ((s["close"] + (s["dist"] if dist is None else dist)) / s["prev"] - 1) * 100


def parse_distribution(html, ex_date):
    """iShares 분배 표(기준일·분배락일·지급일·총액)에서 ex_date(YYYY-MM-DD)의 총액. 없으면 None."""
    text = re.sub(r"\s+", " ", re.sub(r"<[^>]*>", " ", html).replace("&nbsp;", " "))
    for m in _ROW.finditer(text):
        try:
            if datetime.strptime(m.group(2), "%b %d, %Y").strftime("%Y-%m-%d") == ex_date:
                return float(m.group(4))
        except ValueError:
            continue
    return None


def fetch_ishares_html():
    req = urllib.request.Request(ISHARES_EWY, headers={"User-Agent": "Mozilla/5.0 (compatible; ai-finance-dashboard)"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return resp.read(MAX_BYTES).decode("utf-8", "replace")


def ewy_change(ewy, flkr, get_html=fetch_ishares_html, log=print):
    """→ {current, previous, change_pct, raw_change_pct, distribution, ex_dividend}. ewy 가 없으면 None.

    ex_dividend: None(분배락 아님) | "confirmed"(분배금 반영) | "unconfirmed"(FLKR 과 크게 벌어졌는데 분배금을 못 찾음)
    """
    if not ewy:
        return None
    raw = chg(ewy, 0.0)
    out = {"current": ewy["close"], "previous": ewy["prev"], "raw_change_pct": raw,
           "change_pct": chg(ewy), "distribution": ewy["dist"] or None,
           "ex_dividend": "confirmed" if ewy["dist"] else None, "flkr_change_pct": None}
    if ewy["dist"] or not flkr or flkr["date"] != ewy["date"]:
        return out
    ref = chg(flkr)
    if raw >= ref - LAG_PP:
        return out
    try:
        dist = parse_distribution(get_html(), ewy["date"])
    except Exception as e:
        log(f"  [WARN] iShares 분배 표 조회 실패: {type(e).__name__}")
        dist = None
    # 금액을 더했을 때 FLKR 과 맞아야 인정한다 — 표를 잘못 읽은 값이 그대로 나가지 않게
    if dist and abs(chg(ewy, dist) - ref) <= LAG_PP:
        out.update(change_pct=chg(ewy, dist), distribution=dist, ex_dividend="confirmed")
    else:
        out.update(ex_dividend="unconfirmed", flkr_change_pct=ref)
    return out
