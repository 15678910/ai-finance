"""거래량 돌파 규칙 (순수 함수). 같은 규칙의 브라우저 판: docs/volume_picks_view.js

baseline(): 마지막 봉까지의 일봉 → '다음 거래일'을 판정할 기준값
judge():    기준값 + 그날 봉 → 1단계 거래량 · 2단계 캔들 · 4단계 이평선 판정과 회피 사유
classify(): judge 결과 + 그날 수급(3단계) → 확정 · 대기 · 회피
"""
VOL_X = 2.0          # 전일 및 20일 평균 대비
WICK_OK = 0.30       # 윗꼬리 / 고저폭
WICK_BAD = 0.50
DIST_MAX = 1.15      # 20일선 대비 이격
SURGE_5D = 1.20
MIN_BARS = 60


def baseline(h, c, v, dates):
    """h·v·dates 는 최근 봉(최대 60개), c 는 그보다 긴 종가열. 모두 오래된 순."""
    if len(c) < MIN_BARS or len(v) < 20 or not v[-1] or any(not x or x <= 0 for x in c[-MIN_BARS:]):
        return None
    v20 = sum(x or 0 for x in v[-20:]) / 20
    k = max(range(len(v)), key=lambda i: v[i] or 0)
    return {"s19": sum(c[-19:]), "s59": sum(c[-59:]), "c1": c[-1], "m20": sum(c[-20:]) / 20, "m60": sum(c[-60:]) / 60,
            "v20": v20, "v1": v[-1], "c5": c[-5], "pk": h[k], "pkd": dates[k]}


def judge(b, o, h, l, c, v):
    if not b or not all(x and x > 0 for x in (o, h, l, c, v)):
        return None
    m20, m60 = (b["s19"] + c) / 20, (b["s59"] + c) / 60
    rng = h - l
    wick = (h - max(o, c)) / rng if rng > 0 else 0.0
    vol_x, prev_x = v / b["v20"], v / b["v1"]
    lines = [n for n, before, now in ((20, b["m20"], m20), (60, b["m60"], m60)) if b["c1"] <= before and c > now]
    dist, surge = c / m20, c / b["c5"]
    avoid = []
    if vol_x >= VOL_X:
        if c < o and wick >= WICK_BAD:
            avoid.append("대량 거래에 윗꼬리가 긴 음봉")
        if dist >= DIST_MAX or surge >= SURGE_5D:
            avoid.append(f"이미 급등 (20일선 대비 {(dist - 1) * 100:+.0f}%, 5일 {(surge - 1) * 100:+.0f}%)")
    signal = vol_x >= VOL_X and prev_x >= VOL_X and c > o and wick <= WICK_OK and bool(lines) and not avoid
    return {"signal": signal, "avoid": avoid, "vol_x": round(vol_x, 2), "vol_prev_x": round(prev_x, 2), "lines": lines,
            "dist20": round((dist - 1) * 100, 1), "wick": round(wick * 100), "broke_peak": c > b["pk"]}


def classify(j, f, i, p):
    """f·i·p = 외국인·기관·개인 순매수. (분류|None, 회피 사유)"""
    why = list(j["avoid"])
    if j["vol_x"] >= VOL_X and f < 0 and i < 0 and p > 0:
        why.append("개인만 순매수, 외국인·기관 동반 순매도")
    if why:
        return "avoid", why
    if not j["signal"]:
        return None, []
    return ("confirmed" if f > 0 or i > 0 else "waiting"), []
