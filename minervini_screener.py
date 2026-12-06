"""
미너비니 스크리너 — 트렌드 템플릿(8조건) + VCP(변동성 축소 패턴) + 손절·리스크 제안
==============================================================================
마크 미너비니의 SEPA 접근을 한국 시장(시총 상위 800)에 규칙으로 옮긴 것.

트렌드 템플릿 (8조건, 전부 통과해야 '2단계 상승 국면'):
  1 주가 > 150일선 and 주가 > 200일선        2 150일선 > 200일선
  3 200일선이 최소 1개월 상승(이상적 4~5개월) 4 50일선 > 150일선 > 200일선
  5 주가 > 50일선                             6 주가 ≥ 52주 저가 × 1.3
  7 주가 ≥ 52주 고가 × 0.75                   8 상대강도(RS) 순위 ≥ 70
  RS 는 IBD 등급이 없으므로 유니버스 안에서 3·6·9·12개월 수익률 가중(0.4/0.2/0.2/0.2) 백분위.

VCP 체크리스트 (일봉 지그재그로 수축 구간 검출):
  • 베이스 기간 ≥ 15거래일(3주) — 60거래일 창 안
  • 수축 2~4회, 고점 대비 하락폭이 차례로 작아질 것(예 20% → 10% → 5%)
  • 마지막 수축 ≤ 10% (이상적 ≤ 5%)
  • 마지막 수축 구간 평균 거래량 < 50일 평균(건조), 돌파일 거래량 ≥ 평균 1.5배
  • 피벗 = 마지막 수축이 시작된 고점. 현재가가 피벗 아래 5% 이내면 '셋업', 피벗 위 돌파 + 거래량이면 '돌파'
  점수 100 = 수축 축소 25 + 마지막 폭 25 + 거래량 건조 25 + 피벗 근접 25 → 60 이상 통과

리스크 규칙 (표시만, 주문 없음):
  • 손절 = max(마지막 수축 저점, 피벗 × 0.92)  → 피벗 대비 리스크 % (7~8% 이내 권장)
  • 목표 = 피벗 + 2 × (피벗 − 손절) (손익비 2:1)
  • 포지션 = 계좌 × 1% ÷ (매수가 − 손절가)  (계좌 1% 리스크)
  • 시장폭 게이트 차단 중에는 모든 목록을 '관찰용'으로만 표시

데이터: docs/stock_charts.json (60일 OHLCV + 이전 종가), docs/market_breadth.json (종목 정보·게이트). 네트워크 없음.
출력: docs/minervini.json
"""

import json
import os
import sys
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
KST = timezone(timedelta(hours=9))
CHART_FILE = os.path.join(BASE_DIR, "docs", "stock_charts.json")
BREADTH_FILE = os.path.join(BASE_DIR, "docs", "market_breadth.json")
OUTPUT_FILE = os.path.join(BASE_DIR, "docs", "minervini.json")
PRICE_DEC = 0                      # 손절·목표가 반올림 자릿수 — 한국 0(원), 미국 2(달러·센트)
MARKET_LABEL = "한국"

# 해외(미국) 모드: us_breadth.py 가 만든 us_stock_charts.json·us_breadth.json 을 읽어 minervini_us.json 을 쓴다
US_FILES = {"CHART_FILE": os.path.join(BASE_DIR, "docs", "us_stock_charts.json"), "BREADTH_FILE": os.path.join(BASE_DIR, "docs", "us_breadth.json"),
            "OUTPUT_FILE": os.path.join(BASE_DIR, "docs", "minervini_us.json"), "PRICE_DEC": 2, "MARKET_LABEL": "미국"}


def use_market(market):
    """'us' 면 미국 파일·소수점으로 모듈 설정을 바꾼다 (테스트·main 공용)."""
    g = globals()
    if market == "us":
        g.update(US_FILES)
    return market

RS_WEIGHTS = ((63, 0.4), (126, 0.2), (189, 0.2), (252, 0.2))
MIN_BASE_DAYS = 15
VCP_PASS = 60
TOP_N = 60


# ====================================================================
# 지표 도우미
# ====================================================================
def sma(vals, n, end=None):
    end = len(vals) if end is None else end
    if end < n or n <= 0:
        return None
    seg = vals[end - n:end]
    return sum(seg) / n


def pct(a, b):
    return (a / b - 1) * 100 if a is not None and b else None


# ====================================================================
# 트렌드 템플릿
# ====================================================================
def rs_raw(closes):
    """가중 수익률 (RS 원점수). 12개월 이력이 없으면 있는 기간만 가중 재분배."""
    n = len(closes)
    num, den = 0.0, 0.0
    for look, w in RS_WEIGHTS:
        if n > look and closes[-1 - look] > 0:
            num += w * (closes[-1] / closes[-1 - look] - 1)
            den += w
    return num / den if den else None


def rs_ranks(raw_by_code):
    """{code: raw} → {code: 1~99 백분위}. 같은 값은 같은 순위(그룹의 가장 높은 위치)."""
    items = [(c, r) for c, r in raw_by_code.items() if r is not None]
    items.sort(key=lambda x: x[1])
    n = len(items)
    out = {}
    i = 0
    while i < n:
        j = i
        while j + 1 < n and items[j + 1][1] == items[i][1]:
            j += 1
        rank = max(1, min(99, int(round((j + 1) / n * 99)))) if n else None
        for k in range(i, j + 1):
            out[items[k][0]] = rank
        i = j + 1
    return out


def trend_template(closes, rs_rank):
    """8조건 평가 → {"passed": n, "all": bool, "criteria": [{key,label,ok,detail}], "ma": {...}}.
    200일선을 만들 수 없으면(이력 < 200) 전부 미충족 처리 — 짧은 이력으로 52주 조건만 통과하는 착시를 막는다."""
    if len(closes) < 200:
        labels = ["주가 > 150일선·200일선", "150일선 > 200일선", "200일선 1개월+ 상승", "50일선 > 150일선 > 200일선", "주가 > 50일선",
                  "52주 저가 대비 +30% 이상", "52주 고가 대비 -25% 이내", "RS 순위 ≥ 70"]
        return {"passed": 0, "all": False, "criteria": [{"key": f"c{i}", "label": lab, "ok": False, "detail": f"이력 {len(closes)}일 < 200"} for i, lab in enumerate(labels)],
                "ma": {"ma50": None, "ma150": None, "ma200": None, "hi52": None, "lo52": None, "ma200_months_up": 0, "ma200_4m_rising": False}}
    c = closes[-1] if closes else None
    ma50, ma150, ma200 = sma(closes, 50), sma(closes, 150), sma(closes, 200)
    ma200_1m = sma(closes, 200, end=len(closes) - 21)
    ma200_4m = sma(closes, 200, end=len(closes) - 84)
    hi52 = max(closes[-252:]) if closes else None
    lo52 = min(closes[-252:]) if closes else None
    months_up = 0
    for m in range(1, 6):
        prev = sma(closes, 200, end=len(closes) - 21 * m)
        if prev is not None and ma200 is not None and ma200 > prev:
            months_up = m
        else:
            break
    crit = [
        ("above150_200", "주가 > 150일선·200일선", (c is not None and ma150 is not None and ma200 is not None and c > ma150 and c > ma200),
         f"150일선 대비 {pct(c, ma150):+.1f}% · 200일선 대비 {pct(c, ma200):+.1f}%" if ma150 and ma200 else "이력 부족"),
        ("ma150_gt_200", "150일선 > 200일선", (ma150 is not None and ma200 is not None and ma150 > ma200),
         f"{pct(ma150, ma200):+.1f}%" if ma150 and ma200 else "이력 부족"),
        ("ma200_rising", "200일선 1개월+ 상승", (ma200 is not None and ma200_1m is not None and ma200 > ma200_1m),
         f"{months_up}개월 연속 상승" if ma200_1m else "이력 부족"),
        ("ma50_gt_150_200", "50일선 > 150일선 > 200일선", (ma50 is not None and ma150 is not None and ma200 is not None and ma50 > ma150 > ma200),
         f"50일선 {ma50:,.0f} · 150일선 {ma150:,.0f} · 200일선 {ma200:,.0f}" if ma50 and ma150 and ma200 else "이력 부족"),
        ("above50", "주가 > 50일선", (c is not None and ma50 is not None and c > ma50), f"{pct(c, ma50):+.1f}%" if ma50 else "이력 부족"),
        ("above_low52", "52주 저가 대비 +30% 이상", (c is not None and lo52 and c >= lo52 * 1.3), f"저가 대비 {pct(c, lo52):+.1f}%" if lo52 else "—"),
        ("near_high52", "52주 고가 대비 -25% 이내", (c is not None and hi52 and c >= hi52 * 0.75), f"고가 대비 {pct(c, hi52):+.1f}%" if hi52 else "—"),
        ("rs70", "RS 순위 ≥ 70", (rs_rank is not None and rs_rank >= 70), f"RS {rs_rank}" if rs_rank is not None else "산출 불가"),
    ]
    out = [{"key": k, "label": lab, "ok": bool(ok), "detail": det} for k, lab, ok, det in crit]
    return {"passed": sum(1 for x in out if x["ok"]), "all": all(x["ok"] for x in out), "criteria": out,
            "ma": {"ma50": ma50, "ma150": ma150, "ma200": ma200, "hi52": hi52, "lo52": lo52, "ma200_months_up": months_up,
                   "ma200_4m_rising": (ma200 is not None and ma200_4m is not None and ma200 > ma200_4m)}}


# ====================================================================
# VCP
# ====================================================================
def zigzag_contractions(h, l, c, start, min_rebound=0.03, min_pullback=0.02):
    """start(베이스 고점 인덱스)부터 고점→저점 구간(수축)을 찾는다. 반환 [{hi_i, lo_i, high, low, depth_pct}] + 진행 중 상태."""
    legs = []
    n = len(c)
    mode = "down"
    ref_hi_i, ref_hi = start, h[start]
    cur_lo_i, cur_lo = start, l[start]
    cur_hi_i, cur_hi = start, h[start]
    for j in range(start + 1, n):
        if mode == "down":
            if l[j] < cur_lo:
                cur_lo_i, cur_lo = j, l[j]
            depth = (ref_hi - cur_lo) / ref_hi if ref_hi else 0
            rebound_need = max(min_rebound, depth * 0.35)
            if c[j] >= cur_lo * (1 + rebound_need) and j > cur_lo_i:
                legs.append({"hi_i": ref_hi_i, "lo_i": cur_lo_i, "high": ref_hi, "low": cur_lo, "depth_pct": round(depth * 100, 2)})
                mode = "up"
                cur_hi_i, cur_hi = j, h[j]
        else:
            if h[j] > cur_hi:
                cur_hi_i, cur_hi = j, h[j]
            if l[j] <= cur_hi * (1 - min_pullback) and j > cur_hi_i:
                mode = "down"
                ref_hi_i, ref_hi = cur_hi_i, cur_hi
                cur_lo_i, cur_lo = j, l[j]
    # 진행 중인 하락 구간(아직 반등 확인 전)도 마지막 수축 후보로 포함
    if mode == "down" and cur_lo_i > ref_hi_i:
        depth = (ref_hi - cur_lo) / ref_hi if ref_hi else 0
        legs.append({"hi_i": ref_hi_i, "lo_i": cur_lo_i, "high": ref_hi, "low": cur_lo, "depth_pct": round(depth * 100, 2), "open": True})
    return legs


def vcp_analyze(d):
    """d = {o,h,l,c,v} (60일). → VCP 점수와 근거."""
    h, l, c, v = d["h"], d["l"], d["c"], d["v"]
    n = len(c)
    if n < 20:
        return {"valid": False, "reason": "일봉 부족"}
    i0 = max(range(n - 1), key=lambda i: h[i])            # 베이스 고점 = 창 안 최고가 (오늘은 제외 — 오늘 신고가면 돌파일)
    base_days = n - 1 - i0
    legs = zigzag_contractions(h, l, c, i0)
    depths = [x["depth_pct"] for x in legs]
    contracting = len(depths) >= 2 and all(depths[i + 1] < depths[i] for i in range(len(depths) - 1))
    last = legs[-1] if legs else None
    pivot = last["high"] if last else h[i0]
    last_low = last["low"] if last else None
    avg50 = sum(v[-50:]) / len(v[-50:]) if v else 0
    if last and avg50:
        seg = v[last["hi_i"]:]
        dry = (sum(seg) / len(seg)) / avg50 if seg else None
    else:
        dry = None
    close = c[-1]
    dist = (pivot - close) / pivot * 100 if pivot else None       # 양수 = 피벗 아래
    breakout = bool(pivot and close > pivot and v[-1] >= 1.5 * avg50 and (n < 2 or c[-2] <= pivot))
    extended = bool(dist is not None and dist < -5 and not breakout)   # 피벗을 이미 5% 넘게 지나침 — 돌파 후 확장, 진입 자리 아님
    # 점수
    s_contract = 25 if contracting else (10 if len(depths) == 1 else 0)
    ld = depths[-1] if depths else None
    s_last = 0 if ld is None else 25 if ld <= 5 else 15 if ld <= 10 else 5 if ld <= 15 else 0
    s_dry = 0 if dry is None else 25 if dry <= 0.6 else 15 if dry <= 0.85 else 8 if dry <= 1.0 else 0
    s_near = 0
    if dist is not None:
        if breakout or (dist < 0 and dist > -5):
            s_near = 25
        elif 0 <= dist <= 5:
            s_near = 25
        elif 5 < dist <= 10:
            s_near = 12
    score = s_contract + s_last + s_dry + s_near
    valid = base_days >= MIN_BASE_DAYS and len(depths) >= 1
    stop = max(last_low, pivot * 0.92) if last_low else (pivot * 0.92 if pivot else None)
    risk_pct = (pivot - stop) / pivot * 100 if pivot and stop else None
    target = pivot + 2 * (pivot - stop) if pivot and stop else None
    return {"valid": valid, "score": score if valid else 0, "pass": bool(valid and score >= VCP_PASS and not extended),
            "base_days": base_days, "base_high_date_idx": i0, "contractions": depths, "n_contractions": len(depths),
            "contracting": contracting, "last_depth_pct": ld, "dry_up_ratio": round(dry, 2) if dry is not None else None,
            "pivot": pivot, "dist_to_pivot_pct": round(dist, 2) if dist is not None else None, "breakout": breakout, "extended": extended,
            "stop": (round(stop, PRICE_DEC) if PRICE_DEC else round(stop)) if stop else None, "risk_pct": round(risk_pct, 2) if risk_pct is not None else None,
            "target_2r": (round(target, PRICE_DEC) if PRICE_DEC else round(target)) if target else None,
            "parts": {"contracting": s_contract, "last_depth": s_last, "dry_up": s_dry, "near_pivot": s_near},
            "reason": "" if valid else (f"베이스 {base_days}일 < {MIN_BASE_DAYS}일" if base_days < MIN_BASE_DAYS else "수축 구간 없음")}


# ====================================================================
# 스크리닝
# ====================================================================
def screen(charts, info_by_code):
    """charts {code: {d,o,h,l,c,v,cpre}}, info {code: {name, market, mcap_b}} → 결과 dict."""
    def is_halted(d):
        v5, c5 = (d.get("v") or [])[-5:], (d.get("c") or [])[-5:]
        return len(v5) == 5 and (all(x == 0 for x in v5) or len(set(c5)) == 1)
    halted = [code for code, d in charts.items() if d.get("c") and is_halted(d)]
    closes_all = {code: (d.get("cpre") or []) + d["c"] for code, d in charts.items() if d.get("c") and code not in halted}
    ranks = rs_ranks({code: rs_raw(cl) for code, cl in closes_all.items()})   # RS 백분위는 거래정지 종목을 뺀 유니버스 기준
    rows = []
    for code, d in charts.items():
        if code not in closes_all:
            continue
        info = info_by_code.get(code, {})
        tt = trend_template(closes_all[code], ranks.get(code))
        vcp = vcp_analyze(d)
        close = d["c"][-1]
        rows.append({"code": code, "name": info.get("name", code), "market": info.get("market"), "mcap_b": info.get("mcap_b"),
                     "close": close, "date": d["d"][-1] if d.get("d") else None,
                     "rs": ranks.get(code), "tt_passed": tt["passed"], "tt_all": tt["all"], "tt_fail": [x["label"] for x in tt["criteria"] if not x["ok"]],
                     "ma200_months_up": tt["ma"]["ma200_months_up"], "hi52": tt["ma"]["hi52"], "lo52": tt["ma"]["lo52"],
                     "vcp": vcp})
    template_pass = sorted([r for r in rows if r["tt_all"]], key=lambda r: (-(r["rs"] or 0), -(r["vcp"].get("score") or 0)))
    near = sorted([r for r in rows if not r["tt_all"] and r["tt_passed"] >= 6], key=lambda r: (-r["tt_passed"], -(r["rs"] or 0)))
    setups = sorted([r for r in rows if r["tt_passed"] >= 7 and r["vcp"].get("pass")], key=lambda r: (-r["vcp"]["score"], -(r["rs"] or 0)))
    breakouts = [r for r in setups if r["vcp"].get("breakout")]
    counts = {"universe": len(rows), "halted_excluded": len(halted), "template_pass": len(template_pass), "near": len(near), "setups": len(setups), "breakouts": len(breakouts),
              "tt_hist": {str(k): sum(1 for r in rows if r["tt_passed"] == k) for k in range(9)}}
    return {"counts": counts, "halted": halted, "template_pass": template_pass[:TOP_N], "near": near[:TOP_N], "setups": setups[:TOP_N], "breakouts": breakouts[:TOP_N]}


CRITERIA_DOC = [
    "① 주가 > 150일선, 주가 > 200일선", "② 150일선 > 200일선", "③ 200일선이 최소 1개월 상승 (4~5개월이면 이상적)",
    "④ 50일선 > 150일선 > 200일선", "⑤ 주가 > 50일선", "⑥ 주가가 52주 저가 대비 30% 이상 위",
    "⑦ 주가가 52주 고가 대비 25% 이내", "⑧ 상대강도(RS) 순위 70 이상 (유니버스 내 3·6·9·12개월 수익률 가중 백분위)",
]
VCP_DOC = [
    "패턴 형성 기간: 3~10주 (최소 15거래일). 60거래일 창 안의 최고가를 베이스 시작점으로 본다",
    "수축 횟수: 2~4회. 고점 대비 하락폭이 차례로 작아져야 한다 (예 20% → 10% → 5%)",
    "마지막 수축: 10% 이내 (5% 이내면 이상적). 이 구간의 고점이 피벗",
    "거래량: 마지막 수축 구간 평균 거래량이 50일 평균 아래로 마를 것 (0.6배 이하면 만점)",
    "돌파 확인: 종가가 피벗을 넘고 거래량이 50일 평균의 1.5배 이상이면 '돌파'",
    "점수 = 수축 축소 25 + 마지막 폭 25 + 거래량 건조 25 + 피벗 근접 25, 60점 이상 통과",
]
RISK_DOC = [
    "손절 = max(마지막 수축 저점, 피벗 × 0.92). 피벗 대비 7~8%를 넘으면 셋업이 느슨한 것",
    "목표 = 피벗 + 2 × (피벗 − 손절) → 손익비 2:1. 1차 익절 후 손절선을 본전으로 올린다",
    "포지션 크기 = 계좌 × 1% ÷ (매수가 − 손절가). 예: 계좌 1억, 매수 50,000, 손절 46,500 → 1,000,000 ÷ 3,500 ≈ 285주",
    "시장폭 게이트가 '차단'이면 신규 진입하지 않는다 (미너비니: 약세장에서는 현금)",
    "돌파 후 피벗 아래로 종가 마감하면 실패 돌파 — 손절선과 무관하게 정리 검토",
]


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    if "--market" in argv:
        use_market(argv[argv.index("--market") + 1])
    now = datetime.now(KST)
    print("=" * 60)
    print(f"  미너비니 스크리너 (트렌드 템플릿 + VCP) — {MARKET_LABEL}")
    print(f"  KST: {now:%Y-%m-%d %H:%M:%S}")
    print("=" * 60)
    try:
        with open(CHART_FILE, encoding="utf-8") as f:
            charts = json.load(f)
    except Exception as e:
        print(f"  [FAIL] 차트 데이터 없음: {type(e).__name__}: {e}")
        return 1
    breadth = {}
    try:
        with open(BREADTH_FILE, encoding="utf-8") as f:
            breadth = json.load(f)
    except Exception as e:
        print(f"  [WARN] market_breadth.json 없음: {e}")
    info = {s["code"]: s for s in (breadth.get("stocks") or [])}
    res = screen(charts, info)
    c = res["counts"]
    gate = {"open": (breadth.get("gate") or {}).get("open"), "score": breadth.get("score"), "grade": breadth.get("grade")}
    print(f"  유니버스 {c['universe']} · 템플릿 통과 {c['template_pass']} · 근접(6~7) {c['near']} · VCP 셋업 {c['setups']} · 돌파 {c['breakouts']} · 게이트 {'열림' if gate['open'] else '차단' if gate['open'] is False else '?'}")
    for r in res["setups"][:5]:
        v = r["vcp"]
        print(f"    {r['name'][:14]:14} 템플릿 {r['tt_passed']}/8 RS {r['rs']} VCP {v['score']} 수축 {'→'.join(f'{x:.0f}%' for x in v['contractions'])} 피벗 {v['pivot']:,} 손절 {v['stop']:,}")
    as_of = max((d["d"][-1] for d in charts.values() if d.get("d")), default=now.strftime("%Y-%m-%d"))
    out = {
        "generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "as_of": as_of,
        "gate": gate, "gate_blocked": gate["open"] is False, "market": MARKET_LABEL, "price_dec": PRICE_DEC,
        "counts": c, "setups": res["setups"], "breakouts": res["breakouts"], "template_pass": res["template_pass"], "near": res["near"],
        "docs": {"criteria": CRITERIA_DOC, "vcp": VCP_DOC, "risk": RISK_DOC},
        "note": ("규칙 기반 근사: VCP 검출은 일봉 지그재그 휴리스틱이라 사람이 차트로 확인하는 것을 대신하지 못한다. "
                 "RS 는 IBD 등급이 아니라 유니버스 내 백분위. 펀더멘털(이익 가속)은 아직 포함하지 않음. 매수 추천이 아니다."),
    }
    os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    print(f"[OK] {OUTPUT_FILE}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
