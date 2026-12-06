"""
미국 시장폭 게이트 — S&P 500 + 나스닥 100 구성종목 이동평균 폭 + S&P/나스닥 반등 기준선 + 모멘텀 연속
=====================================================================================================
한국 시장폭 게이트(market_breadth.py)의 '해외' 짝. 지표 함수는 같은 것을 import 한다.
외국인·기관 수급이 없는 시장이라 수급 연속 대신 가격 모멘텀 연속(3일+ 상승 + 20·50일선 위)과 S&P 500 대비 30일 상대강도를 쓴다.

유니버스: S&P 500(datahub CSV → 위키 폴백) ∪ 나스닥 100(위키 → 내장 목록) — market_cap_tracker.fetch_constituents 재사용 (약 520종목)
일봉: yfinance 일괄 다운로드(2년) — GitHub Actions 에서 동작(market_breadth 와 같은 방식)
지수: ^GSPC(거래량 대용 SPY) · ^NDX(QQQ) — FTD·분배일·반등 기준선(8%·15%)
출력: docs/us_breadth.json · docs/us_stock_charts.json(미너비니 스크리너 --market us 입력, 가격 소수 2자리)
상태: docs/us_breadth_state.json {history:[[date, score]], names:{ticker: name}, sectors:{…}}
게이트 규칙은 한국과 같다: 종합 30점 미만 또는 50일선 위 25% 미만이면 차단.
🚨 참고용 · 투자자문 아님.
"""

import csv
import io
import json
import os
import sys
from collections import Counter
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.state_store import load_state, save_state  # noqa: E402
from market_breadth import compute_breadth, score_breadth, ma_distances, bounce_analysis, index_context, stock_metrics, fetch_price_history  # noqa: E402
from crypto_breadth import streak_up, ret_pct  # noqa: E402

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(BASE_DIR, "docs")
OUTPUT_FILE = os.path.join(DOCS, "us_breadth.json")
CHART_FILE = os.path.join(DOCS, "us_stock_charts.json")
STATE_NAME = "us_breadth"
INDEX_PROXY = {"SPX": ("^GSPC", "SPY"), "NDX": ("^NDX", "QQQ")}
INDEX_LABEL = {"SPX": "S&P 500", "NDX": "나스닥 100"}
MIN_COVERAGE = 0.5
CHART_WINDOW, CHART_PRE = 60, 200
SP500_CSV = "https://raw.githubusercontent.com/datasets/s-and-p-500-companies/main/data/constituents.csv"


def parse_sp500_names(text):
    """datahub constituents.csv → {ticker: {name, sector}} (야후 표기 BRK.B → BRK-B)."""
    out = {}
    try:
        rows = list(csv.DictReader(io.StringIO(text or "")))
    except Exception:
        return out
    for r in rows:
        sym = (r.get("Symbol") or r.get("symbol") or "").strip().replace(".", "-")
        if sym:
            out[sym] = {"name": (r.get("Name") or r.get("Security") or r.get("name") or sym).strip(),
                        "sector": (r.get("Sector") or r.get("GICS Sector") or "").strip()}
    return out


def build_universe(lists, names):
    """{sp500:[…], ndx:[…]} → [{code, name, market, sector}] (중복은 양쪽 표기)."""
    sp, ndx = set(lists.get("sp500") or []), set(lists.get("ndx") or [])
    out = []
    for t in sorted(sp | ndx):
        mk = "S&P500·NASDAQ100" if t in sp and t in ndx else "S&P500" if t in sp else "NASDAQ100"
        n = names.get(t) or {}
        out.append({"code": t, "name": n.get("name") or t, "market": mk, "sector": n.get("sector") or ""})
    return out


def build_chart_payload(hist, codes, window=CHART_WINDOW, pre=CHART_PRE, dec=2):
    """{ticker: {d,o,h,l,c,v,cpre}} — 달러 가격이라 소수 2자리 유지 (한국판은 정수)."""
    out = {}
    for code in codes:
        h = hist.get(code)
        if not h or len(h["close"]) < 5:
            continue
        n = len(h["close"]); w = min(window, n); s = n - w
        pick = lambda arr, i, fb: (arr[i] if arr and arr[i] is not None else fb)
        out[code] = {"d": h["dates"][s:],
                     "o": [round(pick(h.get("open"), i, h["close"][i]), dec) for i in range(s, n)],
                     "h": [round(pick(h.get("high"), i, h["close"][i]), dec) for i in range(s, n)],
                     "l": [round(pick(h.get("low"), i, h["close"][i]), dec) for i in range(s, n)],
                     "c": [round(x, dec) for x in h["close"][s:]],
                     "v": [int(x) for x in h["volume"][s:]],
                     "cpre": [round(x, dec) for x in h["close"][max(0, s - pre):s]]}
    return out


def analyze(universe, hist, index_hist, as_of=None):
    """universe + 종목 일봉 + 지수 일봉 → 출력 dict (generated_at·history 제외). 순수 함수."""
    closes_all = {u["code"]: hist[u["code"]]["close"] for u in universe if u["code"] in hist and len(hist[u["code"]]["close"]) >= 2}
    if not closes_all:
        return {}
    last_dates = Counter(hist[c]["dates"][-1] for c in closes_all)
    as_of = as_of or last_dates.most_common(1)[0][0]
    stale = {c for c in closes_all if hist[c]["dates"][-1] != as_of}
    br = compute_breadth(closes_all, stale)
    sc = score_breadth(br)
    market_of = {u["code"]: u["market"] for u in universe}
    by_market = {m: compute_breadth({c: v for c, v in closes_all.items() if m in market_of.get(c, "")}, stale) for m in ("S&P500", "NASDAQ100")}
    spx = (index_hist.get("^GSPC") or {}).get("close") or []
    rows = []
    for u in universe:
        cl = closes_all.get(u["code"])
        if not cl:
            continue
        m = stock_metrics(cl); d = ma_distances(cl)
        r30, s30 = ret_pct(cl, 30), ret_pct(spx, 30)
        rows.append({"code": u["code"], "name": u["name"], "market": u["market"], "sector": u.get("sector", ""), "mcap_b": None,
                     "close": round(cl[-1], 2), "d20": d["d20"], "d50": d["d50"], "d200": d["d200"],
                     "high52": m.get("high52"), "low52": m.get("low52"), "d_end": hist[u["code"]]["dates"][-1],
                     "chg_1d": round((cl[-1] / cl[-2] - 1) * 100, 2) if cl[-2] else None,
                     "streak": streak_up(cl), "ret30": r30, "rs_spx30": round(r30 - s30, 2) if r30 is not None and s30 is not None else None})
    momentum = sorted([r for r in rows if r["streak"] >= 3 and (r["d20"] or 0) > 0 and (r["d50"] or 0) > 0], key=lambda r: (-r["streak"], -(r["rs_spx30"] or 0)))
    rs_top = sorted([r for r in rows if r["rs_spx30"] is not None], key=lambda r: -r["rs_spx30"])[:20]
    index = {}
    for key, (isym, vsym) in INDEX_PROXY.items():
        ih = index_hist.get(isym)
        if not ih:
            continue
        vh = index_hist.get(vsym) or {}
        vmap = dict(zip(vh.get("dates") or [], vh.get("volume") or []))
        vols = [vmap.get(d, 0) for d in ih["dates"]]
        ctx = index_context(ih["close"], vols, ih["dates"])
        if ctx:
            ctx["bounce"] = bounce_analysis(ih["close"], ih["dates"], vols, threshold=0.08)
            ctx["bounce_major"] = bounce_analysis(ih["close"], ih["dates"], vols, threshold=0.15)
            ctx["ma_dist"] = ma_distances(ih["close"])
            ctx["volume_proxy"] = vsym
        index[key] = ctx
    return {
        "as_of": as_of, "universe": {"basis": "S&P 500 ∪ 나스닥 100 구성종목", "n": len(universe), "fetched": len(closes_all)},
        "breadth": br, "by_market": by_market, "score": sc.get("score"), "grade": sc.get("grade"), "hl_pct": sc.get("hl_pct"),
        "gate": {"open": sc.get("gate_open"), "reason": sc.get("reason"), "rule": "종합 30점 미만 또는 50일선 위 25% 미만이면 차단 (한국 시장폭 게이트와 같은 규칙)"},
        "index": index, "index_label": INDEX_LABEL, "stocks": rows, "momentum": momentum[:40], "rs_top": rs_top,
        "counts": {"momentum": len(momentum), "above20": sum(1 for r in rows if (r["d20"] or 0) > 0), "below20": sum(1 for r in rows if (r["d20"] or 0) <= 0), "stale": len(stale)},
    }


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    now = datetime.now(KST)
    print("=" * 60); print("  시장폭 게이트 (미국 · S&P 500 + 나스닥 100)"); print(f"  KST: {now:%Y-%m-%d %H:%M:%S}"); print("=" * 60)
    import market_cap_tracker as MCT
    state = load_state(STATE_NAME)
    mct_state = load_state("market_cap_tracker")                     # 구성종목 목록 캐시를 읽기만 한다 (저장은 그쪽 수집기가)
    lists = MCT.fetch_constituents(dict(mct_state))
    names = dict(state.get("names") or {})
    try:
        fresh = parse_sp500_names(MCT._get(SP500_CSV))
        if fresh:
            names.update(fresh)
    except Exception as e:
        print(f"  [WARN] S&P500 이름 CSV: {type(e).__name__}: {e}")
    state["names"] = names
    universe = build_universe(lists, names)
    if len(universe) < 300:
        print(f"  [FAIL] 유니버스 {len(universe)}종목 — 구성종목 목록 실패"); return 1
    codes = [u["code"] for u in universe]
    hist = fetch_price_history(codes, period="2y")
    index_hist = fetch_price_history([s for pair in INDEX_PROXY.values() for s in pair], period="2y", chunk=10)
    cov = len(hist) / len(codes)
    print(f"  일봉 수집: {len(hist)}/{len(codes)} ({cov:.0%}) · 지수 {len(index_hist)}/4")
    if cov < MIN_COVERAGE:
        print(f"  [FAIL] 수집률 {cov:.0%} < {MIN_COVERAGE:.0%} → 기존 결과 유지"); save_state(STATE_NAME, state); return 1
    out = analyze(universe, hist, index_hist)
    if not out:
        print("  [FAIL] 분석 결과 없음"); return 1
    hist_s = [x for x in (state.get("history") or []) if x[0] != out["as_of"]]
    if out["score"] is not None:
        hist_s.append([out["as_of"], out["score"]])
    state["history"] = hist_s[-400:]
    save_state(STATE_NAME, state)
    out["history"] = state["history"]
    out["generated_at"] = now.strftime("%Y-%m-%d %H:%M:%S KST")
    out["note"] = ("S&P 500·나스닥 100 구성종목(약 520)의 20/50/200일선 위 비율·신고가/신저가·상승/하락으로 한국과 같은 규칙의 게이트를 만든다. "
                   "수급 데이터가 없어 모멘텀 연속(3일+ 상승 + 20·50일선 위)과 S&P 500 대비 30일 상대강도로 대신한다. 미국 장 마감(KST 06:00) 뒤 실행. 투자자문 아님.")
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    charts = build_chart_payload(hist, codes)
    with open(CHART_FILE, "w", encoding="utf-8") as f:
        json.dump(charts, f, ensure_ascii=False, separators=(",", ":"))
    b = out["breadth"]
    print(f"[OK] {OUTPUT_FILE}  기준 {out['as_of']} · 종목 {out['universe']['fetched']}/{out['universe']['n']} · 점수 {out['score']} {out['grade']} · "
          f"게이트 {'열림' if out['gate']['open'] else '차단'} · 20일선 위 {b.get('pct_above_20')}% · 50일선 위 {b.get('pct_above_50')}% · 200일선 위 {b.get('pct_above_200')}%")
    for k, x in out["index"].items():
        bm = x.get("bounce_major") or {}
        print(f"    {INDEX_LABEL[k]} {x.get('close')} 고점 대비 {x.get('drawdown_from_high_pct')}% · 저점 대비 +{x.get('rebound_from_low_pct')}% · 큰 파동 회복 {bm.get('retrace_pct')}%")
    print(f"    모멘텀 연속 {out['counts']['momentum']}개: " + " · ".join(f"{r['code']} +{r['streak']}일" for r in out["momentum"][:5]))
    print(f"[OK] {CHART_FILE}  ({len(charts)}종목)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
