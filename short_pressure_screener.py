"""
공매도 압력·숏커버 스크리너 — 시총 상위 800 전 종목 (KRX, 로컬 스케줄러)
=========================================================================
short_interest_monitor.py(관심종목 8개)가 수집 끝에 `run(stock, now)`을 부른다.
KRX 로그인은 필요 없다(core/krx.py).

무엇을 보는가 (모두 '실행된 공매도'의 결과이지 미래 예측이 아니다)
  1) 거래비중 (T+1)  : 그날 거래량 중 공매도 비율. 전 종목(시장별 1회 호출) → 급증 종목 탐지
  2) 잔고비율 (T+2)  : 공매도 잔고 ÷ 상장주식수. KRX는 전 종목이 아니라 시장별 상위 50만 공개 → 그 50개만
  3) 거래 상위 50     : KRX가 함께 주는 '직전 40일 평균 비중' → 첫날부터 급증 여부를 알 수 있다
  4) 교차 확인        : 시장폭(20/50/200일선 거리) · 외국인 5일 순매수 · 거래량 증가 · PER — 모두 레포에 이미 있는 JSON

두 '비중'은 분모가 다르다. 거래비중은 하루의 흐름, 잔고비중은 누적된 포지션이다. 섞어 읽지 않는다.

점수 (경험칙, 공식 기준 아님)
  압력 상승 = [거래비중 급증 또는 ≥15%] + [잔고 ≥3% 또는 5일 잔고 증가] + [20·50일선 아래] + [외국인 5일 순매도]
             → 거래비중 조건이 있고 합이 2 이상
  숏커버 후보 = [잔고 ≥3%](필수) + [20일선 위] + [외국인 5일 순매수] + [거래량 증가] + [잔고 5일 감소]
             → 합이 3 이상
  한국은 개인 공매도 제약이 커서 미국식 숏스퀴즈는 드물다. '후보'는 반등 시 환매수가 보태질 수 있다는 뜻일 뿐이다.

상태: docs/short_pressure_state.json — 종목별 거래비중·잔고비율 일별 이력(30일). 5일 평균은 이력이 3일 이상 쌓인 뒤 계산.
출력: docs/short_pressure.json
🚨 참고용 · 투자자문 아님.
"""

import json
import os
import sys
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.state_store import load_state, save_state  # noqa: E402

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(BASE_DIR, "docs")
OUTPUT_FILE = os.path.join(DOCS, "short_pressure.json")
STATE_NAME = "short_pressure"
MARKETS = ("KOSPI", "KOSDAQ")
KEEP_DAYS = 30

# 임계값 (경험칙)
VOL_HIGH = 15.0          # 거래비중 % — 이 이상이면 그 자체로 공매도가 많은 날
VOL_SPIKE_MULT = 1.5     # 5일(또는 40일) 평균의 1.5배 이상이면 급증
VOL_SPIKE_MIN = 8.0      # 급증이라도 비중이 이보다 작으면 무시 (1%→2%는 잡음)
BAL_HIGH = 3.0           # 잔고비율 % — 주의 구간 시작 (short_interest_monitor 와 같은 기준)
BAL_UP_5D = 0.3          # 잔고 5일 증가 %p
BAL_DOWN_5D = -0.2       # 잔고 5일 감소 %p (환매수가 시작됐다는 흔적)
VOLUME_UP_MULT = 1.3     # 최근 5일 평균 거래량 ÷ 그 전 20일 평균

PRESSURE_DOC = [
    "거래비중 급증: 그날 공매도 거래량 ÷ 전체 거래량이 5일 평균(이력 부족 시 KRX 40일 평균)의 1.5배 이상이거나 15% 이상",
    "잔고 부담: 공매도 잔고비율 3% 이상(시장별 상위 50만 공개) 또는 5일간 +0.3%p 이상 증가",
    "추세 약세: 20일선과 50일선 아래 (시장폭 게이트 데이터)",
    "외국인 이탈: 최근 5일 외국인 순매도 (수급 연속 스크리너 데이터)",
    "→ 거래비중 조건을 포함해 2개 이상이면 목록에 오른다. 공매도가 많다고 반드시 내리는 것은 아니다 — 밸류·실적과 교차 확인",
]
COVER_DOC = [
    "잔고 3% 이상 (필수): 되갚아야 할 주식이 많을수록 반등 때 환매수가 보태진다",
    "20일선 회복: 가격이 20일선 위로 올라와 숏 포지션이 손실 구간에 들어감",
    "외국인 순매수 전환: 최근 5일 외국인 순매수",
    "거래량 증가: 최근 5일 평균 거래량이 직전 20일 평균의 1.3배 이상",
    "잔고 감소: 5일간 -0.2%p 이상 줄어 환매수가 이미 시작된 흔적",
    "→ 필수 조건 포함 3개 이상. 한국은 개인 공매도 제약이 커서 미국식 숏스퀴즈는 드물다 — 단기 반등 보조 신호로만",
]
NOTE = ("KRX 공매도 통계(거래비중 T+1 · 잔고비율 T+2, 잔고는 시장별 상위 50만 공개)를 시장폭·외국인 수급·거래량·PER과 교차한 "
        "경험칙 스크리너. 로컬 PC(한국 IP)에서 매일 18:30 수집. 미래 공매도 유입을 예측하지 않으며 투자자문이 아니다.")


# ── pandas 의존 없는 DataFrame 읽기 ──────────────────────────────────────────
def find_col(cols, *keys, exclude=()):
    """컬럼 이름에 keys 를 모두 포함하고 exclude 는 포함하지 않는 첫 컬럼."""
    for c in cols:
        s = str(c)
        if all(k in s for k in keys) and not any(x in s for x in exclude):
            return c
    return None


def df_rows(df):
    """DataFrame → [(code, {col: value})]. 비어 있으면 []."""
    if df is None:
        return []
    try:
        if len(df) == 0:
            return []
    except Exception:
        return []
    out = []
    cols = list(df.columns)
    for idx, row in df.iterrows():
        code = str(idx).zfill(6) if str(idx).isdigit() else str(idx)
        out.append((code, {c: row[c] for c in cols}))
    return out


def _f(v):
    try:
        x = float(v)
        if x != x:                  # NaN
            return None
        return x
    except Exception:
        return None


def parse_volume_table(df, market):
    """get_shorting_volume_by_ticker → {code: {ratio, short_vol, total_vol, market}}"""
    rows = df_rows(df)
    if not rows:
        return {}
    cols = list(rows[0][1].keys())
    rcol = find_col(cols, "비중")
    scol = find_col(cols, "공매도", exclude=("비중", "금액"))
    tcol = find_col(cols, "매수") or find_col(cols, "거래량", exclude=("공매도",))
    out = {}
    for code, r in rows:
        ratio = _f(r.get(rcol)) if rcol else None
        if ratio is None:
            sv, tv = _f(r.get(scol)) if scol else None, _f(r.get(tcol)) if tcol else None
            ratio = round(sv / tv * 100, 2) if sv is not None and tv else None
        if ratio is None:
            continue
        out[code] = {"ratio": round(ratio, 2), "market": market,
                     "short_vol": int(_f(r.get(scol)) or 0) if scol else None,
                     "total_vol": int(_f(r.get(tcol)) or 0) if tcol else None}
    # KRX는 휴장일에도 전 종목을 거래량 0으로 채워 돌려준다 — 거래일이 아니다.
    if tcol and not any(r["total_vol"] for r in out.values()):
        return {}
    return out


def parse_balance_top(df, market):
    """get_shorting_balance_top50 → {code: {ratio, bal_shares, market, rank}}"""
    rows = df_rows(df)
    if not rows:
        return {}
    cols = list(rows[0][1].keys())
    rcol = find_col(cols, "비중")
    bcol = find_col(cols, "잔고", exclude=("금액", "비중"))
    kcol = find_col(cols, "순위")
    out = {}
    for code, r in rows:
        ratio = _f(r.get(rcol)) if rcol else None
        if ratio is None:
            continue
        out[code] = {"ratio": round(ratio, 2), "market": market,
                     "bal_shares": int(_f(r.get(bcol)) or 0) if bcol else None,
                     "rank": int(_f(r.get(kcol)) or 0) if kcol else None}
    return out


def parse_volume_top(df, market):
    """get_shorting_volume_top50 → {code: {ratio, avg40, chg_pct, market}} — KRX가 40일 평균을 함께 준다."""
    rows = df_rows(df)
    if not rows:
        return {}
    cols = list(rows[0][1].keys())
    rcol = find_col(cols, "공매도비중", exclude=("40일", "증가")) or find_col(cols, "비중", exclude=("40일", "증가"))
    acol = find_col(cols, "40일", "비중")
    ccol = find_col(cols, "비중", "증가")
    out = {}
    for code, r in rows:
        ratio = _f(r.get(rcol)) if rcol else None
        if ratio is None:
            continue
        out[code] = {"ratio": round(ratio, 2), "market": market,
                     "avg40": round(_f(r.get(acol)), 2) if acol and _f(r.get(acol)) is not None else None,
                     "chg_pct": round(_f(r.get(ccol)), 1) if ccol and _f(r.get(ccol)) is not None else None}
    return out


# ── KRX 수집 (pykrx 모듈을 주입받는다 — 테스트는 가짜 모듈) ─────────────────────
def _yyyymmdd(d):
    return d.strftime("%Y%m%d")


def _iso(s):
    s = str(s)
    return f"{s[:4]}-{s[4:6]}-{s[6:8]}" if len(s) == 8 and s.isdigit() else s[:10]


def collect(stock_mod, now, lookback_days=10):
    """시장별 전 종목 거래비중 + 잔고 상위 50 + 거래 상위 50. 최근 영업일을 찾을 때까지 하루씩 거슬러 간다.

    반환: {asof_vol, asof_bal, vol:{code:…}, bal:{code:…}, vol_top:{code:…}, errors:[…],
           dates:{market:{vol, bal}}}
    """
    out = {"asof_vol": None, "asof_bal": None, "vol": {}, "bal": {}, "vol_top": {}, "errors": [],
           "dates": {m: {} for m in MARKETS}}
    for market in MARKETS:
        # 1) 거래비중 (T+1): 오늘부터 거슬러 올라가며 데이터가 있는 첫 날
        got = None
        for back in range(lookback_days):
            d = _yyyymmdd(now - timedelta(days=back))
            try:
                t = parse_volume_table(stock_mod.get_shorting_volume_by_ticker(d, market), market)
            except Exception as e:
                out["errors"].append(f"{market} 거래비중 {d}: {str(e)[:60]}")
                t = {}
            if len(t) >= 50:
                got = (d, t)
                break
        if not got:
            out["errors"].append(f"{market} 거래비중: {lookback_days}일 내 데이터 없음")
            continue
        d_vol, table = got
        out["vol"].update(table)
        out["dates"][market]["vol"] = _iso(d_vol)
        out["asof_vol"] = max(out["asof_vol"] or "", _iso(d_vol))
        # 2) 거래 상위 50 (같은 날) — 40일 평균 비중이 들어 있다
        try:
            out["vol_top"].update(parse_volume_top(stock_mod.get_shorting_volume_top50(d_vol, market), market))
        except Exception as e:
            out["errors"].append(f"{market} 거래상위50: {str(e)[:60]}")
        # 3) 잔고 상위 50 (T+2): 거래비중 날짜부터 거슬러 올라간다
        for back in range(lookback_days):
            d = _yyyymmdd(datetime.strptime(d_vol, "%Y%m%d") - timedelta(days=back))
            try:
                b = parse_balance_top(stock_mod.get_shorting_balance_top50(d, market), market)
            except Exception as e:
                out["errors"].append(f"{market} 잔고상위50 {d}: {str(e)[:60]}")
                b = {}
            if len(b) >= 10:
                out["bal"].update(b)
                out["dates"][market]["bal"] = _iso(d)
                out["asof_bal"] = max(out["asof_bal"] or "", _iso(d))
                break
        else:
            out["errors"].append(f"{market} 잔고상위50: {lookback_days}일 내 데이터 없음")
    return out


# ── 이력(state) ───────────────────────────────────────────────────────────────
def update_history(state, raw, keep=KEEP_DAYS):
    """state = {vol:{code:[[date, ratio],…]}, bal:{…}} 에 오늘 자 추가(같은 날짜면 교체). 반환: state."""
    state = state if isinstance(state, dict) else {}
    for key, asof_key in (("vol", "asof_vol"), ("bal", "asof_bal")):
        asof = raw.get(asof_key)
        if not asof:
            continue
        hist = state.setdefault(key, {})
        for code, r in (raw.get(key) or {}).items():
            lst = [x for x in hist.get(code, []) if x[0] != asof]
            lst.append([asof, r["ratio"]])
            lst.sort(key=lambda x: x[0])
            hist[code] = lst[-keep:]
        # 전 종목이 0인 날짜는 예전에 휴장일이 거래일로 저장된 것 — 평균을 낮추므로 뺀다.
        live = {x[0] for lst in hist.values() for x in lst if x[1]} | {asof}
        for code in hist:
            hist[code] = [x for x in hist[code] if x[0] in live]
        state[asof_key] = asof
    state["saved_at"] = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S KST")
    return state


def _hist_vals(state, key, code):
    return [x[1] for x in (state.get(key) or {}).get(code, [])]


def _avg_prev(vals, n=5, min_n=3):
    """마지막 값을 제외한 최근 n개 평균 (min_n 미만이면 None)."""
    prev = vals[:-1][-n:]
    return round(sum(prev) / len(prev), 2) if len(prev) >= min_n else None


# ── 교차 데이터 로드 (레포에 이미 있는 JSON) ──────────────────────────────────
def load_xref(docs=DOCS):
    def L(name):
        try:
            with open(os.path.join(docs, name), encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return None
    mb = L("market_breadth.json") or {}
    breadth = {s["code"]: s for s in (mb.get("stocks") or []) if s.get("code")}
    fs = L("flow_streak_state.json") or {}
    flows = fs.get("flows") or {}
    charts = L("stock_charts.json") or {}
    fin = {}
    for s in ((L("stock_financials.json") or {}).get("stocks") or []):
        per = (s.get("per") or {}).get("cur") if isinstance(s.get("per"), dict) else s.get("per")
        if s.get("code"):
            fin[s["code"]] = {"per": per, "name": s.get("name")}
    for s in ((L("stock_screener.json") or {}).get("stocks") or []):
        if s.get("code") and s["code"] not in fin:
            fin[s["code"]] = {"per": s.get("per"), "name": s.get("name")}
    return {"breadth": breadth, "breadth_d_end": (mb.get("stocks") or [{}])[0].get("d_end") if mb.get("stocks") else None,
            "flows": flows, "flows_as_of": fs.get("as_of"), "charts": charts, "fin": fin}


def foreign_5d(flows, code):
    rows = flows.get(code) or []
    vals = [_f(r[1]) for r in rows[:5] if len(r) > 1]
    vals = [v for v in vals if v is not None]
    return int(sum(vals)) if vals else None


def volume_up(charts, code):
    d = charts.get(code) or {}
    v = d.get("v") or []
    if len(v) < 25:
        return None
    recent = sum(v[-5:]) / 5
    prior = sum(v[-25:-5]) / 20
    return round(recent / prior, 2) if prior else None


# ── 스크리닝 (순수 함수) ──────────────────────────────────────────────────────
def screen(raw, state, xref, names=None):
    """raw(collect) + state(이력) + xref(load_xref) → 출력 dict. names: {code: name} 보조 사전."""
    names = names or {}
    breadth, flows, charts, fin = xref["breadth"], xref["flows"], xref["charts"], xref["fin"]
    vol, bal, vol_top = raw.get("vol") or {}, raw.get("bal") or {}, raw.get("vol_top") or {}
    hist_days = len({x[0] for lst in (state.get("vol") or {}).values() for x in lst})

    def name_of(code):
        s = breadth.get(code) or fin.get(code) or {}
        return s.get("name") or names.get(code) or code

    def build(code):
        s = breadth.get(code) or {}
        v, b, vt = vol.get(code) or {}, bal.get(code) or {}, vol_top.get(code) or {}
        vh, bh = _hist_vals(state, "vol", code), _hist_vals(state, "bal", code)
        vol_ratio = v.get("ratio")
        avg5 = _avg_prev(vh)
        avg40 = vt.get("avg40")
        base = avg5 if avg5 is not None else avg40
        spike = bool(vol_ratio is not None and vol_ratio >= VOL_SPIKE_MIN and base and vol_ratio >= base * VOL_SPIKE_MULT)
        bal_ratio = b.get("ratio")
        bal_chg5 = round(bh[-1] - bh[-6], 2) if len(bh) >= 6 else None
        bal_chg20 = round(bh[-1] - bh[0], 2) if len(bh) >= 15 else None
        frg5 = foreign_5d(flows, code)
        vup = volume_up(charts, code)
        return {
            "code": code, "name": name_of(code), "market": s.get("market") or v.get("market") or b.get("market"),
            "mcap_b": s.get("mcap_b"), "close": s.get("close"),
            "vol_ratio": vol_ratio, "vol_avg5": avg5, "vol_avg40": avg40, "vol_spike": spike,
            "vol_series": vh[-20:],
            "bal_ratio": bal_ratio, "bal_chg5": bal_chg5, "bal_chg20": bal_chg20, "bal_series": bh[-20:],
            "d20": s.get("d20"), "d50": s.get("d50"), "d200": s.get("d200"),
            "frg5": frg5, "volume_x": vup, "per": (fin.get(code) or {}).get("per"),
        }

    universe = [c for c in vol if c in breadth]
    rows = {c: build(c) for c in set(universe) | set(bal)}

    pressure, cover = [], []
    for c in universe:
        r = rows[c]
        p = []
        if r["vol_spike"]:
            p.append(f"거래비중 급증 {r['vol_ratio']}% (평균 {r['vol_avg5'] if r['vol_avg5'] is not None else r['vol_avg40']}%)")
        elif r["vol_ratio"] is not None and r["vol_ratio"] >= VOL_HIGH:
            p.append(f"거래비중 {r['vol_ratio']}%")
        if r["bal_ratio"] is not None and r["bal_ratio"] >= BAL_HIGH:
            p.append(f"잔고 {r['bal_ratio']}%")
        elif r["bal_chg5"] is not None and r["bal_chg5"] >= BAL_UP_5D:
            p.append(f"잔고 5일 {r['bal_chg5']:+}%p")
        if r["d20"] is not None and r["d50"] is not None and r["d20"] < 0 and r["d50"] < 0:
            p.append("20·50일선 아래")
        if r["frg5"] is not None and r["frg5"] < 0:
            p.append("외인 5일 순매도")
        if p and (r["vol_spike"] or (r["vol_ratio"] or 0) >= VOL_HIGH) and len(p) >= 2:
            pressure.append({**r, "score": len(p), "reasons": p})
    for c in bal:
        r = rows[c]
        if r["bal_ratio"] is None or r["bal_ratio"] < BAL_HIGH:
            continue
        q = [f"잔고 {r['bal_ratio']}%"]
        if r["d20"] is not None and r["d20"] > 0:
            q.append("20일선 위")
        if r["frg5"] is not None and r["frg5"] > 0:
            q.append("외인 5일 순매수")
        if r["volume_x"] is not None and r["volume_x"] >= VOLUME_UP_MULT:
            q.append(f"거래량 {r['volume_x']}×")
        if r["bal_chg5"] is not None and r["bal_chg5"] <= BAL_DOWN_5D:
            q.append(f"잔고 5일 {r['bal_chg5']:+}%p")
        if len(q) >= 3:
            cover.append({**r, "score": len(q), "reasons": q})
    pressure.sort(key=lambda r: (-r["score"], -(r["vol_ratio"] or 0)))
    cover.sort(key=lambda r: (-r["score"], -(r["bal_ratio"] or 0)))
    top_volume = sorted((rows[c] for c in universe), key=lambda r: -(r["vol_ratio"] or 0))[:30]
    top_balance = sorted((rows[c] for c in bal), key=lambda r: -(r["bal_ratio"] or 0))

    def slim(r):
        return {k: r[k] for k in ("code", "name", "market", "mcap_b", "close", "vol_ratio", "vol_avg5", "vol_avg40", "vol_spike",
                                  "bal_ratio", "bal_chg5", "bal_chg20", "d20", "d50", "d200", "frg5", "volume_x", "per", "score", "reasons",
                                  "vol_series", "bal_series") if k in r}

    return {
        "asof_volume": raw.get("asof_vol"), "asof_balance": raw.get("asof_bal"),
        "counts": {"universe": len(universe), "vol_rows": len(vol), "balance_rows": len(bal),
                   "pressure": len(pressure), "cover": len(cover), "history_days": hist_days},
        "pressure": [slim(r) for r in pressure[:30]],
        "cover": [slim(r) for r in cover[:30]],
        "top_volume": [slim(r) for r in top_volume],
        "top_balance": [slim(r) for r in top_balance],
        "xref": {"breadth_d_end": xref.get("breadth_d_end"), "flows_as_of": xref.get("flows_as_of")},
        "thresholds": {"vol_high": VOL_HIGH, "vol_spike_mult": VOL_SPIKE_MULT, "bal_high": BAL_HIGH, "bal_up_5d": BAL_UP_5D,
                       "bal_down_5d": BAL_DOWN_5D, "volume_up_mult": VOLUME_UP_MULT},
        "docs": {"pressure": PRESSURE_DOC, "cover": COVER_DOC},
        "errors": raw.get("errors") or [],
        "note": NOTE,
    }


def incomplete(raw):
    """저장하면 안 되는 이유 목록. 빈 시장이 있거나 두 시장의 기준일이 다르면 반쪽·섞인 결과가 된다."""
    why = []
    for key, label in (("vol", "거래비중"), ("bal", "잔고상위50")):
        got = {m: raw["dates"][m].get(key) for m in MARKETS}
        missing = [m for m, d in got.items() if not d]
        if missing:
            why.append(f"{label} 없음: {'·'.join(missing)}")
        elif len(set(got.values())) > 1:
            why.append(f"{label} 기준일 불일치: " + " / ".join(f"{m} {d}" for m, d in got.items()))
    return why


def run(stock_mod, now=None, docs=DOCS, output=OUTPUT_FILE):
    """short_interest_monitor 가 수집 끝에 호출. 실패 시 기존 파일 보존, 1 반환."""
    now = now or datetime.now(KST)
    raw = collect(stock_mod, now)
    for e in raw["errors"]:
        print(f"  [WARN] {e}")
    why = incomplete(raw)
    if why:
        print(f"[ERROR] {' · '.join(why)} — short_pressure.json 기존 파일 보존.")
        return 1
    state = update_history(load_state(STATE_NAME, state_dir=docs), raw)
    save_state(STATE_NAME, state, state_dir=docs)
    xref = load_xref(docs)
    # 시총 800 밖의 잔고 상위 종목 이름 — 종목당 1회 조회 (최대 100개, 실패해도 코드로 표시)
    names = {}
    for code in raw["bal"]:
        if code not in xref["breadth"] and code not in xref["fin"]:
            try:
                names[code] = stock_mod.get_market_ticker_name(code)
            except Exception:
                pass
    out = screen(raw, state, xref, names)
    out["generated_at"] = now.strftime("%Y-%m-%d %H:%M:%S KST")
    os.makedirs(os.path.dirname(output), exist_ok=True)
    with open(output, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    c = out["counts"]
    print(f"[OK] {output}  (유니버스 {c['universe']} · 거래비중 {c['vol_rows']} · 잔고상위 {c['balance_rows']} · "
          f"압력 {c['pressure']} · 숏커버 {c['cover']} · 이력 {c['history_days']}일 · 기준 거래 {out['asof_volume']} / 잔고 {out['asof_balance']})")
    for r in out["pressure"][:5]:
        print(f"    ▼ {r['name']}: {' · '.join(r['reasons'])}")
    for r in out["cover"][:5]:
        print(f"    ▲ {r['name']}: {' · '.join(r['reasons'])}")
    notify(out, state, docs=docs)
    return 0


def telegram_text(out, top_n=5):
    """텔레그램 요약 — 압력 상승·숏커버 후보 상위 N + 거래비중·잔고 상위 3. 4096자 제한 안."""
    c = out.get("counts") or {}
    lines = [f"🩳 공매도 압력·숏커버 (거래 {out.get('asof_volume', '')} · 잔고 {out.get('asof_balance', '')})",
             f"유니버스 {c.get('universe', 0)} · 압력 상승 {c.get('pressure', 0)} · 숏커버 후보 {c.get('cover', 0)} · 이력 {c.get('history_days', 0)}일"]
    p = (out.get("pressure") or [])[:top_n]
    if p:
        lines.append("\n▼ 압력 상승 (실행된 공매도 + 약한 추세·수급)")
        lines += [f"  {i}. {r['name']} {r.get('score', '')}점 — {' · '.join(r.get('reasons') or [])}" for i, r in enumerate(p, 1)]
    cv = (out.get("cover") or [])[:top_n]
    if cv:
        lines.append("\n▲ 숏커버 후보 (잔고 많은데 20일선 회복·외인 매수)")
        lines += [f"  {i}. {r['name']} {r.get('score', '')}점 — {' · '.join(r.get('reasons') or [])}" for i, r in enumerate(cv, 1)]
    tv = (out.get("top_volume") or [])[:3]
    if tv:
        lines.append("\n거래비중 상위: " + " · ".join(f"{r['name']} {r.get('vol_ratio', 0):.1f}%" for r in tv))
    tb = (out.get("top_balance") or [])[:3]
    if tb:
        lines.append("잔고비율 상위: " + " · ".join(f"{r['name']} {r.get('bal_ratio', 0):.2f}%" for r in tb))
    lines.append("\n※ 공매도 통계는 T+1·T+2 지연 · 유입 예측 아님 · 한국은 숏스퀴즈 드묾 · 매수 추천 아님")
    return "\n".join(lines)[:4000]


def notify(out, state, docs=DOCS):
    """같은 거래 기준일은 한 번만 텔레그램 발송(state.telegram_asof). 토큰 없으면 생략. 실패해도 수집은 성공으로 남긴다."""
    asof = out.get("asof_volume") or ""
    if not asof or state.get("telegram_asof") == asof:
        return False
    try:
        from core import send_message, get_secret
        if not get_secret("TELEGRAM_FINANCE_BOT_TOKEN"):
            print("[INFO] 텔레그램 토큰 없음 — 공매도 요약 발송 생략.")
            return False
        ok = bool(send_message(telegram_text(out)))
    except Exception as e:
        print(f"[WARN] 공매도 요약 발송 실패: {str(e)[:100]}")
        return False
    if ok:
        state["telegram_asof"] = asof
        save_state(STATE_NAME, state, state_dir=docs)
    print(f"[{'OK' if ok else 'WARN'}] 공매도 요약 텔레그램 {'발송' if ok else '발송 실패'} ({asof})")
    return ok


def main():
    """단독 실행(수동 점검용). 평소에는 short_interest_monitor.py 가 run() 을 부른다."""
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    try:
        from core.krx import load_stock
        stock = load_stock()
    except Exception as e:
        print(f"[ERROR] pykrx 준비 실패: {e}")
        return 1
    return run(stock)


if __name__ == "__main__":
    sys.exit(main())
