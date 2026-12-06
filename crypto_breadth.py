"""
암호화폐 시장폭 게이트 — 시총 상위 100 코인(스테이블·래핑 제외) 이동평균 폭 + BTC·ETH 반등 기준선 + 모멘텀 연속
================================================================================================
한국 시장의 시장폭 게이트(market_breadth.py)를 암호화폐에 옮긴 것. 지표 계산은 같은 함수를 import 해 쓴다.
수급(외국인·기관) 데이터가 없는 시장이라 '수급 연속' 대신 가격 모멘텀 연속(N일 연속 상승 + 20·50일선 위)과
BTC 대비 상대강도를 쓰고, 현물 ETF·스테이블코인 흐름은 bitcoin_standard.json 에서 가져와 붙인다.

데이터: CoinGecko 무료 API (GitHub Actions 에서 접근 가능)
  · /coins/markets (상위 120 → 스테이블·래핑 제외 상위 100) — 1회
  · /coins/{id}/market_chart?days=365 — 코인별 일봉(가격·거래량), 첫 실행 또는 이력 부족 코인만. 무료 한도 때문에 호출 간격 2.5초.
  · 이후 실행은 markets 의 현재가를 그날 종가로 이력에 덧붙인다(호출 1회). UTC 일 기준.
상태: docs/crypto_breadth_state.json {closes:{id:{date:close}}, volumes:{btc/eth}, history:[[date, score]]}
출력: docs/crypto_breadth.json
게이트 규칙은 한국과 같다: 종합 30점 미만 또는 50일선 위 25% 미만이면 차단.
🚨 참고용 · 투자자문 아님. 암호화폐는 24시간 시장이라 '종가'는 UTC 00:00 기준.
"""

import json
import os
import sys
import time
import urllib.request
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.state_store import load_state, save_state  # noqa: E402
from market_breadth import compute_breadth, score_breadth, ma_distances, bounce_analysis, index_context, sma, stock_metrics  # noqa: E402

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(BASE_DIR, "docs")
OUTPUT_FILE = os.path.join(DOCS, "crypto_breadth.json")
STATE_NAME = "crypto_breadth"
CG = "https://api.coingecko.com/api/v3"
UA = {"User-Agent": "Mozilla/5.0 (compatible; ai-finance-dashboard)", "Accept": "application/json"}
TOP_N = 100
FETCH_N = 130
CALL_GAP = 6.5                    # CoinGecko 무료 한도(분당 약 10회) — 2.5초로는 429 가 쏟아져 첫 실행이 25분 제한에 걸렸다(2026-12-06)
BUDGET_S = 18 * 60                # 한 실행의 일봉 호출 시간 상한 — 넘으면 이력 없는 코인은 다음 실행으로 미룬다
SAVE_EVERY = 10                   # 코인 10개마다 상태 저장
MIN_HISTORY = 200                 # 이보다 짧으면 market_chart 로 전체 이력을 다시 받는다
MAX_HISTORY = 400
MIN_COVERAGE = 0.5

# 제외: 스테이블코인 · 래핑/스테이킹 파생(기초 자산과 중복)
STABLE_IDS = {"tether", "usd-coin", "dai", "ethena-usde", "first-digital-usd", "paypal-usd", "usds", "usdd", "true-usd", "frax",
              "usd1-wlfi", "binance-peg-busd", "usual-usd", "susds", "ethena-staked-usde", "blackrock-usd-institutional-digital-liquidity-fund",
              "tether-gold", "pax-gold", "euro-coin", "gemini-dollar", "ripple-usd", "global-dollar", "usdtb", "falcon-usd", "ondo-us-dollar-yield"}
WRAPPED_IDS = {"wrapped-bitcoin", "weth", "staked-ether", "wrapped-steth", "wrapped-eeth", "coinbase-wrapped-btc", "rocket-pool-eth", "lombard-staked-btc",
               "wrapped-beacon-eth", "coinbase-wrapped-staked-eth", "binance-staked-sol", "jito-staked-sol", "marinade-staked-sol", "kelp-dao-restaked-eth",
               "renzo-restaked-eth", "mantle-staked-ether", "solv-btc", "bitcoin-avalanche-bridged-btc-b", "wrapped-ether-mantle-bridged", "l2-standard-bridged-weth-base"}
STABLE_SYMBOLS = {"usdt", "usdc", "dai", "usde", "fdusd", "pyusd", "usds", "usdd", "tusd", "frax", "usd1", "busd", "usd0", "susds", "susde", "buidl", "xaut", "paxg", "eurc", "gusd", "rlusd", "usdg", "usdtb"}


# ── HTTP ──────────────────────────────────────────────────────────────────────
def _get_json(url, timeout=30):
    req = urllib.request.Request(url, headers=UA)
    return json.loads(urllib.request.urlopen(req, timeout=timeout).read().decode("utf-8", "replace"))


def get_with_backoff(url, get=_get_json, sleep=time.sleep, tries=3):
    """429/5xx 면 60초 쉬고 재시도. 끝내 실패하면 None."""
    for i in range(tries):
        try:
            return get(url)
        except Exception as e:
            msg = str(e)
            if "429" in msg or "503" in msg or "502" in msg:
                sleep(60)
                continue
            if i == tries - 1:
                return None
            sleep(5)
    return None


# ── 파서 (순수) ───────────────────────────────────────────────────────────────
def is_excluded(coin):
    cid = str(coin.get("id") or ""), str(coin.get("symbol") or "").lower(), str(coin.get("name") or "").lower()
    if cid[0] in STABLE_IDS or cid[0] in WRAPPED_IDS or cid[1] in STABLE_SYMBOLS:
        return True
    if cid[2].startswith("wrapped ") or cid[2].startswith("staked ") or " staked " in cid[2] or cid[2].endswith(" usd") or "stablecoin" in cid[2]:
        return True
    return False


def parse_markets(payload, top_n=TOP_N):
    """/coins/markets → [{id, symbol, name, price, mcap_b, vol24h_b, chg_1d}] 시총순 상위 top_n (스테이블·래핑 제외)."""
    out = []
    if not isinstance(payload, list):
        return out
    for it in payload:
        if not isinstance(it, dict) or not it.get("id") or not it.get("market_cap") or is_excluded(it):
            continue
        try:
            out.append({"id": it["id"], "symbol": str(it.get("symbol", "")).upper(), "name": it.get("name") or it["id"],
                        "price": float(it.get("current_price") or 0), "mcap_b": round(float(it["market_cap"]) / 1e9, 2),
                        "vol24h_b": round(float(it.get("total_volume") or 0) / 1e9, 2),
                        "chg_1d": round(float(it.get("price_change_percentage_24h") or 0), 2)})
        except (TypeError, ValueError):
            continue
    out.sort(key=lambda c: -c["mcap_b"])
    return out[:top_n]


def parse_chart(payload):
    """/market_chart → ({date: close}, {date: volume}) — 같은 UTC 날짜의 마지막 점을 그날 값으로."""
    closes, vols = {}, {}
    for ts, p in (payload or {}).get("prices", []) or []:
        d = datetime.fromtimestamp(ts / 1000, tz=timezone.utc).strftime("%Y-%m-%d")
        if p:
            closes[d] = float(p)
    for ts, v in (payload or {}).get("total_volumes", []) or []:
        d = datetime.fromtimestamp(ts / 1000, tz=timezone.utc).strftime("%Y-%m-%d")
        if v is not None:
            vols[d] = float(v)
    return closes, vols


def series(dmap, keep=MAX_HISTORY):
    """{date: v} → (dates, values) 오래된→최신, 최근 keep 개."""
    ds = sorted(dmap)[-keep:]
    return ds, [dmap[d] for d in ds]


def streak_up(closes):
    """연속 상승 일수 (마지막 봉부터 거꾸로). 하락이면 음수."""
    if len(closes) < 2:
        return 0
    n, sign = 0, 1 if closes[-1] > closes[-2] else -1 if closes[-1] < closes[-2] else 0
    if sign == 0:
        return 0
    for i in range(len(closes) - 1, 0, -1):
        d = closes[i] - closes[i - 1]
        if (d > 0 and sign > 0) or (d < 0 and sign < 0):
            n += 1
        else:
            break
    return n * sign


def ret_pct(closes, n):
    return round((closes[-1] / closes[-1 - n] - 1) * 100, 2) if len(closes) > n and closes[-1 - n] else None


def analyze(universe, hist_closes, hist_vols, today):
    """universe(markets 행) + 이력 → 출력 dict (generated_at 제외). 순수 함수."""
    hist = {c["id"]: hist_closes[c["id"]][1] for c in universe if c["id"] in hist_closes and len(hist_closes[c["id"]][1]) >= 2}
    stale = {cid for cid, (ds, _) in hist_closes.items() if ds and ds[-1] != today}
    br = compute_breadth(hist, stale)
    sc = score_breadth(br)
    btc = hist.get("bitcoin") or []
    rows = []
    for c in universe:
        cl = hist.get(c["id"])
        if not cl:
            continue
        m = stock_metrics(cl)
        d = ma_distances(cl)
        r30, b30 = ret_pct(cl, 30), ret_pct(btc, 30)
        rows.append({**{k: c[k] for k in ("id", "symbol", "name", "price", "mcap_b", "vol24h_b", "chg_1d")},
                     "d20": d["d20"], "d50": d["d50"], "d200": d["d200"], "high52": m.get("high52"), "low52": m.get("low52"),
                     "streak": streak_up(cl), "ret30": r30, "rs_btc30": round(r30 - b30, 2) if r30 is not None and b30 is not None else None,
                     "n_hist": len(cl)})
    momentum = sorted([r for r in rows if r["streak"] >= 3 and (r["d20"] or 0) > 0 and (r["d50"] or 0) > 0],
                      key=lambda r: (-r["streak"], -(r["rs_btc30"] or 0)))
    rs_top = sorted([r for r in rows if r["rs_btc30"] is not None], key=lambda r: -r["rs_btc30"])[:15]
    index = {}
    for key, cid in (("BTC", "bitcoin"), ("ETH", "ethereum")):
        if cid not in hist_closes:
            continue
        ds, cl = hist_closes[cid]
        vols = [hist_vols.get(cid, {}).get(d, 0) for d in ds]
        ctx = index_context(cl, vols, ds)
        if ctx:
            ctx["bounce"] = bounce_analysis(cl, ds, vols, threshold=0.08)
            ctx["bounce_major"] = bounce_analysis(cl, ds, vols, threshold=0.15)
            ctx["ma_dist"] = ma_distances(cl)
        index[key] = ctx
    return {
        "as_of": today, "universe": {"basis": "CoinGecko 시총 상위 100 (스테이블코인·래핑/스테이킹 파생 제외)", "n": len(universe), "with_history": len(hist)},
        "breadth": br, "score": sc.get("score"), "grade": sc.get("grade"), "hl_pct": sc.get("hl_pct"),
        "gate": {"open": sc.get("gate_open"), "reason": sc.get("reason"), "rule": "종합 30점 미만 또는 50일선 위 25% 미만이면 차단 (한국 시장폭 게이트와 같은 규칙)"},
        "index": index, "coins": rows, "momentum": momentum[:30], "rs_top": rs_top,
        "counts": {"momentum": len(momentum), "above20": sum(1 for r in rows if (r["d20"] or 0) > 0), "below20": sum(1 for r in rows if (r["d20"] or 0) <= 0)},
    }


def load_xref(docs=DOCS):
    """bitcoin_standard.json 의 ETF 흐름·스테이블코인·도미넌스, fear_greed 의 크립토 공포탐욕."""
    def L(name):
        try:
            with open(os.path.join(docs, name), encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    bs, fg = L("bitcoin_standard.json"), L("fear_greed.json")
    stb = bs.get("stablecoins") or {}
    usdt, usdc = stb.get("tether") or {}, stb.get("usd-coin") or {}
    return {"etf_flow": bs.get("etf_flow"), "dominance": bs.get("dominance"),
            "stablecoin_b": round((usdt.get("market_cap_billion") or 0) + (usdc.get("market_cap_billion") or 0), 1) or None,
            "stablecoin_chg_24h": usdt.get("change_24h_pct"), "fear_greed": fg.get("crypto"), "bs_generated_at": bs.get("generated_at")}


# ── 수집 ──────────────────────────────────────────────────────────────────────
def collect(state, now, get=None, sleep=None, log=print, budget_s=BUDGET_S, save=None, clock=time.monotonic):
    """markets 1회 + 이력 부족 코인만 market_chart. 반환 (universe, hist_closes{id:(dates, closes)}, hist_vols{id:{date:v}}, n_chart_calls).
    budget_s 를 넘기면 남은 코인의 일봉은 다음 실행으로 미루고(deferred), save 가 있으면 코인 10개마다 상태를 저장한다."""
    get = get or _get_json                                          # 호출 시점에 찾는다 (테스트가 모듈 함수를 바꿔 끼울 수 있게)
    sleep = sleep or time.sleep
    today = now.astimezone(timezone.utc).strftime("%Y-%m-%d")
    t0, deferred = clock(), 0
    payload = get_with_backoff(f"{CG}/coins/markets?vs_currency=usd&order=market_cap_desc&per_page={FETCH_N}&page=1&price_change_percentage=24h", get, sleep)
    universe = parse_markets(payload or [])
    if len(universe) < 50:
        raise RuntimeError(f"CoinGecko markets 응답 부족 ({len(universe)}개)")
    closes_state = state.setdefault("closes", {})
    vols_state = state.setdefault("volumes", {})
    calls = 0
    for i, c in enumerate(universe, 1):
        cid = c["id"]
        have = closes_state.get(cid) or {}
        need = len(have) < MIN_HISTORY or cid in ("bitcoin", "ethereum") and len(vols_state.get(cid) or {}) < MIN_HISTORY
        if need and clock() - t0 > budget_s:
            deferred += 1
            need = False
        if need:
            data = get_with_backoff(f"{CG}/coins/{cid}/market_chart?vs_currency=usd&days=365", get, sleep)
            calls += 1
            sleep(CALL_GAP)
            if data:
                cl, vl = parse_chart(data)
                have.update(cl)
                if cid in ("bitcoin", "ethereum"):
                    vols_state.setdefault(cid, {}).update(vl)
            else:
                log(f"  [WARN] {cid} 일봉 실패")
        have[today] = c["price"]                                    # 오늘(UTC) 종가 = 지금 가격 — 다음 실행이 덮어쓴다
        closes_state[cid] = {d: have[d] for d in sorted(have)[-MAX_HISTORY:]}
        if cid in ("bitcoin", "ethereum") and c.get("vol24h_b") is not None:
            v = vols_state.setdefault(cid, {})
            v[today] = c["vol24h_b"] * 1e9
            vols_state[cid] = {d: v[d] for d in sorted(v)[-MAX_HISTORY:]}
        if save and i % SAVE_EVERY == 0:
            save(state)
    state["deferred_last_run"] = deferred
    if deferred:
        log(f"  [WARN] 시간 예산 초과 — 코인 {deferred}개 일봉은 다음 실행에서")
    # 유니버스에서 빠진 코인의 이력은 90일 뒤 정리(재진입 대비 보관)
    keep = {c["id"] for c in universe}
    for cid in list(closes_state):
        if cid not in keep and len(closes_state[cid]) and max(closes_state[cid]) < (now - timedelta(days=90)).strftime("%Y-%m-%d"):
            closes_state.pop(cid, None)
    hist_closes = {cid: series(m) for cid, m in closes_state.items() if cid in keep}
    return universe, hist_closes, vols_state, calls


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    now = datetime.now(KST)
    today = now.astimezone(timezone.utc).strftime("%Y-%m-%d")
    state = load_state(STATE_NAME)
    try:
        universe, hist_closes, hist_vols, calls = collect(state, now, save=lambda st: save_state(STATE_NAME, st))
    except Exception as e:
        print(f"[ERROR] 수집 실패: {e} — 기존 파일 보존")
        save_state(STATE_NAME, state)
        return 1
    save_state(STATE_NAME, state)
    out = analyze(universe, hist_closes, hist_vols, today)
    cov = out["universe"]["with_history"] / max(1, out["universe"]["n"])
    if cov < MIN_COVERAGE:
        print(f"[ERROR] 이력 보유 코인 {out['universe']['with_history']}/{out['universe']['n']} — 기존 파일 보존")
        return 1
    hist = [h for h in (state.get("history") or []) if h[0] != today]
    if out["score"] is not None:
        hist.append([today, out["score"]])
    state["history"] = hist[-400:]
    save_state(STATE_NAME, state)
    out["history"] = state["history"]
    out["counts"]["deferred"] = state.get("deferred_last_run", 0)
    out["xref"] = load_xref()
    out["generated_at"] = now.strftime("%Y-%m-%d %H:%M:%S KST")
    out["note"] = ("CoinGecko 시총 상위 100 코인(스테이블코인·래핑 제외)의 20/50/200일선 위 비율·신고가/신저가·상승/하락으로 한국 시장과 같은 규칙의 게이트를 만든다. "
                   "수급(외국인·기관) 데이터가 없어 모멘텀 연속(3일+ 연속 상승 + 20·50일선 위)과 BTC 대비 30일 상대강도로 대신한다. "
                   "일봉은 UTC 00:00 기준, 마지막 봉은 실행 시각의 현재가. 투자자문 아님.")
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    b = out["breadth"]
    print(f"[OK] {OUTPUT_FILE}  기준 {today} · 코인 {out['universe']['with_history']}/{out['universe']['n']} · 일봉 호출 {calls} · "
          f"점수 {out['score']} {out['grade']} · 게이트 {'열림' if out['gate']['open'] else '차단'} · 20일선 위 {b.get('pct_above_20')}% · 50일선 위 {b.get('pct_above_50')}% · 200일선 위 {b.get('pct_above_200')}%")
    for k, x in out["index"].items():
        bm = x.get("bounce_major") or {}
        print(f"    {k} {x.get('close')} 고점 대비 {x.get('drawdown_from_high_pct')}% · 저점 대비 +{x.get('rebound_from_low_pct')}% · 큰 파동 회복 {bm.get('retrace_pct')}%")
    print(f"    모멘텀 연속 {out['counts']['momentum']}개: " + " · ".join(f"{r['symbol']} +{r['streak']}일" for r in out["momentum"][:5]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
