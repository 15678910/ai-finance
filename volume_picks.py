"""거래량 돌파 후보 — 저녁 확정 (로컬 PC 18:30, KRX).

Context: 종목별 외국인·기관 수급은 장중에 없고, 네이버는 당일 18:36에도 전날 값을 준다. KRX는 18:30에 당일 값을 준다.
Problem: KRX는 GitHub IP를 막으므로 이 PC에서만 돌 수 있다.
Solution: docs/stock_charts.json(일봉)에 빠진 날짜를 KRX 전 종목 시세로 잇고, core/volume_rules.py 로 판정한 뒤
  그날 수급으로 확정·대기·회피를 나눈다. 장중 후보 화면이 쓸 기준값(base)과 성적(history·stats)도 함께 쓴다.

실행: python volume_picks.py [--seed N]   (--seed: 처음 한 번, 과거 N거래일을 소급해 성적을 채운다)
출력: docs/volume_picks.json · docs/volume_picks_state.json
"""
import argparse
import json
import os
import statistics
import sys
import time
from datetime import datetime, timedelta, timezone

from core import load_state, save_state
from core import volume_rules as R
import sector_map

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "docs")
MCAP_MIN = 0.5            # 조원 = 5,000억
MARKETS = ("KOSPI", "KOSDAQ")
INVESTORS = ("외국인", "기관합계", "개인")
MIN_FLOW_ROWS = 300       # 정상이면 시장마다 800~1,700행
CATCH_UP = 5              # PC가 꺼져 있던 날은 최근 5거래일까지 이어서 판정
HISTORY_MAX = 400


def load_sectors(now):
    return sector_map.load(os.path.join(DOCS, "sector_map.json"), now, pause=0.15)


def _read(name):
    with open(os.path.join(DOCS, name), encoding="utf-8") as f:
        return json.load(f)


def fetch_bars(stock, ymd):
    """{코드: (시,고,저,종,량,등락률)}. 휴장일(거래량 합 0)이면 {}."""
    out = {}
    for m in MARKETS:
        df = stock.get_market_ohlcv_by_ticker(ymd, market=m)
        if df is None or df.empty:
            continue
        for code, r in zip(df.index, df[["시가", "고가", "저가", "종가", "거래량", "등락률"]].itertuples(index=False)):
            out[str(code)] = tuple(float(x) for x in r)
    return out if sum(r[4] for r in out.values()) > 0 else {}


def fetch_flow(stock, ymd):
    """{코드: [외국인, 기관, 개인] 순매수대금}. 어느 투자자든 표가 비면 None(아직 집계 전)."""
    out = {}
    for k, inv in enumerate(INVESTORS):
        rows = 0
        for m in MARKETS:
            df = stock.get_market_net_purchases_of_equities(ymd, ymd, m, inv)
            if df is None or df.empty:
                continue
            rows += len(df)
            for code, v in df["순매수거래대금"].items():
                out.setdefault(str(code), [0, 0, 0])[k] = int(v)
        if rows < MIN_FLOW_ROWS:
            return None
    return out


def extend(charts, stock, now):
    """일봉을 오늘(장 마감 뒤)까지 잇는다. 가격 기준이 바뀐 종목(분할 등)은 뺀다. → 거래일 목록"""
    last = max(ch["d"][-1] for ch in charts.values())
    end = now.date() if (now.hour, now.minute) >= (16, 0) else now.date() - timedelta(days=1)
    day = datetime.strptime(last, "%Y-%m-%d").date() + timedelta(days=1)
    split = set()
    while day <= end:
        bars = fetch_bars(stock, day.strftime("%Y%m%d")) if day.weekday() < 5 else {}
        for code, ch in charts.items():
            b = bars.get(code)
            if not b:
                continue
            o, h, l, c, v, rate = b
            prev = c / (1 + rate / 100) if rate > -100 else 0
            if abs(prev / ch["c"][-1] - 1) > 0.02:
                split.add(code)
            for key, val in zip("dohlcv", (day.isoformat(), o, h, l, c, v)):
                ch[key].append(val)
        day += timedelta(days=1)
    for code in split:
        del charts[code]
    return sorted({d for ch in charts.values() for d in ch["d"]})


def base_at(ch, i):
    """i번째 봉까지로 만든 기준값(다음 거래일 판정용)."""
    s = max(0, i + 1 - 60)
    return R.baseline(ch["h"][s:i + 1], list(ch.get("cpre") or []) + ch["c"][:i + 1], ch["v"][s:i + 1], ch["d"][s:i + 1])


def evaluate(charts, info, flow, prev_day, day, sectors):
    res = {"confirmed": [], "waiting": [], "avoid": []}
    for code, x in info.items():
        ch = charts.get(code)
        if not ch or day not in ch["d"]:
            continue
        i = ch["d"].index(day)
        if i < 20 or ch["d"][i - 1] != prev_day:
            continue
        j = R.judge(base_at(ch, i - 1), *(ch[k][i] for k in "ohlcv"))
        if not j:
            continue
        f, inst, p = flow.get(code, [0, 0, 0])
        kind, why = R.classify(j, f, inst, p)
        if not kind:
            continue
        j.pop("signal")
        res[kind].append({**j, "avoid": why, "code": code, "name": x["name"], "market": x["market"], "mcap_b": x["mcap_b"],
                          "sectors": sectors["map"].get(code, []), "close": ch["c"][i],
                          "chg": round((ch["c"][i] / ch["c"][i - 1] - 1) * 100, 1),
                          "foreign": f, "inst": inst, "indiv": p, "both": f > 0 and inst > 0})
    for rows in res.values():
        rows.sort(key=lambda r: (not r["both"], -r["vol_x"]))
    return res


def settle(history, charts, info, days):
    """5·10거래일 뒤 수익률(r)과 같은 기간 대상 종목 중앙값 대비 초과분(x)을 채운다."""
    closes = {c: dict(zip(charts[c]["d"], charts[c]["c"])) for c in info if c in charts}
    market = {}
    for h in history:
        for n in (5, 10):
            if h.get(f"r{n}") is not None or h["date"] not in days or h["code"] not in closes:
                continue
            k = days.index(h["date"]) + n
            if k >= len(days):
                continue
            a, b = h["date"], days[k]
            own = closes[h["code"]]
            if not own.get(a) or not own.get(b):
                continue
            if (a, b) not in market:
                market[a, b] = statistics.median((m[b] / m[a] - 1) * 100 for m in closes.values() if m.get(a) and m.get(b))
            r = (own[b] / own[a] - 1) * 100
            h[f"r{n}"], h[f"x{n}"] = round(r, 1), round(r - market[a, b], 1)


def summarize(history):
    out = {}
    for n in (5, 10):
        r = [h[f"r{n}"] for h in history if h.get(f"r{n}") is not None]
        x = [h[f"x{n}"] for h in history if h.get(f"r{n}") is not None]
        out[f"d{n}"] = {"n": len(r), "median": round(statistics.median(r), 1), "excess": round(statistics.median(x), 1),
                        "win": round(sum(v > 0 for v in x) / len(x) * 100)} if r else {"n": 0}
    return out


def run(stock, now, seed=0):
    charts = {c: ch for c, ch in _read("stock_charts.json").items() if ch.get("d") and ch.get("c") and ch["c"][-1]}
    info = {s["code"]: s for s in _read("market_breadth.json")["stocks"] if (s.get("mcap_b") or 0) >= MCAP_MIN}
    sectors = load_sectors(now)
    days = extend(charts, stock, now)
    state = load_state("volume_picks", {"history": []}, DOCS)
    history = state["history"]
    done = state.get("last_date") or ""
    # 마지막 날은 다시 실행해도 목록을 새로 만든다(기록은 중복하지 않는다)
    todo = days[-seed:] if seed else sorted({d for d in days[-CATCH_UP:] if done and d > done} | {days[-1]})
    res = None
    for day in todo:
        k = days.index(day)
        flow = fetch_flow(stock, day.replace("-", "")) if k else None
        if flow is None:
            print(f"[volume_picks] {day} 투자자별 수급 없음")
            res = None
            continue
        res = evaluate(charts, info, flow, days[k - 1], day, sectors)
        history = [h for h in history if h["date"] != day] + [
            {"date": day, "seeded": bool(seed) and day != days[-1],
             **{f: r[f] for f in ("code", "name", "both", "lines", "broke_peak", "close", "sectors")}} for r in res["confirmed"]]
        if seed:
            time.sleep(0.5)
    if res is None:
        print("[volume_picks] 최신 거래일의 수급이 없어 기존 파일을 유지합니다")
        return 1
    history.sort(key=lambda h: h["date"])
    settle(history, charts, info, days)
    history = history[-HISTORY_MAX:]
    base = {}
    for code, x in info.items():
        ch = charts.get(code)
        b = base_at(ch, len(ch["d"]) - 1) if ch and ch["d"][-1] == days[-1] else None
        if b:
            base[code] = {**{k: round(v, 2) if isinstance(v, float) else v for k, v in b.items()},
                          "n": x["name"], "m": x["market"], "cap": x["mcap_b"], "s": sectors["map"].get(code, [])}
    out = {"generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "as_of": days[-1], **res, "stats": summarize(history),
           "history": history[::-1][:80], "sectors": sectors["names"], "base": {"as_of": days[-1], "stocks": base}}
    with open(os.path.join(DOCS, "volume_picks.json"), "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    save_state("volume_picks", {"last_date": days[-1], "history": history}, DOCS)
    print(f"[volume_picks] {days[-1]} 확정 {len(res['confirmed'])} · 대기 {len(res['waiting'])} · 회피 {len(res['avoid'])}"
          f" · 기준 {len(base)}종목 · 성적 {out['stats']}")
    return 0


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--seed", type=int, default=0)
    args = ap.parse_args()
    from core.krx import load_stock
    sys.exit(run(load_stock(), datetime.now(KST), args.seed))
