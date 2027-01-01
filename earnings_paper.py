"""
실적 급증 + 시장 반응 규칙의 모의 기록 (실제 매매 아님)
=======================================================
DART 실적 공시를 매일 읽어, 2027-01-01에 고정한 규칙(core/earnings_rules.py)에 맞는 종목을
'발표 이틀 뒤 시가에 샀다면' 60거래일 뒤 어떻게 됐는지 같은 날 대상 종목 전체 평균과 견준다.

  · 매수 전에 기록된 것만 성적에 넣는다(recorded_at < 매수일 09:00). 늦게 기록되면 '제외'.
  · 영업이익은 공시 원문의 값(잠정치)을 쓴다. 작년 같은 분기 값도 같은 공시에서 읽는다.
  · 잠정 공시가 없으면 정기보고서(fnlttMultiAcnt)로 계산한다.

실행: GitHub Actions earnings-paper.yml (평일 저녁 + 다음 날 아침). 로컬은 DART_API_KEY 필요.
출력: docs/earnings_paper.json · docs/earnings_paper_state.json
🚨 정보 제공용 · 투자자문 아님.
"""
import io
import json
import os
import re
import statistics
import sys
import time
import urllib.parse
import urllib.request
import zipfile
from bisect import bisect_left
from datetime import date, datetime, timedelta, timezone

from core import earnings_rules as R
from core.kr_universe import _fetch_market
from core.state_store import load_state, save_state
from dart_financials import _key

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "docs")
DART = "https://opendart.fss.or.kr/api"
CHART = "https://api.finance.naver.com/siseJson.naver"
UA = {"User-Agent": "Mozilla/5.0", "Referer": "https://finance.naver.com/"}
PERIODIC = re.compile(r"(?:\[[^\]]+\])?(사업|반기|분기)보고서 \((\d{4})\.(\d\d)\)")
REPORT = {3: "11013", 6: "11012", 9: "11014", 12: "11011"}
BUDGET_S = 900           # 공시 읽기 시간 예산 — 남은 것은 다음 실행에서 이어 읽는다
CALENDAR = "005930"     # 거래일 달력으로 쓰는 종목
RETRY_DAYS = 10          # 읽지 못한 공시를 다시 시도하는 기간
GRACE = 5                # 시세가 이 거래일 수만큼 늦어도 안 오면 끊긴 것으로 본다
MIN_LISTED = {"KOSPI": 800, "KOSDAQ": 1500}
KEEP = ("rcept_no", "rcept_dt", "stock_code", "corp_code", "corp_name", "report_nm")


class NotReady(Exception):
    """지금은 읽을 수 없음 — 다음 실행에서 다시 읽는다"""


def fetch_caps():
    """{보통주 코드: 시총(원)} — 두 시장 전 종목. 한쪽이라도 덜 받으면 그날 공시가 빠지므로 멈춘다"""
    out = {}
    for market, least in MIN_LISTED.items():
        rows = _fetch_market(market, 9999)
        if len(rows) < least:
            raise RuntimeError(f"{market} 시총 목록을 {len(rows)}종목만 받았습니다")
        out.update({r["code"]: r["mv_eok"] * 1e8 for r in rows if r["code"][-1] == "0"})
    return out


def _http(url, tries=3):
    for k in range(tries):
        try:
            return urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=30).read()
        except Exception as e:
            # 주소에 인증키가 있으므로 예외 내용은 찍지 않는다
            err = type(e).__name__
            time.sleep(3 * (k + 1))
    raise RuntimeError(f"요청 실패: {url.split('?')[0]} ({err})")


def dart(key, ep, **p):
    time.sleep(0.2)
    raw = _http(f"{DART}/{ep}.json?" + urllib.parse.urlencode({"crtfc_key": key, **p}))
    try:
        return json.loads(raw)
    except ValueError:                          # 점검 화면 등 — '쓸 수 없는 공시'로 오해하지 않게 한다
        raise RuntimeError(f"DART {ep} 응답이 JSON이 아님") from None


def dart_list(key, kind, start, end):
    out, page = [], 1
    while True:
        j = dart(key, "list", bgn_de=start, end_de=end, pblntf_ty=kind, page_no=page, page_count=100)
        if j.get("status") == "013":
            return out
        if j.get("status") != "000":
            raise RuntimeError(f"DART 목록 오류 {j.get('status')} {j.get('message')}")
        out += j["list"]
        if page >= int(j["total_page"]):
            return out
        page += 1


def filing_html(key, no):
    time.sleep(0.2)
    raw = _http(f"{DART}/document.xml?" + urllib.parse.urlencode({"crtfc_key": key, "rcept_no": no}))
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            raw = z.read(z.namelist()[0])
    except zipfile.BadZipFile:
        raise NotReady("공시 원문이 아직 없음")
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("cp949", "replace")


def accounts(key, corps, year, month):
    """{(종목, 'CFS'|'OFS'): (당기 영업이익, 누적 영업이익)} — 원화만"""
    out = {}
    for i in range(0, len(corps), 100):
        j = dart(key, "fnlttMultiAcnt", corp_code=",".join(corps[i:i + 100]), bsns_year=year, reprt_code=REPORT[month])
        if j.get("status") not in ("000", "013"):
            raise RuntimeError(f"DART 재무 오류 {j.get('status')} {j.get('message')}")
        for x in j.get("list", []):
            if x["account_nm"].startswith("영업이익") and (x.get("currency") or "KRW") == "KRW":
                out.setdefault((x["stock_code"], x["fs_div"]), (R.num(x.get("thstrm_amount")), R.num(x.get("thstrm_add_amount"))))
    return out


def quarter_profit(year_total, nine_months):
    return None if year_total is None or nine_months is None else year_total - nine_months


def report_profit(key, corp, code, year, month):
    """정기보고서로 (이번 분기, 작년 같은 분기) 영업이익. 연결 우선, 없으면 별도. 없으면 None"""
    got = {}
    for y in (year, year - 1):
        a = accounts(key, [corp], y, month)
        nine = accounts(key, [corp], y, 9) if month == 12 else {}
        for fs in ("CFS", "OFS"):
            v = a.get((code, fs), (None, None))[0]
            got[y, fs] = quarter_profit(v, nine.get((code, fs), (None, None))[1]) if month == 12 else v
    for fs in ("CFS", "OFS"):
        if got[year, fs] is not None and got[year - 1, fs] is not None:
            return got[year, fs], got[year - 1, fs]
    if got[year, "CFS"] is None and got[year, "OFS"] is None:
        raise NotReady("정기보고서 값이 아직 없음")     # 접수 직후에는 재무 자료에 늦게 반영될 수 있다
    return None


def read_filing(key, row):
    """공시 1건 → (연도, 분기, 이번 영업이익, 작년 영업이익). 쓸 수 없으면 ValueError"""
    m = PERIODIC.match(row["report_nm"].strip())
    if m:
        y, mo = int(m[2]), int(m[3])
        if mo not in REPORT or (m[1] == "사업") != (mo == 12):
            raise ValueError("12월 결산이 아님")
        v = report_profit(key, row["corp_code"], row["stock_code"], y, mo)
        if v is None:
            raise ValueError("정기보고서에 영업이익이 없음")
        return (y, mo // 3, *v)
    p = R.parse_filing(filing_html(key, row["rcept_no"]))
    y, mo = int(p["end"][:4]), int(p["end"][5:7])
    if not p["con"] and accounts(key, [row["corp_code"]], y - 1, mo).get((row["stock_code"], "CFS"), (None,))[0] is not None:
        raise ValueError("연결 실적이 있는 회사의 별도 실적")      # 검증과 같이 연결 공시나 정기보고서를 쓴다
    if p["kind"] == "q":
        return y, mo // 3, p["cur"], p["prev"]
    fs = "CFS" if p["con"] else "OFS"
    v = [quarter_profit(t, accounts(key, [row["corp_code"]], yy, 9).get((row["stock_code"], fs), (None, None))[1])
         for t, yy in ((p["cur"], y), (p["prev"], y - 1))]
    if None in v:
        raise ValueError("3분기 누적 실적이 없어 4분기를 계산하지 못함")
    return y, 4, *v


def fetch_chart(code, start, end):
    """{날짜: (시가, 종가, 거래량)} — 수정주가"""
    t = _http(f"{CHART}?symbol={code}&requestType=1&startTime={start}&endTime={end}&timeframe=day").decode("utf-8", "replace")
    return {f"{d[:4]}-{d[4:6]}-{d[6:]}": (float(o), float(c), int(v)) for d, o, c, v in
            re.findall(r'\["(\d{8})",\s*([\d.]+),\s*[\d.]+,\s*[\d.]+,\s*([\d.]+),\s*(\d+)', t)}


def already(state, row):
    """이미 잠정치로 기록한 분기의 정기보고서인가 (읽을 필요 없음)"""
    m = PERIODIC.match(row["report_nm"].strip())
    return bool(m) and any(h[1:4] == [row["stock_code"], int(m[2]), int(m[3]) // 3] for h in state["history"])


def wanted(rows, tracked, known):
    """실적 공시만, 날짜 순, 같은 날은 잠정 → 연결 먼저"""
    out = []
    for r in rows:
        name = r["report_nm"].strip()
        if r.get("stock_code") not in tracked or r["rcept_no"] in known or name.startswith("[기재정정]") or name.startswith("[첨부"):
            continue
        if re.match(r"(사업|반기|분기)보고서", name):
            rank = 2
        elif not R.skip_title(name):
            rank = 0 if "연결" in name else 1
        else:
            continue
        out.append((r["rcept_dt"], rank, r["rcept_no"], r))
    return [x[3] for x in sorted(out, key=lambda x: x[:3])]


def update(state, charts, shares, days, now):
    """시세로 신호·매수·보유·종료를 갱신한다. 네트워크 없음."""
    stamp = now.isoformat(timespec="seconds")
    for e in state["events"]:
        if not e["hit"] or e.get("result"):
            continue
        i = bisect_left(days, e["date"])
        if i < 1 or i + 1 >= len(days):
            continue
        rx = R.reaction(charts, shares, days, i, e["code"]) if e["code"] in charts else None
        if rx is None:
            if i + 1 + GRACE < len(days):
                e["result"] = "시세 없음"
            continue
        e["rx"] = round(rx, 5)
        if rx <= 0:
            e["result"] = "발표 뒤 시장보다 약함"
        elif not R.in_universe(charts[e["code"]], shares.get(e["code"]), days, i + 1):
            e["result"] = "대상 기준 미달"
        else:
            e["result"] = "신호"
            sig = days[i + 1]
            state["cohorts"].setdefault(sig, sorted(c for c in charts if R.in_universe(charts[c], shares.get(c), days, i + 1)))
            state["trades"].append({"code": e["code"], "name": e["name"], "y": e["y"], "q": e["q"], "date": e["date"], "s": e["s"], "rx": e["rx"],
                                    "signal_day": sig, "recorded_at": stamp, "status": "대기"})
    for t in state["trades"]:
        if t["status"] not in ("대기", "보유") or t["signal_day"] not in days:
            continue
        n = days.index(t["signal_day"]) + 1
        if n >= len(days):
            continue
        ch = charts.get(t["code"])
        if t["status"] == "대기":
            if t["recorded_at"] >= f"{days[n]}T09:00:00+09:00":
                t.update(status="제외", reason="매수 시각 뒤에 기록됨")
                continue
            if not ch or days[n] not in ch:
                if n + GRACE < len(days):
                    t.update(status="제외", reason="매수일 시세 없음")
                continue
            if R.held_return(ch, days, n, n) is None:
                t.update(status="제외", reason="매수일 거래정지")
                continue
            t.update(status="보유", entry_day=days[n])
        if not ch:
            print(f"[earnings_paper] {t['code']} 시세 없음 — 직전 값을 유지")
            if n + R.HOLD + GRACE <= len(days):      # 하루 빈 응답으로 성적을 확정하지 않는다
                if t.get("excess") is None:
                    t.update(status="제외", reason="시세가 끊겨 계산하지 못함")
                else:
                    t.update(status="종료", exit_day=days[n + R.HOLD - 1], reason="시세가 끊겨 마지막 값으로 종료")
            continue
        last = min(n + R.HOLD - 1, len(days) - 1)
        r = R.held_return(ch, days, n, last)
        base = [x for x in (R.held_return(charts[c], days, n, last) for c in state["cohorts"][t["signal_day"]] if c in charts) if x is not None]
        if r is None or len(base) < 100:
            print(f"[earnings_paper] {t['code']} 계산 불가(비교 {len(base)}종목) — 직전 값을 유지")
            continue
        t.update(days=last - n + 1, entry=ch[days[n]][0], price=R.close_at(ch, days, last), ret=round(r, 5), bench=round(R.mean(base), 5),
                 excess=round(r - R.mean(base) - R.COST, 5))
        if last == n + R.HOLD - 1:
            t.update(status="종료", exit_day=days[last])
    live = {t["signal_day"] for t in state["trades"] if t["status"] in ("대기", "보유")}
    state["cohorts"] = {d: c for d, c in state["cohorts"].items() if d in live}


def stats(trades, status):
    x = [t["excess"] for t in trades if t["status"] == status and t.get("excess") is not None]
    return {"n": len(x), "mean": round(sum(x) / len(x), 5), "median": round(statistics.median(x), 5),
            "win": round(sum(v > 0 for v in x) / len(x), 4)} if x else {"n": 0}


def add_event(state, row, parsed, cap, day_limit=100):
    """새 발표를 기록한다. 이미 있는 분기거나 너무 늦은 발표면 False"""
    y, q, cur, prev = parsed
    d = f"{row['rcept_dt'][:4]}-{row['rcept_dt'][4:6]}-{row['rcept_dt'][6:]}"
    end = date(y + (q == 4), q * 3 % 12 + 1, 1) - timedelta(days=1)
    if (date.fromisoformat(d) - end).days > day_limit or any(h[1] == row["stock_code"] and h[2] == y and h[3] == q for h in state["history"]):
        return False
    s = (cur - prev) / cap
    thr = R.threshold(state["history"], d)
    if thr is None:
        raise RuntimeError("직전 1년 발표 기록이 모자라 기준을 정할 수 없음")
    state["history"].append([d, row["stock_code"], y, q, round(s, 6)])
    state["events"].append({"code": row["stock_code"], "name": row["corp_name"], "y": y, "q": q, "date": d, "rcept_no": row["rcept_no"],
                            "cur": cur, "prev": prev, "s": round(s, 6), "thr": round(thr, 6), "hit": s >= thr})
    return True


def payload(state, days, now):
    ev = state["events"]
    return {
        "generated_at": now.isoformat(timespec="seconds"), "as_of": days[-1], "started": state["started"],
        "rule": {"min_cap": R.MIN_CAP, "min_value": R.MIN_VALUE, "top": R.TOP, "hold": R.HOLD, "cost": R.COST},
        "closed": stats(state["trades"], "종료"), "open": stats(state["trades"], "보유"),
        "events": len(ev), "hits": sum(e["hit"] for e in ev),
        "waiting": [{k: e[k] for k in ("code", "name", "y", "q", "date", "s")} for e in ev if e["hit"] and not e.get("result")],
        "trades": sorted(state["trades"], key=lambda t: t["signal_day"], reverse=True),
        "unread": list(state["unread"].values())[-20:],
    }


def run(now):
    key = _key()
    if not key:
        raise RuntimeError("DART_API_KEY 가 없습니다")
    state = load_state("earnings_paper", {}, DOCS)
    if not state.get("history"):
        raise RuntimeError("docs/earnings_paper_state.json 의 발표 기록이 없습니다")
    caps = fetch_caps()
    retry = state.setdefault("retry", {})
    big = {c for c, v in caps.items() if v >= R.MIN_CAP * 0.9}      # 얼마 전까지 5천억이던 종목 포함

    today = now.date()
    scan = date.fromisoformat(state["scanned"]) - timedelta(days=4)
    tracked = {h[1] for h in state["history"]} | {c for c, v in caps.items() if v >= R.MIN_CAP}
    listing = None
    try:
        rows = [r for kind in ("I", "A") for r in dart_list(key, kind, scan.strftime("%Y%m%d"), today.strftime("%Y%m%d"))]
    except RuntimeError as e:
        rows, listing = [], e                   # 진행 중인 기록은 갱신하고, 저장한 뒤 실패로 끝낸다
    rows = list({r["rcept_no"]: r for r in [*retry.values(), *rows]}.values())
    rows = wanted(rows, tracked | {r["stock_code"] for r in retry.values()}, set(state["seen"]))

    live = [t for t in state["trades"] if t["status"] in ("대기", "보유")]
    need = big | {r["stock_code"] for r in rows} | {e["code"] for e in state["events"] if e["hit"] and not e.get("result")}
    need |= {t["code"] for t in live} | {c for t in live for c in state["cohorts"].get(t["signal_day"], [])} | {CALENDAR}
    start, end = (today - timedelta(days=210)).strftime("%Y%m%d"), today.strftime("%Y%m%d")
    charts = {}
    for _ in range(2):                          # 빈 응답은 한 번 더 받는다
        for c in sorted(need - set(charts)):
            try:
                ch = fetch_chart(c, start, end)
            except RuntimeError:
                continue                        # 너무 많이 빠지면 아래 97% 검사에서 멈춘다
            if now.hour < 16:
                ch.pop(today.isoformat(), None)     # 장이 끝나지 않은 봉은 쓰지 않는다
            if ch:
                charts[c] = ch
            time.sleep(0.15)
    if CALENDAR not in charts or len(charts) < len(need) * 0.97:
        raise RuntimeError(f"시세를 {len(charts)}/{len(need)}종목만 받았습니다")
    days = sorted(charts[CALENDAR])
    shares = {c: caps[c] / R.close_at(charts[c], days, len(days) - 1) for c in charts if c in caps and R.close_at(charts[c], days, len(days) - 1)}

    added = deferred = failed = late = 0
    t0 = time.time()
    for r in rows:
        code, no = r["stock_code"], r["rcept_no"]
        d = f"{r['rcept_dt'][:4]}-{r['rcept_dt'][4:6]}-{r['rcept_dt'][6:]}"
        why = None
        if not already(state, r):
            if time.time() - t0 > BUDGET_S:
                deferred += 1
                retry[no] = {k: r[k] for k in KEEP if k in r}
                continue
            try:
                if code not in caps:
                    raise NotReady("시가총액을 알 수 없음")
                p = R.close_at(charts.get(code, {}), days, bisect_left(days, d) - 1)
                if not p or code not in shares:
                    raise NotReady("시세를 받지 못함")
                added += add_event(state, r, read_filing(key, r), p * shares[code])
            except ValueError as e:
                why = str(e)
            except (NotReady, RuntimeError) as e:
                failed += isinstance(e, RuntimeError)
                late += isinstance(e, NotReady)
                why = str(e)
                if (today - date.fromisoformat(d)).days <= RETRY_DAYS:
                    retry[no] = {k: r[k] for k in KEEP if k in r}
                    print(f"[earnings_paper] 다음에 다시 읽음 {code} {r['corp_name']}: {e}")
                    continue
        if why:
            state["unread"][no] = {"date": r["rcept_dt"], "code": code, "name": r["corp_name"], "title": r["report_nm"].strip(), "why": why}
            print(f"[earnings_paper] 건너뜀 {code} {r['corp_name']} {r['report_nm'].strip()}: {why}")
        retry.pop(no, None)
        state["seen"].append(no)
    update(state, charts, shares, days, datetime.now(KST))

    old = (today - timedelta(days=400)).isoformat()
    state["history"] = [h for h in state["history"] if h[0] >= old]
    state["events"] = [e for e in state["events"] if e["date"] >= old]
    state["seen"] = state["seen"][-3000:]
    state["unread"] = dict(list(state["unread"].items())[-50:])
    if not listing:                             # 미룬 공시는 retry 에 있으므로 날짜는 나아가도 된다
        state["scanned"] = today.isoformat()
    out = payload(state, days, now)
    with open(os.path.join(DOCS, "earnings_paper.json"), "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    if not save_state("earnings_paper", state, DOCS):
        raise RuntimeError("상태 저장 실패")
    print(f"[earnings_paper] {days[-1]} 기준 · 공시 {len(rows)}건 중 새 발표 {added} (미룸 {deferred}) · 급증 누계 {out['hits']} · 반응 대기 {len(out['waiting'])}"
          f" · 보유 {out['open']['n']} · 종료 {out['closed']['n']} · 재시도 {len(retry)}")
    if listing:
        raise listing
    if failed >= 3 or late >= 30:
        raise RuntimeError(f"공시 {failed + late}건을 읽지 못했습니다 (기록은 저장함, 다음 실행에서 다시 읽음)")


if __name__ == "__main__":
    run(datetime.now(KST))
    sys.exit(0)
