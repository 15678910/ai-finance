#!/usr/bin/env python3
"""노르웨이 국부펀드(NBIM, GPFG) 국내 상장주 보유 목록 → docs/nbim_kr_holdings.json

출처 A — nbim.no 'All investments' 페이지가 쓰는 공개 JSON (인증 없음, 2026-12-08 확인)
  /api/investments/v2/init.json        스냅샷 목록(반기: 6/30, 12/31)
  /api/investments/v2/{date}.json      전 자산 보유(1.6 MB). cc=KR 이고 eq 가 있는 행이 국내 주식
  필드: id(회사 고유, 스냅샷 간 동일) · n(영문명) · eq.vid(KRX 6자리, 가끔 빈칸) · a.e(USD) · a.n(NOK)
        o(지분율 %) · eq.v(의결권 %) · eq.s(섹터)
출처 B — DART 대량보유(5%) 보고, 보고자 'NorgesBank' (반기 사이 큰 변동 보조)
  list.json?pblntf_detail_ty=D001 (회사 지정 없이 3개월 창) → flr_nm 필터 → majorstock.json 으로 지분율
  DART 보고자는 법적 소유자 Norges Bank 이므로 GPFG + 외환보유액 주식을 합친 지분일 수 있다.

설계: side-session-notes/NBIM_KR_HOLDINGS_DESIGN.md (2026-12-08 승인)
"""

import json
import math
import os
import re
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.state_store import load_state, save_state  # noqa: E402

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(BASE_DIR, "docs")
OUTPUT_FILE = os.path.join(DOCS, "nbim_kr_holdings.json")
STATE_NAME = "nbim_kr_holdings"      # DART 증분 상태(작음, 매일 바뀜)
ROWS_STATE = "nbim_kr_rows"           # NBIM 스냅샷 행 캐시(약 300 KB, 반기마다 바뀜) — 매일 커밋되지 않게 분리
NBIM = "https://www.nbim.no/api/investments/v2"
NBIM_PAGE = "https://www.nbim.no/en/investments/all-investments/"
DART = "https://opendart.fss.or.kr/api"
UA = {"User-Agent": "Mozilla/5.0 (compatible; ai-finance-dashboard)", "Accept": "application/json"}

BUDGET_S = 15 * 60          # DART 백필 시간 상한 — 넘으면 다음 실행에서 이어 받는다
DART_BACKFILL_FROM = "20240101"
DART_WINDOW_DAYS = 90       # 회사 지정 없는 list.json 은 3개월 창 제한
MAX_EVENTS = 300
FLAT_PP = 0.05              # 지분율 변화가 이보다 작으면 '유지'
MIN_KR_ROWS = 100           # 이보다 적으면 형식 변경으로 보고 기존 파일 보존
MAX_BYTES = 20_000_000      # 응답 크기 상한(스냅샷은 약 1.6 MB)
MAX_PAGES = 100             # DART 목록 한 창의 페이지 상한(평소 3개월 창 약 31쪽) — 일일 호출 한도 보호

RE_DATE_FILE = re.compile(r"^\d{4}-\d{2}-\d{2}\.json$")
RE_ID = re.compile(r"^[a-z0-9]{1,24}$")
RE_CODE = re.compile(r"^\d{6}$")
RE_RCEPT = re.compile(r"^\d{14}$")
RE_CORP = re.compile(r"^\d{8}$")


class SchemaError(Exception):
    pass


# ── HTTP ──────────────────────────────────────────────────────────────────────
def _get_json(url, timeout=60):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        body = resp.read(MAX_BYTES + 1)
    if len(body) > MAX_BYTES:
        raise SchemaError(f"응답이 {MAX_BYTES} 바이트를 넘음")
    return json.loads(body.decode("utf-8-sig"), parse_constant=_reject_const)


def _reject_const(c):
    raise SchemaError(f"JSON 에 {c} 상수")   # NaN/Infinity 가 상태에 들어가면 매 실행이 실패한다


def _num(x):
    ok = isinstance(x, (int, float)) and not isinstance(x, bool) and math.isfinite(x)
    return x if ok else None


# ── 출처 A: NBIM ──────────────────────────────────────────────────────────────
def parse_snapshots(init):
    """init.json → [{date, label, file}] 최신순. 파일명은 날짜 형식만 통과(URL 조립용)."""
    try:
        details = init["data"]["details"]
    except (KeyError, TypeError):
        raise SchemaError("init.json: data.details 없음")
    out = []
    for d in details or []:
        f = str(d.get("fileName") or "")
        if not RE_DATE_FILE.fullmatch(f):
            continue
        out.append({"date": f[:10], "label": str(d.get("label") or f[:10])[:20], "file": f})
    if not out:
        raise SchemaError("init.json: 스냅샷 0개")
    return sorted(out, key=lambda s: s["date"], reverse=True)


def pick_snapshots(snaps):
    """최신 · 직전 · 전년 같은 시점(H1↔H1, 연말↔연말)."""
    cur = snaps[0]
    prev = snaps[1] if len(snaps) > 1 else None
    y, md = int(cur["date"][:4]), cur["date"][5:]
    yoy = next((s for s in snaps if s["date"] == f"{y - 1}-{md}"), None)
    return cur, prev, yoy


def parse_kr_rows(payload):
    """{date}.json → {id: row} 국내 주식만."""
    data = payload.get("data") if isinstance(payload, dict) else None
    if not isinstance(data, list):
        raise SchemaError("snapshot: data 배열 없음")
    rows = {}
    for x in data:
        if not isinstance(x, dict) or x.get("cc") != "KR" or not isinstance(x.get("eq"), dict):
            continue
        rid = str(x.get("id") or "")
        if not RE_ID.fullmatch(rid):
            continue
        eq, a = x["eq"], x.get("a") or {}
        code = str(eq.get("vid") or "")
        rows[rid] = {
            "code": code if RE_CODE.fullmatch(code) else None,
            "name": str(x.get("n") or "")[:120],
            "sector": str(eq.get("s") or "")[:40],
            "value_usd": _num(a.get("e")),
            "value_nok": _num(a.get("n")),
            "own_pct": _num(x.get("o")),
            "vote_pct": _num(eq.get("v")),
        }
    if len(rows) < MIN_KR_ROWS:
        raise SchemaError(f"snapshot: 국내 주식 {len(rows)}행 — 형식 변경 의심")
    return rows


def _pp(a, b):
    return None if a is None or b is None else round(a - b, 2)


def _chg_pct(a, b):
    return None if a is None or not b else round((a / b - 1) * 100, 1)


def _kr(names, code):
    return (names or {}).get(code) or None if code else None


_SUFFIX = re.compile(r"\b(co|ltd|inc|corp|corporation|company|limited)\b")


def norm_eng(name):
    """영문 회사명 비교용: 소문자 · 접미사(Co Ltd/Inc/Corp…)와 기호 제거."""
    s = _SUFFIX.sub(" ", str(name or "").lower().replace("&", " and "))
    return re.sub(r"[^a-z0-9]", "", s)


def held_codes(cache):
    return {r["code"] for rows in cache.values() for r in rows.values() if r.get("code")}


def codeless_names(cache):
    return {norm_eng(r["name"]) for rows in cache.values() for r in rows.values() if not r.get("code")} - {""}


def fetch_corp_list(key):
    """DART corpCode.xml → [(stock_code, 한글명, 영문명)] 상장사만."""
    import io
    import zipfile
    import xml.etree.ElementTree as ET
    req = urllib.request.Request(f"{DART}/corpCode.xml?crtfc_key={key}", headers=UA)
    with urllib.request.urlopen(req, timeout=60) as resp:
        body = resp.read(MAX_BYTES + 1)
    if len(body) > MAX_BYTES:
        raise SchemaError("corpCode.xml 이 너무 큼")
    cap = 10 * MAX_BYTES                      # ZIP 머리의 크기 값은 믿지 않고 실제로 읽은 양으로 자른다
    with zipfile.ZipFile(io.BytesIO(body)) as zf:
        names = zf.namelist()
        member = "CORPCODE.xml" if "CORPCODE.xml" in names else names[0]
        with zf.open(member) as xf:
            data = xf.read(cap + 1)
    if len(data) > cap:
        raise SchemaError("corpCode.xml 압축 해제 크기 초과")
    root = ET.fromstring(data)
    out = []
    for el in root.iter("list"):
        sc = (el.findtext("stock_code") or "").strip()
        if RE_CODE.fullmatch(sc):
            out.append((sc, (el.findtext("corp_name") or "").strip()[:60], (el.findtext("corp_eng_name") or "").strip()))
    return out


def ensure_kr_names(rows_state, cache, key, corp_list=None, log=print):
    """종목코드 → 한글 회사명, 코드 없는 행은 영문명이 딱 하나 맞을 때만 코드로 이어 준다(DART corpCode.xml).
    처음 보는 코드·이름이 있을 때만 받는다. 상태가 바뀌었으면 True."""
    names = rows_state.setdefault("kr_names", {})
    eng_codes = rows_state.setdefault("eng_codes", {})
    miss_codes = held_codes(cache) - set(names)
    miss_eng = codeless_names(cache) - set(eng_codes)
    if not (miss_codes or miss_eng) or not key:
        return False
    try:
        corps = (corp_list or fetch_corp_list)(key)
    except Exception as e:
        log(f"  [WARN] 한글 종목명 조회 실패: {type(e).__name__} — 영문명으로 표시")
        return False
    kr_by_code = {c: kr for c, kr, _ in corps}
    by_eng = {}
    for c, _, en in corps:
        n = norm_eng(en)
        if n:
            by_eng.setdefault(n, set()).add(c)
    for n in miss_eng:                        # 동명이 여럿이면 잇지 않는다
        hit = by_eng.get(n) or set()
        eng_codes[n] = next(iter(hit)) if len(hit) == 1 else ""
        if eng_codes[n]:
            miss_codes.add(eng_codes[n])
    for code in miss_codes:                   # 못 찾은 코드는 "" 로 적어 매일 다시 받지 않는다
        names[code] = kr_by_code.get(code, "")
    return True


def build_holdings(cur, prev, yoy, names=None, eng_codes=None):
    """현재 보유 + 직전/전년 대비. id 로 조인하고 종목코드는 어느 스냅샷에서든 채운다."""
    code_by_id = {}
    for snap in (yoy or {}, prev or {}, cur):
        for rid, r in snap.items():
            if r["code"]:
                code_by_id[rid] = r["code"]
            elif rid not in code_by_id and (eng_codes or {}).get(norm_eng(r["name"])):
                code_by_id[rid] = eng_codes[norm_eng(r["name"])]
    holdings = []
    for rid, r in cur.items():
        y = (yoy or {}).get(rid)
        p = (prev or {}).get(rid)
        yoy_pp = _pp(r["own_pct"], y["own_pct"]) if y else None
        if yoy is None:
            status = None
        elif y is None:
            status = "new"
        elif yoy_pp is None or abs(yoy_pp) < FLAT_PP:
            status = "flat"
        else:
            status = "up" if yoy_pp > 0 else "down"
        holdings.append({
            **r, "id": rid, "code": code_by_id.get(rid), "name_kr": _kr(names, code_by_id.get(rid)),
            "yoy_own_pp": yoy_pp,
            "yoy_value_pct": _chg_pct(r["value_usd"], y["value_usd"]) if y else None,
            "prev_own_pp": _pp(r["own_pct"], p["own_pct"]) if p else None,
            "status": status,
        })
    holdings.sort(key=lambda h: -(h["value_usd"] or 0))
    exited = []
    for rid, y in (yoy or {}).items():
        if rid not in cur:
            exited.append({"id": rid, "code": code_by_id.get(rid), "name": y["name"], "name_kr": _kr(names, code_by_id.get(rid)),
                           "sector": y["sector"],
                           "own_pct_prev": y["own_pct"], "value_usd_prev": y["value_usd"]})
    exited.sort(key=lambda e: -(e["value_usd_prev"] or 0))
    return holdings, exited


def collect_nbim(state, get=_get_json, log=print):
    """스냅샷 행을 상태에 캐시 — 새 스냅샷이 나왔을 때만 1.6 MB 를 받는다."""
    snaps = parse_snapshots(get(f"{NBIM}/init.json"))
    cur, prev, yoy = pick_snapshots(snaps)
    cache = state.setdefault("nbim_rows", {})
    need = [s for s in (cur, prev, yoy) if s]
    for s in need:
        if s["date"] not in cache:
            log(f"  NBIM {s['label']} ({s['date']}) 내려받는 중")
            cache[s["date"]] = parse_kr_rows(get(f"{NBIM}/{urllib.parse.quote(s['file'])}"))
    keep = {s["date"] for s in need}
    for d in list(cache):
        if d not in keep:
            cache.pop(d)
    return cur, prev, yoy, cache


# ── 출처 B: DART ──────────────────────────────────────────────────────────────
def _dart_key():
    k = os.environ.get("DART_API_KEY")
    if k:
        return k.strip()
    try:
        from core import get_secret
        return (get_secret("DART_API_KEY") or "").strip() or None
    except Exception:
        return None


def _is_norges(s):
    s = re.sub(r"[\s.,]", "", str(s or "")).lower()
    return "norgesbank" in s or "노르웨이중앙은행" in s


def dart_windows(start, end, days=DART_WINDOW_DAYS):
    """YYYYMMDD 구간을 days 일 창으로 나눈다."""
    s = datetime.strptime(start, "%Y%m%d")
    e = datetime.strptime(end, "%Y%m%d")
    out = []
    while s <= e:
        w = min(s + timedelta(days=days - 1), e)
        out.append((s.strftime("%Y%m%d"), w.strftime("%Y%m%d")))
        s = w + timedelta(days=1)
    return out


def dart_list_norges(key, bgn, end, get=_get_json):
    """D001(주식등의대량보유상황보고서) 중 보고자 Norges Bank. None = 조회 실패."""
    hits, page = [], 1
    while True:
        q = urllib.parse.urlencode({"crtfc_key": key, "bgn_de": bgn, "end_de": end,
                                    "pblntf_detail_ty": "D001", "page_no": page, "page_count": 100})
        d = get(f"{DART}/list.json?{q}", timeout=30)
        st = d.get("status")
        if st == "013":
            return hits
        if st != "000":
            return None
        for r in d.get("list") or []:
            if _is_norges(r.get("flr_nm")) and RE_CORP.fullmatch(str(r.get("corp_code") or "")):
                hits.append({"corp_code": r["corp_code"], "corp_name": str(r.get("corp_name") or "")[:60],
                             "code": r.get("stock_code") if RE_CODE.fullmatch(str(r.get("stock_code") or "")) else None})
        if page >= int(d.get("total_page") or 1):
            return hits
        page += 1
        if page > MAX_PAGES:
            return None


def dart_majorstock(key, corp_code, get=_get_json):
    q = urllib.parse.urlencode({"crtfc_key": key, "corp_code": corp_code})
    d = get(f"{DART}/majorstock.json?{q}", timeout=30)
    if d.get("status") == "013":
        return []
    if d.get("status") != "000":
        return None
    out = []
    for r in d.get("list") or []:
        rn = str(r.get("rcept_no") or "")
        if not _is_norges(r.get("repror")) or not RE_RCEPT.fullmatch(rn):
            continue
        out.append({"rcept_no": rn, "rcept_dt": str(r.get("rcept_dt") or "")[:10],
                    "stkrt": _float(r.get("stkrt")), "stkrt_irds": _float(r.get("stkrt_irds")),
                    "stkqy": _int(r.get("stkqy")), "report_resn": str(r.get("report_resn") or "").strip()[:160]})
    return out


def _float(s):
    try:
        v = float(str(s).replace(",", ""))
        return v if math.isfinite(v) else None
    except (TypeError, ValueError):
        return None


def _int(s):
    try:
        return int(str(s).replace(",", ""))
    except (TypeError, ValueError):
        return None


def collect_dart(state, key, today, get=_get_json, log=print, save=None, clock=time.monotonic,
                 budget_s=BUDGET_S, sleep=time.sleep):
    """마지막 처리일 다음 날부터 오늘까지 창 단위로 이어 받는다. 창 하나가 끝날 때마다 상태 저장."""
    t0 = clock()
    last = state.get("dart_last_de")
    start = DART_BACKFILL_FROM if not last else (datetime.strptime(last, "%Y%m%d") - timedelta(days=3)).strftime("%Y%m%d")
    events = state.setdefault("dart_events", {})
    corps = state.setdefault("dart_corps", {})
    deferred = 0
    for bgn, end in dart_windows(start, today):
        if clock() - t0 > budget_s:
            deferred += 1
            continue
        hits = dart_list_norges(key, bgn, end, get=get)
        if hits is None:
            log(f"  [DART] {bgn}~{end} 목록 조회 실패 — 다음 실행에서 다시")
            break
        ok = True
        for c in {h["corp_code"]: h for h in hits}.values():
            if clock() - t0 > budget_s:
                ok = False
                break
            rows = dart_majorstock(key, c["corp_code"], get=get)
            sleep(0.2)
            if rows is None:            # 실패한 창은 처리일을 넘기지 않는다 — 다음 실행이 같은 창을 다시 본다
                ok = False
                continue
            corps[c["corp_code"]] = {"name": c["corp_name"], "code": c["code"]}
            for r in rows:
                events[r["rcept_no"]] = {**r, "corp_code": c["corp_code"]}
        if not ok:
            log(f"  [DART] {bgn}~{end} 지분 조회 일부 실패·시간 초과 — 다음 실행에서 다시")
            deferred += 1
            break
        state["dart_last_de"] = end
        if save:
            save(state)
    if len(events) > MAX_EVENTS:
        for rn in sorted(events)[:-MAX_EVENTS]:
            events.pop(rn)
    state["dart_deferred"] = deferred
    return deferred


def build_dart(state):
    """회사별 최신 공시(현재 5% 이상 여부) + 최근 공시 목록."""
    corps = state.get("dart_corps") or {}
    events = sorted((state.get("dart_events") or {}).values(), key=lambda e: (e["rcept_dt"], e["rcept_no"]), reverse=True)
    def row(e):
        c = corps.get(e["corp_code"]) or {}
        return {"code": c.get("code"), "name": c.get("name"), "rcept_dt": e["rcept_dt"], "rcept_no": e["rcept_no"],
                "stkrt": e["stkrt"], "stkrt_irds": e["stkrt_irds"], "report_resn": e["report_resn"]}
    latest = {}
    for e in events:
        latest.setdefault(e["corp_code"], row(e))
    return sorted(latest.values(), key=lambda r: -(r["stkrt"] or 0)), [row(e) for e in events[:40]]


# ── 출력 ──────────────────────────────────────────────────────────────────────
def build_output(cur, prev, yoy, cache, state, now, names=None, eng_codes=None):
    rows = cache[cur["date"]]
    holdings, exited = build_holdings(rows, cache.get(prev["date"]) if prev else None,
                                      cache.get(yoy["date"]) if yoy else None, names, eng_codes)
    dart_latest, dart_recent = build_dart(state)
    tot_usd = sum(h["value_usd"] or 0 for h in holdings)
    tot_nok = sum(h["value_nok"] or 0 for h in holdings)
    snap = lambda s: {"date": s["date"], "label": s["label"]} if s else None  # noqa: E731
    return {
        "generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"),
        "source_url": NBIM_PAGE,
        "snapshot": snap(cur), "prev_snapshot": snap(prev), "yoy_snapshot": snap(yoy),
        "summary": {"count": len(holdings), "total_usd": round(tot_usd), "total_nok": round(tot_nok),
                    "new": sum(h["status"] == "new" for h in holdings),
                    "up": sum(h["status"] == "up" for h in holdings),
                    "down": sum(h["status"] == "down" for h in holdings),
                    "exited": len(exited),
                    "pct5": sum((h["own_pct"] or 0) >= 5 for h in holdings)},
        "holdings": holdings,
        "exited": exited,
        "dart_5pct": dart_latest,
        "dart_recent": dart_recent,
        "dart_last_de": state.get("dart_last_de"),
        "dart_deferred": state.get("dart_deferred", 0),
        "note": ("노르웨이 국부펀드(GPFG) 국내 상장주 보유. 평가액·지분율은 NBIM 공개 스냅샷(반기 6/30, 연말 12/31) 기준 — "
                 "전년 대비는 1년 전 같은 시점과 비교. DART 5% 공시는 보고자 Norges Bank 전체 기준(외환보유액 포함 가능). 투자자문 아님."),
    }


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    now = datetime.now(KST)
    state = load_state(STATE_NAME)
    rows_state = load_state(ROWS_STATE)
    before = sorted(rows_state.get("nbim_rows") or {})
    try:
        cur, prev, yoy, cache = collect_nbim(rows_state)
    except Exception as e:
        print(f"[ERROR] NBIM 수집 실패: {type(e).__name__}: {e} — 기존 파일 보존")
        return 1
    key = _dart_key()
    named = ensure_kr_names(rows_state, cache, key)
    if named or sorted(cache) != before:
        save_state(ROWS_STATE, rows_state)
    if key:
        try:
            collect_dart(state, key, now.strftime("%Y%m%d"), save=lambda st: save_state(STATE_NAME, st))
        except Exception as e:
            print(f"[WARN] DART 수집 중단: {type(e).__name__} — NBIM 자료만 갱신")
        save_state(STATE_NAME, state)
    else:
        print("[SKIP] DART_API_KEY 미설정 — DART 5% 공시는 기존 상태 유지")
    out = build_output(cur, prev, yoy, cache, state, now, rows_state.get("kr_names"), rows_state.get("eng_codes"))
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    s = out["summary"]
    print(f"[OK] {OUTPUT_FILE}  기준 {cur['label']} · {s['count']}종목 · 총 ${s['total_usd'] / 1e9:.1f}B · "
          f"신규 {s['new']} · 증가 {s['up']} · 감소 {s['down']} · 전량매도 {s['exited']} · "
          f"DART 5% {len(out['dart_5pct'])}종목 (~{out['dart_last_de']}, 미처리 창 {out['dart_deferred']})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
