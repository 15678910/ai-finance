"""
미너비니 펀더멘털 — 분기 이익 가속 (DART 분기보고서, 스크리너 후보 종목만)
==========================================================================
미너비니는 차트(트렌드 템플릿·VCP)만 보지 않는다. 주도주의 공통점은 '분기 이익이 커지고, 그 증가율이
가속되는 것'(코드 33, SEPA 의 Earnings). 지금까지 스크리너는 가격·거래량만 봤다 — 이 수집기가 그 빈 칸을 채운다.

대상: docs/minervini.json 의 setups·breakouts·template_pass·near 에 오른 종목(≤ 약 130개). 시총 800 전체가 아니라
      후보에만 DART 를 부르는 이유는 하루 호출 한도(2만)와 시간 때문이다. 후보가 아닌 종목은 표에 '—'.

데이터: DART OpenAPI fnlttSinglAcntAll (전체 계정) — 분기보고서(11013 1Q · 11012 반기 · 11014 3Q)는 손익 항목에
      '당기 3개월'(thstrm_amount)과 '전기 3개월'(frmtrm_q_amount)을 함께 주므로 보고서 하나로 그 분기와 전년 동기가 나온다.
      4분기는 사업보고서(11011) 연간 − 3분기 누적(thstrm_add_amount)으로 만든다.
      연결(CFS) 우선, 없으면 별도(OFS). 보고서 7개/종목(올해 1Q·반기·3Q + 작년 1Q·반기·3Q·사업보고서).
      캐시: 한 번 받은 보고서는 docs/minervini_fundamentals_state.json 에 두고 다시 부르지 않는다(보고서는 안 바뀐다).

점수 (5개, 경험칙 — 미너비니의 수치를 한국 시장에 맞춰 완화)
  1. 최근 분기 순이익 YoY ≥ 25% 또는 흑자 전환
  2. 이익 가속: 최근 3개 분기 순이익 YoY 가 커지는 추세 (g0 > g1 > g2; g0 > g1 만이면 반점)
  3. 최근 분기 매출 YoY ≥ 10%
  4. 영업이익률(OPM) 전년 동기 대비 개선
  5. 최근 2개 분기 연속 흑자
  → 4점 이상 '통과'. 순이익은 지배주주 귀속이 있으면 그것, EPS 가 있으면 EPS 를 우선 쓴다.

출력: docs/minervini_fundamentals.json  {stocks:{code:{...}}, counts, as_of}
🚨 참고용 · 투자자문 아님. DART 는 분기보고서 제출(분기 말 + 45일) 뒤에야 반영된다.
"""

import io
import json
import os
import re
import sys
import time
import zipfile
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.state_store import load_state, save_state  # noqa: E402

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(BASE_DIR, "docs")
MINERVINI_FILE = os.path.join(DOCS, "minervini.json")
OUTPUT_FILE = os.path.join(DOCS, "minervini_fundamentals.json")
STATE_NAME = "minervini_fundamentals"
DART = "https://opendart.fss.or.kr/api"
UA = {"User-Agent": "Mozilla/5.0 (compatible; ai-finance-dashboard)"}
MAX_STOCKS = 150
CALL_GAP = 0.12                      # DART 예의(초)
REPRT = {"11013": 1, "11012": 2, "11014": 3, "11011": 4}       # reprt_code → 분기

# 손익 항목: (표준 account_id 후보, 계정명 키워드 후보)
ACCOUNTS = {
    "rev": (["ifrs-full_Revenue"], ["매출액", "수익(매출액)", "영업수익", "매출"]),
    "op": (["dart_OperatingIncomeLoss", "ifrs-full_ProfitLossFromOperatingActivities"], ["영업이익"]),
    "ni_owner": (["ifrs-full_ProfitLossAttributableToOwnersOfParent"], ["지배기업소유주지분", "지배기업의소유주", "지배주주"]),
    "ni": (["ifrs-full_ProfitLoss"], ["당기순이익", "분기순이익", "반기순이익"]),
    "eps": (["ifrs-full_BasicEarningsLossPerShare"], ["기본주당이익", "기본주당순이익", "주당이익"]),
}
DOC = [
    "최근 분기 순이익(EPS) 전년 동기 대비 25% 이상 또는 흑자 전환 — 미너비니: 주도주는 최근 분기 이익 증가율이 크다",
    "이익 가속: 최근 3개 분기의 YoY 증가율이 점점 커진다 (예 +10% → +30% → +60%). 둔화되는 종목은 베이스가 좋아도 실패 확률이 높다",
    "최근 분기 매출 전년 동기 대비 10% 이상 — 이익만 늘고 매출이 안 늘면 비용 절감일 뿐",
    "영업이익률이 전년 동기보다 개선 — 마진 확대는 이익 가속의 엔진",
    "최근 2개 분기 연속 흑자 — 적자 기업의 반등은 '턴어라운드'로 따로 본다",
    "→ 5개 중 4개 이상이면 통과. DART 분기보고서는 분기 말 + 45일 뒤 제출되므로 최신 분기가 비어 있을 수 있다",
]
NOTE = ("DART 분기보고서(연결 우선) 기반 분기 이익 가속 점검. 스크리너 후보 종목만 조회. 보고서 제출 지연·회계기준 차이·"
        "일회성 손익은 걸러내지 못하므로 사람이 공시를 확인해야 한다. 투자자문 아님.")


# ── DART 호출 ────────────────────────────────────────────────────────────────
def _key():
    k = os.environ.get("DART_API_KEY")
    if k:
        return k.strip()
    try:
        from core import get_secret
        return (get_secret("DART_API_KEY") or "").strip() or None
    except Exception:
        return None


def _get(url, timeout=25):
    return urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=timeout).read()


def corp_code_map(key, get=_get):
    """DART corpCode.zip → {종목코드6: 고유번호8}"""
    raw = get(f"{DART}/corpCode.xml?crtfc_key={key}", timeout=60)
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        xml = z.read(z.namelist()[0]).decode("utf-8", "replace")
    m = {}
    for blk in re.findall(r"<list>(.*?)</list>", xml, re.S):
        sc = re.search(r"<stock_code>\s*(\S+)\s*</stock_code>", blk)
        cc = re.search(r"<corp_code>\s*(\S+)\s*</corp_code>", blk)
        if sc and cc and sc.group(1).strip():
            m[sc.group(1).strip()] = cc.group(1).strip()
    return m


def fetch_report(key, corp, year, reprt, get=_get):
    """보고서 하나(연결 우선) → 원본 list 또는 None. 호출자가 캐시한다."""
    for fs in ("CFS", "OFS"):
        url = f"{DART}/fnlttSinglAcntAll.json?crtfc_key={key}&corp_code={corp}&bsns_year={year}&reprt_code={reprt}&fs_div={fs}"
        try:
            d = json.loads(get(url).decode("utf-8", "replace"))
        except Exception:
            continue
        if d.get("status") == "000" and d.get("list"):
            rows = [r for r in d["list"] if str(r.get("sj_div", "")) in ("IS", "CIS")]
            if rows:
                return {"fs_div": fs, "rows": rows}
        if d.get("status") == "020":                       # 한도 초과 — 더 부르지 않는다
            raise RuntimeError("DART 일일 한도 초과(020)")
    return None


# ── 파싱 (순수 함수) ─────────────────────────────────────────────────────────
def _num(s):
    try:
        v = str(s).replace(",", "").strip()
        if v in ("", "-", "None"):
            return None
        return float(v)
    except Exception:
        return None


def _pick(rows, ids, names, field):
    """rows 에서 계정 하나의 field 값. account_id 우선, 계정명 키워드 폴백."""
    for r in rows:
        if r.get("account_id") in ids:
            v = _num(r.get(field))
            if v is not None:
                return v
    for r in rows:
        nm = re.sub(r"[\s\.\d()IVXⅠ-Ⅹ]", "", str(r.get("account_nm", "")))
        if any(nm == n or nm.startswith(n) for n in names):
            v = _num(r.get(field))
            if v is not None:
                return v
    return None


def parse_quarter_report(rep):
    """분기보고서 → {cur:{rev,op,ni,eps}, prev:{...}} (당기 3개월 · 전기 3개월). 누적(add)도 돌려준다(4분기 계산용)."""
    rows = rep["rows"]
    out = {"cur": {}, "prev": {}, "cur_add": {}, "prev_add": {}}
    for k, (ids, names) in ACCOUNTS.items():
        out["cur"][k] = _pick(rows, ids, names, "thstrm_amount")
        out["prev"][k] = _pick(rows, ids, names, "frmtrm_q_amount")
        out["cur_add"][k] = _pick(rows, ids, names, "thstrm_add_amount")
        out["prev_add"][k] = _pick(rows, ids, names, "frmtrm_add_amount")
    return out


def parse_annual_report(rep):
    """사업보고서 → {cur:{...연간}, prev:{...전년 연간}}"""
    rows = rep["rows"]
    out = {"cur": {}, "prev": {}}
    for k, (ids, names) in ACCOUNTS.items():
        out["cur"][k] = _pick(rows, ids, names, "thstrm_amount")
        out["prev"][k] = _pick(rows, ids, names, "frmtrm_amount")
    return out


def _sub(a, b):
    return None if a is None or b is None else a - b


def build_quarters(reports):
    """reports: {(year, reprt): parsed} → [{q:'2026Q3', year, qn, rev, op, ni, eps, rev_prev, ...}] 최신순.
    4분기 = 사업보고서 연간 − 같은 해 3분기 누적."""
    quarters = {}
    for (year, reprt), p in reports.items():
        if not p:
            continue
        qn = REPRT.get(reprt)
        if qn in (1, 2, 3):
            quarters[(year, qn)] = {"year": year, "qn": qn, **{k: p["cur"].get(k) for k in ACCOUNTS}, **{k + "_prev": p["prev"].get(k) for k in ACCOUNTS}}
        elif qn == 4:
            q3 = reports.get((year, "11014"))
            if not q3:
                continue
            cur = {k: _sub(p["cur"].get(k), q3["cur_add"].get(k)) for k in ACCOUNTS}
            prev = {k: _sub(p["prev"].get(k), q3["prev_add"].get(k)) for k in ACCOUNTS}
            quarters[(year, 4)] = {"year": year, "qn": 4, **cur, **{k + "_prev": prev[k] for k in ACCOUNTS}}
    out = []
    for (year, qn), q in sorted(quarters.items(), reverse=True):
        q["q"] = f"{year}Q{qn}"
        out.append(q)
    return out


def yoy(cur, prev):
    """전년 동기 대비 % · 흑자전환 'turn' · 적자 'loss' · 계산 불가 None"""
    if cur is None or prev is None:
        return None
    if cur <= 0:
        return "loss"
    if prev <= 0:
        return "turn"
    return round((cur / prev - 1) * 100, 1)


def _profit_key(q):
    """이익 지표 우선순위: EPS > 지배주주 순이익 > 순이익"""
    for k in ("eps", "ni_owner", "ni"):
        if q.get(k) is not None and q.get(k + "_prev") is not None:
            return k
    for k in ("eps", "ni_owner", "ni"):
        if q.get(k) is not None:
            return k
    return "ni"


def score_fundamentals(quarters):
    """최신 분기부터 최대 3개 분기로 5개 항목 채점. 반환 dict(score, passed, checks, growth…)."""
    if not quarters:
        return {"score": None, "passed": False, "checks": [], "n_quarters": 0, "reason": "분기 데이터 없음"}
    pk = _profit_key(quarters[0])
    g = [yoy(q.get(pk), q.get(pk + "_prev")) for q in quarters[:3]]
    rg = [yoy(q.get("rev"), q.get("rev_prev")) for q in quarters[:3]]
    opm = [round(q["op"] / q["rev"] * 100, 1) if q.get("op") is not None and q.get("rev") else None for q in quarters[:3]]
    opm_prev = [round(q["op_prev"] / q["rev_prev"] * 100, 1) if q.get("op_prev") is not None and q.get("rev_prev") else None for q in quarters[:3]]
    num = lambda v: v if isinstance(v, (int, float)) else (999.0 if v == "turn" else -999.0 if v == "loss" else None)
    checks = []
    g0 = g[0]
    checks.append(("최근 분기 이익 YoY ≥ 25% 또는 흑자전환", g0 == "turn" or (isinstance(g0, (int, float)) and g0 >= 25),
                   "흑자전환" if g0 == "turn" else "적자" if g0 == "loss" else f"{g0:+.1f}%" if isinstance(g0, (int, float)) else "—"))
    gn = [num(x) for x in g]
    if len([x for x in gn if x is not None]) >= 3:
        accel = gn[0] > gn[1] > gn[2]
        half = gn[0] > gn[1]
    elif len([x for x in gn if x is not None]) >= 2 and gn[0] is not None and gn[1] is not None:
        accel = False
        half = gn[0] > gn[1]
    else:
        accel = half = False
    checks.append(("이익 가속 (YoY 가 커지는 추세)", accel, " → ".join(("흑전" if x == "turn" else "적자" if x == "loss" else f"{x:+.0f}%" if isinstance(x, (int, float)) else "—") for x in reversed(g))))
    r0 = rg[0]
    checks.append(("최근 분기 매출 YoY ≥ 10%", isinstance(r0, (int, float)) and r0 >= 10, f"{r0:+.1f}%" if isinstance(r0, (int, float)) else "—"))
    checks.append(("영업이익률 전년 동기 대비 개선", opm[0] is not None and opm_prev[0] is not None and opm[0] > opm_prev[0],
                   f"{opm[0]}% (전년 {opm_prev[0]}%)" if opm[0] is not None and opm_prev[0] is not None else "—"))
    two_pos = len(quarters) >= 2 and all((q.get(pk) or 0) > 0 for q in quarters[:2])
    checks.append(("최근 2개 분기 연속 흑자", two_pos, "흑자·흑자" if two_pos else "—"))
    score = sum(1 for _, ok, _ in checks if ok) + (0.5 if (half and not accel) else 0)
    return {"score": score, "passed": score >= 4, "profit_key": pk,
            "checks": [{"label": l, "ok": bool(ok), "value": v} for l, ok, v in checks],
            "growth": g, "rev_growth": rg, "opm": opm, "opm_prev": opm_prev, "n_quarters": len(quarters), "latest_q": quarters[0]["q"]}


# ── 수집 ──────────────────────────────────────────────────────────────────────
def expected_reports(now):
    """지금 시점에 제출돼 있을 보고서 (year, reprt) — 올해 분기 3개 + 작년 분기 3개 + 작년 사업보고서."""
    y = now.year
    out = [(y - 1, "11013"), (y - 1, "11012"), (y - 1, "11014"), (y - 1, "11011")]
    if (now.month, now.day) >= (5, 16):
        out.append((y, "11013"))
    if (now.month, now.day) >= (8, 15):
        out.append((y, "11012"))
    if (now.month, now.day) >= (11, 15):
        out.append((y, "11014"))
    if (now.month, now.day) < (4, 1):                        # 작년 사업보고서는 3월 말 뒤에야 — 그 전엔 재작년 것으로
        out.remove((y - 1, "11011")); out.append((y - 2, "11011")); out.append((y - 2, "11014"))
    return out


def candidate_codes(mn, limit=MAX_STOCKS):
    seen, out = set(), []
    for key in ("breakouts", "setups", "template_pass", "near"):
        for r in (mn.get(key) or []):
            c = r.get("code")
            if c and c not in seen:
                seen.add(c)
                out.append((c, r.get("name") or c))
    return out[:limit]


BUDGET_S = 12 * 60                   # 한 실행에서 DART 를 부르는 시간 상한 — 워크플로 작업 제한(35분) 안에 끝나야 캐시가 저장된다
SAVE_EVERY = 10                      # 종목 10개마다 상태 저장 (중간에 끊겨도 받은 보고서는 남긴다)
WORKERS = 4                          # 종목 하나의 보고서(최대 7개)를 동시에 받는 스레드 수 — DART 일일 한도(2만)에는 영향 없음


def collect(key, codes, cmap, state, now, get=_get, sleep=time.sleep, budget_s=BUDGET_S, save=None, clock=time.monotonic):
    """종목별 보고서 수집(캐시 사용) → {code: {name, corp, fs_div, quarters, fund}}. state['reports'][corp][f'{year}-{reprt}'] 에 파싱 결과 캐시.
    budget_s 를 넘기면 남은 종목은 캐시에 있는 보고서만으로 채점하고(없으면 '이번 실행 미수집'), 다음 실행이 이어서 받는다.
    2026-12-06 첫 실행이 25분 제한에 걸려 죽을 뻔했다 — 상태를 끝에서만 저장했다면 900회 호출이 전부 날아갔을 것."""
    cache = state.setdefault("reports", {})
    misses = state.setdefault("missing", {})                 # 못 받은 보고서는 날짜를 적어 두고 7일 뒤 재시도
    results, calls, deferred = {}, 0, 0
    today = now.strftime("%Y-%m-%d")
    t0 = clock()
    for i, (code, name) in enumerate(codes, 1):
        corp = cmap.get(code)
        if not corp:
            results[code] = {"name": name, "error": "DART 고유번호 없음"}
            continue
        reports, todo = {}, []
        over_budget = clock() - t0 > budget_s
        cc = cache.setdefault(corp, {})
        for (year, reprt) in expected_reports(now):
            ck = f"{year}-{reprt}"
            if ck in cc:
                reports[(year, reprt)] = cc[ck]
                continue
            last_miss = misses.get(f"{corp}:{ck}")
            if last_miss and (datetime.strptime(today, "%Y-%m-%d") - datetime.strptime(last_miss, "%Y-%m-%d")).days < 7:
                continue
            if over_budget:
                deferred += 1
                continue
            todo.append((year, reprt))
        # 한 종목의 보고서 7개를 동시에 받는다 — DART 응답이 건당 수 초라 직렬로는 12분에 130건뿐이었다(2026-12-06 첫 실행)
        def _one(yr):
            year, reprt = yr
            return yr, fetch_report(key, corp, year, reprt, get=get)
        if todo:
            with ThreadPoolExecutor(max_workers=min(WORKERS, len(todo))) as ex:
                fetched = list(ex.map(_one, todo))
            calls += len(todo)
            sleep(CALL_GAP)
            for (year, reprt), rep in fetched:
                ck = f"{year}-{reprt}"
                if rep:
                    parsed = parse_annual_report(rep) if reprt == "11011" else parse_quarter_report(rep)
                    parsed["fs_div"] = rep["fs_div"]
                    cc[ck] = parsed
                    reports[(year, reprt)] = parsed
                    misses.pop(f"{corp}:{ck}", None)
                else:
                    misses[f"{corp}:{ck}"] = today
        quarters = build_quarters(reports)
        fund = score_fundamentals(quarters)
        if not quarters and over_budget:
            fund["reason"] = "이번 실행 시간 예산 초과 — 다음 실행에서 수집"
        fs = next((p.get("fs_div") for p in reports.values() if p), None)
        results[code] = {"name": name, "corp": corp, "fs_div": fs, "quarters": quarters[:6], **fund}
        if save and i % SAVE_EVERY == 0:
            save(state)
    state["calls_last_run"] = calls
    state["deferred_last_run"] = deferred
    return results


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    key = _key()
    if not key:
        print("[SKIP] DART_API_KEY 미설정 — 기존 JSON 보존.")
        return 0
    now = datetime.now(KST)
    try:
        with open(MINERVINI_FILE, encoding="utf-8") as f:
            mn = json.load(f)
    except Exception as e:
        print(f"[ERROR] minervini.json 없음: {e}")
        return 1
    codes = candidate_codes(mn)
    if not codes:
        print("[WARN] 후보 종목 없음 — 보존")
        return 0
    try:
        cmap = corp_code_map(key)
    except Exception as e:
        print(f"[ERROR] corpCode 로드 실패: {e}")
        return 1
    state = load_state(STATE_NAME)
    try:
        results = collect(key, codes, cmap, state, now, save=lambda s: save_state(STATE_NAME, s))
    except RuntimeError as e:
        print(f"[ERROR] {e} — 지금까지 캐시만 저장")
        save_state(STATE_NAME, state)
        return 1
    save_state(STATE_NAME, state)
    scored = [r for r in results.values() if r.get("score") is not None]
    out = {
        "generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "as_of": mn.get("as_of"),
        "counts": {"candidates": len(codes), "scored": len(scored), "passed": sum(1 for r in scored if r.get("passed")),
                   "calls": state.get("calls_last_run", 0), "deferred": state.get("deferred_last_run", 0)},
        "stocks": results, "docs": DOC, "note": NOTE,
    }
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    c = out["counts"]
    print(f"[OK] {OUTPUT_FILE}  (후보 {c['candidates']} · 채점 {c['scored']} · 통과 {c['passed']} · DART 호출 {c['calls']} · 예산 초과로 미룸 {c['deferred']}건)")
    for code, r in results.items():
        if r.get("passed"):
            print(f"    ✅ {r['name']} {r['score']}점 · {r.get('latest_q')} · {' / '.join(ch['value'] for ch in r['checks'][:3])}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
