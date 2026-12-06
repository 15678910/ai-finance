"""
대차잔고 모니터 — 금융투자협회(KOFIA FreeSIS) 종목별 대차거래 잔고 (로컬 PC 전용)
================================================================================
대차잔고 = 빌려 간 주식 중 아직 갚지 않은 수량. 공매도의 앞 단계(대기 수요)이고 공매도 잔고(T+2)보다 이틀 빠르다.
KOFIA·세이브로는 GitHub 데이터센터 IP를 막는다(2026-12-06 점검: 연결 실패) → 작업 스케줄러 18:30 로컬 실행에만 붙는다. 로그인 불필요.

실행 방식 — 2단계
  1) 진단: FreeSIS 통계 API(POST meta/getMetaDataList.do)에 '종목별 대차거래' 후보 메뉴 몇 개를 차례로 물어 응답 열 이름·표본 행을
     docs/loan_balance_probe.json 에 남긴다. 이 세션(샌드박스)에서는 협회에 접근할 수 없어 메뉴 ID·열 이름을 미리 확정하지 못했다.
  2) 파싱: 응답 열 중 6자리 종목코드·한글 종목명·숫자(잔고)를 휴리스틱으로 찾아 docs/loan_balance.json 을 쓴다.
     잔고 열을 못 찾으면 숫자 열을 전부 보존해 두고 '확정 필요'로 표시한다 — 첫 실행 뒤 probe 파일을 보고 파서를 확정한다.

출력: docs/loan_balance.json {asof, stocks:{code:{name, balance, chg5, chg20, series}}, mapping, status}
상태: docs/loan_balance_state.json {hist:{code:{date: balance}}}
🚨 참고용 · 투자자문 아님. 대차잔고에는 공매도 외 목적(ETF 설정·결제·차익거래)도 섞여 있다.
"""

import json
import os
import re
import sys
import urllib.request
import http.cookiejar
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.state_store import load_state, save_state  # noqa: E402

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(BASE_DIR, "docs")
OUTPUT_FILE = os.path.join(DOCS, "loan_balance.json")
PROBE_FILE = os.path.join(DOCS, "loan_balance_probe.json")
STATE_NAME = "loan_balance"
FREESIS = "https://freesis.kofia.or.kr"
META_URL = f"{FREESIS}/meta/getMetaDataList.do"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) ai-finance-dashboard"
# 후보 메뉴(serviceId) — FreeSIS '주식 › 대차거래' 아래 항목으로 추정. 첫 로컬 실행의 probe 로 확정한다.
CANDIDATES = [
    ("STATSCU0100000080BO", "종목별 대차거래 잔고(추정)"),
    ("STATSCU0100000090BO", "종목별 대차거래 체결(추정)"),
    ("STATSCU0100000070BO", "대차거래 추이(시장 합계, 추정)"),
    ("STATSCU0100000100BO", "대차거래 잔고 상위(추정)"),
]
KEEP_DAYS = 60
MIN_ROWS = 50                  # 종목별 표로 인정하려면 이 이상 행


# ── HTTP ──────────────────────────────────────────────────────────────────────
def _opener():
    cj = http.cookiejar.CookieJar()
    return urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))


def fetch_meta(obj_nm, frm, to, opener=None, extra=None, timeout=30):
    """FreeSIS 통계 API 호출 → dict. 세션 쿠키를 위해 먼저 메뉴 페이지를 GET 한다."""
    opener = opener or _opener()
    service = obj_nm[:-2]
    referer = f"{FREESIS}/stat/FreeSIS.do?parentDivId=MSIS40000000000000&serviceId={service}"
    try:
        opener.open(urllib.request.Request(referer, headers={"User-Agent": UA}), timeout=timeout).read()
    except Exception:
        pass
    body = {"dmSearch": {"tmpV40": "1000000", "tmpV41": "1", "tmpV1": "D", "tmpV45": frm, "tmpV46": to, "OBJ_NM": obj_nm}}
    if extra:
        body["dmSearch"].update(extra)
    req = urllib.request.Request(META_URL, data=json.dumps(body).encode("utf-8"),
                                 headers={"User-Agent": UA, "Content-Type": "application/json", "Referer": referer, "Accept": "application/json"})
    raw = opener.open(req, timeout=timeout).read().decode("utf-8", "replace")
    return json.loads(raw)


def rows_of(payload):
    """응답에서 행 목록을 꺼낸다 (ds1 · ds2 · 첫 list 값)."""
    if not isinstance(payload, dict):
        return []
    for k in ("ds1", "ds2", "ds3"):
        v = payload.get(k)
        if isinstance(v, list) and v:
            return v
    for v in payload.values():
        if isinstance(v, list) and v and isinstance(v[0], dict):
            return v
    return []


# ── 파싱 (순수 함수) ──────────────────────────────────────────────────────────
def _num(v):
    try:
        s = str(v).replace(",", "").strip()
        return float(s) if s not in ("", "-", "None") else None
    except Exception:
        return None


def detect_columns(rows):
    """열 역할 추정: code(6자리), name(한글), date(8자리), numeric 열들, balance(잔고로 보이는 열)."""
    if not rows:
        return {}
    keys = list(rows[0].keys())
    sample = rows[: min(len(rows), 40)]
    def share(k, pred):
        vals = [r.get(k) for r in sample]
        return sum(1 for v in vals if pred(v)) / max(1, len(vals))
    code = next((k for k in keys if share(k, lambda v: bool(re.fullmatch(r"[A0-9]?\d{6}", str(v).strip()))) >= 0.8), None)
    date = next((k for k in keys if k != code and share(k, lambda v: bool(re.fullmatch(r"\d{8}|\d{4}[./-]\d{2}[./-]\d{2}", str(v).strip()))) >= 0.8), None)
    name = next((k for k in keys if k not in (code, date) and share(k, lambda v: bool(re.search(r"[가-힣]", str(v)))) >= 0.6), None)
    numeric = [k for k in keys if k not in (code, date, name) and share(k, lambda v: _num(v) is not None) >= 0.8]
    # 잔고 열: 이름에 '잔고' 가 있으면 그것, 없으면 숫자 열 중 값이 가장 큰 열(잔고주수가 체결·상환보다 큼) — 확정 필요 표시
    bal = next((k for k in numeric if "잔고" in str(k) and "금액" not in str(k)), None)
    confident = bal is not None
    if bal is None and numeric:
        bal = max(numeric, key=lambda k: sum(_num(r.get(k)) or 0 for r in sample))
    return {"code": code, "date": date, "name": name, "numeric": numeric, "balance": bal, "balance_confident": confident, "keys": keys}


def parse_stock_rows(rows, mapping):
    """{code: {name, balance, raw:{numeric...}, date}} — 종목별 표가 아니면 {}."""
    if not mapping.get("code") or not mapping.get("balance"):
        return {}
    out = {}
    for r in rows:
        code = re.sub(r"\D", "", str(r.get(mapping["code"], "")))[-6:]
        if len(code) != 6:
            continue
        bal = _num(r.get(mapping["balance"]))
        if bal is None:
            continue
        out[code] = {"name": str(r.get(mapping["name"], "")).strip() if mapping.get("name") else code,
                     "balance": int(bal), "date": re.sub(r"\D", "", str(r.get(mapping["date"], "")))[:8] if mapping.get("date") else None,
                     "raw": {k: _num(r.get(k)) for k in mapping.get("numeric", [])}}
    return out


def update_history(state, stocks, asof, keep=KEEP_DAYS):
    hist = state.setdefault("hist", {})
    for code, s in stocks.items():
        h = hist.setdefault(code, {})
        h[asof] = s["balance"]
        for d in sorted(h)[:-keep]:
            h.pop(d, None)
    state["asof"] = asof
    return state


def enrich(stocks, state):
    """5·20일 변화(%)와 최근 20개 시리즈를 붙인다."""
    hist = state.get("hist") or {}
    for code, s in stocks.items():
        ds = sorted(hist.get(code) or {})
        ser = [hist[code][d] for d in ds]
        s["series"] = ser[-20:]
        s["chg5_pct"] = round((ser[-1] / ser[-6] - 1) * 100, 1) if len(ser) >= 6 and ser[-6] else None
        s["chg20_pct"] = round((ser[-1] / ser[-21] - 1) * 100, 1) if len(ser) >= 21 and ser[-21] else None
    return stocks


# ── 수집 ──────────────────────────────────────────────────────────────────────
def probe_and_collect(now, fetch=fetch_meta, log=print):
    """후보 메뉴를 차례로 조회해 종목별 표를 찾는다. 반환 (stocks, mapping, probe_record, used_obj)."""
    to = now.strftime("%Y%m%d")
    frm = (now - timedelta(days=7)).strftime("%Y%m%d")
    probe = {"checked_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "candidates": []}
    best = None
    for obj, label in CANDIDATES:
        rec = {"obj": obj, "label": label}
        try:
            payload = fetch(obj, frm, to)
            rows = rows_of(payload)
            rec.update({"ok": True, "top_keys": list(payload.keys())[:8] if isinstance(payload, dict) else None, "n_rows": len(rows),
                        "columns": list(rows[0].keys()) if rows else [], "sample": rows[:3]})
            mapping = detect_columns(rows) if rows else {}
            rec["mapping"] = {k: v for k, v in mapping.items() if k != "keys"}
            stocks = parse_stock_rows(rows, mapping) if len(rows) >= MIN_ROWS else {}
            rec["parsed_stocks"] = len(stocks)
            log(f"  {label} [{obj}]: 행 {len(rows)} · 열 {rec['columns'][:8]} · 종목 파싱 {len(stocks)}")
            if stocks and (best is None or len(stocks) > len(best[0])):
                best = (stocks, mapping, obj)
        except Exception as e:
            rec.update({"ok": False, "error": f"{type(e).__name__}: {str(e)[:160]}"})
            log(f"  {label} [{obj}]: 실패 {rec['error']}")
        probe["candidates"].append(rec)
    return (best[0], best[1], probe, best[2]) if best else ({}, {}, probe, None)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    now = datetime.now(KST)
    print("=" * 60); print("  대차잔고 모니터 (KOFIA FreeSIS · 로컬)"); print(f"  KST: {now:%Y-%m-%d %H:%M:%S}"); print("=" * 60)
    stocks, mapping, probe, used = probe_and_collect(now)
    os.makedirs(DOCS, exist_ok=True)
    with open(PROBE_FILE, "w", encoding="utf-8") as f:
        json.dump(probe, f, ensure_ascii=False, indent=1, default=str)
    print(f"[OK] {PROBE_FILE}  (후보 {len(probe['candidates'])}개 응답 기록)")
    if not stocks:
        print("[WARN] 종목별 대차잔고 표를 찾지 못함 — probe 파일을 보고 메뉴 ID·열을 확정해야 한다. 기존 loan_balance.json 보존.")
        return 1
    asof = max((s.get("date") or "") for s in stocks.values()) or now.strftime("%Y%m%d")
    state = update_history(load_state(STATE_NAME), stocks, asof)
    save_state(STATE_NAME, state)
    stocks = enrich(stocks, state)
    top = sorted(stocks.values(), key=lambda s: -s["balance"])[:30]
    out = {"generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "asof": asof, "source": used,
           "status": "ok" if mapping.get("balance_confident") else "balance_column_unconfirmed",
           "mapping": {k: v for k, v in mapping.items() if k != "keys"},
           "counts": {"stocks": len(stocks), "history_days": len({d for h in (state.get("hist") or {}).values() for d in h})},
           "stocks": stocks, "top": [{"code": next(c for c, v in stocks.items() if v is s), **{k: s[k] for k in ("name", "balance", "chg5_pct", "chg20_pct")}} for s in top],
           "note": ("KOFIA FreeSIS 종목별 대차거래 잔고(주). 대차잔고 = 빌려 간 주식 중 미상환 수량 — 공매도의 대기 수요이며 ETF 설정·결제·차익거래 목적도 섞인다. "
                    "증가 + 주가 약세 + 공매도 거래비중 상승이면 압력 누적, 잔고 감소 + 20일선 회복이면 숏커버 흔적. 투자자문 아님.")}
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print(f"[OK] {OUTPUT_FILE}  (기준 {asof} · 종목 {len(stocks)} · 잔고열 {mapping.get('balance')}{'' if mapping.get('balance_confident') else ' ← 확정 필요'} · 이력 {out['counts']['history_days']}일)")
    for t in out["top"][:5]:
        print(f"    {t['name']} {t['balance']:,}주")
    return 0


if __name__ == "__main__":
    sys.exit(main())
