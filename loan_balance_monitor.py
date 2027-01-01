"""
대차잔고 모니터 — 금융투자협회(KOFIA FreeSIS) 종목별 대차거래 잔고 (로컬 PC 전용)
================================================================================
대차잔고 = 빌려 간 주식 중 아직 갚지 않은 수량. 공매도의 앞 단계(대기 수요)이고 공매도 잔고(T+2)보다 빠르다.
KOFIA·세이브로는 GitHub 데이터센터 IP를 막는다(2026-12-06 점검: 연결 실패) → 작업 스케줄러 18:30 로컬 실행에만 붙는다. 로그인 불필요.

출처: FreeSIS '주식 › 대차거래 › 대차거래내역'. 하루·한 시장씩 전 종목을 돌려준다.
  메뉴 ID와 요청 값은 2027-01-01에 실제 화면이 보내는 요청에서 확인했다. 열 이름은 TMPV1..6 으로만 온다(순서는 화면의 표 머리글).
  휴장일은 빈 표다. 단 12-31처럼 증시만 쉬는 날은 대차 체결·상환이 있어 표가 나온다.

두 시장이 모두 온 날만 쓴다. 요청이 하나라도 실패하면 기존 파일을 그대로 두고 1로 끝난다(.bat이 알림을 보낸다).

출력: docs/loan_balance.json {asof, stocks:{code:{name, market, balance(주), amount(백만원), series, chg5_pct, chg20_pct}}, top}
상태: docs/loan_balance_state.json {days:{YYYYMMDD:{code: balance}}}
🚨 참고용 · 투자자문 아님. 대차잔고에는 공매도 외 목적(ETF 설정·결제·차익거래)도 섞여 있다.
"""

import http.client
import json
import os
import re
import sys
import time
import urllib.request
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.state_store import load_state, save_state  # noqa: E402

KST = timezone(timedelta(hours=9))
STATE_DIR = os.path.join(BASE_DIR, "docs")
OUTPUT_FILE = os.path.join(STATE_DIR, "loan_balance.json")
STATE_NAME = "loan_balance"
META_URL = "https://freesis.kofia.or.kr/meta/getMetaDataList.do"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) ai-finance-dashboard"
OBJ = "STATSCU0100000130BO"                    # 대차거래내역
MARKETS = {"1": "KOSPI", "2": "KOSDAQ"}
COLS = {"name": "TMPV1", "code": "TMPV2", "balance": "TMPV5", "amount": "TMPV6"}   # TMPV3 체결 · TMPV4 상환

KEEP_DAYS = 22                 # 20거래일 변화에 21일이 필요하다
LOOKBACK = 45                  # 첫 실행에서 거슬러 올라갈 달력 일수
REFRESH_DAYS = 3               # 이미 받은 날 중 최근 며칠은 다시 받는다(협회 정정 반영)
MIN_ROWS = 500                 # 시장별 최소 종목 수 (실제 약 1,010 · 1,780)
MIN_SHARE = 0.95               # 저장된 날의 종목 수보다 이만큼 못 미치면 덜 채워진 표로 본다
STALE_DAYS = 10                # 명절 연휴보다 길게 새 자료가 없으면 실패로 알린다


# ── HTTP ──────────────────────────────────────────────────────────────────────
def request_body(day, market):
    """화면이 보내는 요청 그대로. tmpV40=금액 단위(백만원), tmpV41=수량 단위(1주), tmpV74=시장."""
    return {"dmSearch": {"tmpV40": "1000000", "tmpV41": "1", "tmpV1": "D", "tmpV45": day, "tmpV46": "",
                         "tmpV74": f"{market},0,,1", "OBJ_NM": OBJ}}


def fetch_table(day, market, tries=3, timeout=40):
    req = urllib.request.Request(META_URL, data=json.dumps(request_body(day, market)).encode("utf-8"),
                                 headers={"User-Agent": UA, "Content-Type": "application/json", "Accept": "application/json"})
    for i in range(tries):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                payload = json.loads(r.read().decode("utf-8"))
            time.sleep(0.3)
            return payload
        except (OSError, ValueError, http.client.HTTPException):
            if i == tries - 1:
                raise
            time.sleep(3 * (i + 1))


# ── 파싱 (순수 함수) ──────────────────────────────────────────────────────────
def parse_table(payload):
    """{code: {name, balance, amount}}. 빈 표는 {}, 표 모양이 바뀌었으면 ValueError."""
    rows = payload.get("ds1") if isinstance(payload, dict) else None
    if not isinstance(rows, list):
        raise ValueError("응답에 표(ds1)가 없음")
    out = {}
    for r in rows:
        code = str(r.get(COLS["code"]) or "").strip()
        bal, amt = r.get(COLS["balance"]), r.get(COLS["amount"])
        if not re.fullmatch(r"[0-9A-Z]{6}", code) or not isinstance(bal, (int, float)):
            continue
        out[code] = {"name": str(r.get(COLS["name"]) or code).strip(), "balance": int(bal),
                     "amount": int(amt) if isinstance(amt, (int, float)) else None}
    if rows and not out:
        raise ValueError(f"표의 열이 바뀜: {list(rows[0])}")
    return out


def collect_day(day, fetch):
    """두 시장이 모두 제대로 온 날만 {code: {...}}, 아니면 {}."""
    stocks = {}
    for market, label in MARKETS.items():
        part = parse_table(fetch(day, market))
        if len(part) < MIN_ROWS or not any(s["balance"] for s in part.values()):
            return {}
        if stocks.keys() & part.keys():
            raise ValueError("두 시장의 종목이 겹침 — 시장 구분 값이 바뀌었을 수 있음")
        stocks.update({c: {**s, "market": label} for c, s in part.items()})
    return stocks


# ── 이력 ──────────────────────────────────────────────────────────────────────
def update_days(days, now, fetch, log=print):
    """days({날짜:{code:잔고}})에 빠진 날과 최근 며칠을 채운다. 반환 (가장 최근에 받은 날, 그날의 종목표)."""
    stored = sorted(days)
    floor = stored[-REFRESH_DAYS:][0] if stored else None
    oldest = stored[0] if stored else None
    latest, latest_stocks = None, {}
    for back in range(LOOKBACK):
        d = now - timedelta(days=back)
        day = d.strftime("%Y%m%d")
        if d.weekday() >= 5 or (stored and oldest <= day < floor):
            continue
        if sum(1 for x in days if x >= day) >= KEEP_DAYS:
            break
        stocks = collect_day(day, fetch)
        if not stocks:
            log(f"  {day}: 표 없음(휴장·미공표)")
            continue
        usual = max((len(v) for v in days.values()), default=0)
        if len(stocks) < usual * MIN_SHARE:
            log(f"  {day}: 종목 {len(stocks)}개 — 평소 {usual}개보다 적어 쓰지 않음")
            continue
        days[day] = {c: s["balance"] for c, s in stocks.items()}
        if latest is None:
            latest, latest_stocks = day, stocks
    for old in sorted(days)[:-KEEP_DAYS]:
        del days[old]
    return latest, latest_stocks


def enrich(stocks, days):
    """5·20거래일 변화(%)와 최근 20일 잔고를 붙인다. 그날 목록에 없던 종목은 None."""
    order = sorted(days)
    for code, s in stocks.items():
        ser = [days[d].get(code) for d in order]
        s["series"] = ser[-20:]
        for n in (5, 20):
            base = ser[-n - 1] if len(ser) > n else None
            s[f"chg{n}_pct"] = round((s["balance"] / base - 1) * 100, 1) if base else None
    return stocks


def _iso(day):
    return f"{day[:4]}-{day[4:6]}-{day[6:]}"


def main(now=None, fetch=fetch_table):
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    now = now or datetime.now(KST)
    print("=" * 60); print("  대차잔고 모니터 (KOFIA FreeSIS · 로컬)"); print(f"  KST: {now:%Y-%m-%d %H:%M:%S}"); print("=" * 60)
    days = load_state(STATE_NAME, state_dir=STATE_DIR).get("days") or {}
    had = max(days, default=None)
    try:
        latest, stocks = update_days(days, now, fetch)
    except (OSError, ValueError, http.client.HTTPException) as e:
        print(f"[ERROR] KOFIA 조회 실패 — 기존 파일 보존: {type(e).__name__}: {str(e)[:160]}")
        return 1
    newest = latest or had
    stale = newest is None or newest < (now - timedelta(days=STALE_DAYS)).strftime("%Y%m%d")
    if stale:
        print(f"[ERROR] 새 대차잔고가 {STALE_DAYS}일 넘게 없음 (마지막 {newest})")
    if latest is None or (had and latest < had):
        print(f"[WARN] 새로 받은 표 없음 — 기존 파일 보존 (기준 {had})")
        return 1 if stale else 0

    enrich(stocks, days)
    top = sorted(stocks, key=lambda c: -stocks[c]["balance"])[:30]
    out = {"generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "asof": _iso(latest), "source": f"KOFIA FreeSIS {OBJ}",
           "counts": {"stocks": len(stocks), "history_days": len(days)}, "stocks": stocks,
           "top": [{"code": c, **{k: stocks[c][k] for k in ("name", "balance", "amount", "chg5_pct", "chg20_pct")}} for c in top],
           "note": ("KOFIA FreeSIS 종목별 대차거래 잔고(balance=주, amount=백만원). 대차잔고 = 빌려 간 주식 중 미상환 수량 — 공매도의 대기 수요이며 "
                    "ETF 설정·결제·차익거래 목적도 섞인다. 투자자문 아님.")}
    data = json.dumps(out, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    # 상태를 먼저 쓴다. 상태가 깨지면 다음 실행이 다시 받지만, 게시되는 출력이 깨지면 안 된다.
    if not save_state(STATE_NAME, {"days": dict(sorted(days.items()))}, state_dir=STATE_DIR):
        print("[ERROR] 상태 파일 저장 실패 — 출력은 기존 파일 보존")
        return 1
    with open(OUTPUT_FILE + ".tmp", "wb") as f:
        f.write(data)
    os.replace(OUTPUT_FILE + ".tmp", OUTPUT_FILE)
    print(f"[OK] {OUTPUT_FILE}  (기준 {out['asof']} · 종목 {len(stocks)} · 이력 {len(days)}일)")
    for t in out["top"][:5]:
        print(f"    {t['name']} {t['balance']:,}주 · 5일 {t['chg5_pct']}%")
    return 1 if stale else 0


if __name__ == "__main__":
    sys.exit(main())
