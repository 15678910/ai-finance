"""
저녁 시장 보고 — 시장폭 게이트·반등 단계·수급 연속·미너비니·공매도를 텔레그램 한 메시지로
=========================================================================================
kr-market-gate.yml 이 평일 18:40 KST 에 market_breadth → flow_streak → minervini 를 돌린 직후 실행된다.
대시보드에만 있던 저녁 결과를 아침 브리핑처럼 텔레그램으로 보낸다.

입력(모두 레포 JSON): docs/market_breadth.json · flow_streak.json · minervini.json · short_pressure.json(있고 2일 이내면)
출력: docs/evening_report.json (마지막 메시지·기준일) + docs/evening_report_state.json (중복 발송 방지: 같은 기준일은 한 번만)
--force 를 주면 같은 기준일이어도 다시 보낸다.
🚨 참고용 · 투자자문 아님.
"""

import json
import os
import sys
from datetime import datetime, timezone, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core import send_message, get_secret, load_state, save_state  # noqa: E402

KST = timezone(timedelta(hours=9))
DOCS = os.path.join(BASE_DIR, "docs")
OUTPUT_FILE = os.path.join(DOCS, "evening_report.json")
STATE_NAME = "evening_report"
TOP_N = 5


def L(name, docs=None):
    try:
        with open(os.path.join(docs or DOCS, f"{name}.json"), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def pct(v, d=1):
    try:
        return f"{float(v):+.{d}f}%"
    except Exception:
        return "—"


def _eok(v):
    try:
        v = float(v)
    except Exception:
        return "—"
    return f"{v / 1e4:.1f}조" if abs(v) >= 1e4 else f"{v:+.0f}억"


def gate_block(mb):
    """🚦 게이트 점수·등급·세 막대·신고/신저·상승/하락·시장별 50일선."""
    if not mb or not mb.get("breadth"):
        return "", None
    g, br, bm = mb.get("gate") or {}, mb.get("breadth") or {}, mb.get("by_market") or {}
    label = "열림" if g.get("open") else "차단"
    lines = [f"🚦 시장폭 게이트 {label} · {mb.get('score', '—')}점 ({mb.get('grade', '')})",
             f"  20일선 위 {br.get('pct_above_20', '—')}% · 50일선 위 {br.get('pct_above_50', '—')}% · 200일선 위 {br.get('pct_above_200', '—')}%",
             f"  신고가 {br.get('new_highs', '—')} / 신저가 {br.get('new_lows', '—')} · 상승 {br.get('advancers', '—')} / 하락 {br.get('decliners', '—')}"]
    if bm.get("KOSPI") and bm.get("KOSDAQ"):
        lines.append(f"  코스피 50일선 위 {bm['KOSPI'].get('pct_above_50', '—')}% · 코스닥 {bm['KOSDAQ'].get('pct_above_50', '—')}%")
    return "\n".join(lines), (g.get("open"), mb.get("grade"))


def index_block(name, x):
    """📉 지수 맥락 + 반등 기준선(큰 파동·작은 파동) 한 지수분."""
    if not x:
        return ""
    ftd = x.get("ftd")
    ftd_s = f"FTD 확인 {ftd.get('date')} ({ftd.get('day_n')}일차 {pct(ftd.get('gain_pct'), 2)})" if ftd else ("FTD 대기(창 열림)" if x.get("ftd_window_open") else "FTD 미확인")
    dd = x.get("distribution_days_25")
    dd_s = f"분배일 {dd}/25{' ⚠️' if (dd or 0) >= 6 else ''}" if dd is not None else ""
    ma = f"{'50일선 위' if x.get('above_50dma') else '50일선 아래'} · {'200일선 위' if x.get('above_200dma') else '200일선 아래'}"
    lines = [f"📉 {name} {x.get('close', 0):,.0f} ({pct(x.get('change_pct'), 2)}) · 고점 대비 {pct(x.get('drawdown_from_high_pct'))} · 저점 대비 {pct(x.get('rebound_from_low_pct'))} {x.get('days_since_low', '—')}일차",
             f"  {ftd_s} · {dd_s} · {ma}"]
    for key, lab in (("bounce_major", "큰 파동 15%"), ("bounce", "작은 파동 8%")):
        b = x.get(key)
        if not b or not b.get("levels"):
            continue
        lv = b["levels"]
        vol = b.get("rebound_vol_ratio")
        lines.append(f"  반등 {lab}: {b.get('retrace_pct', '—')}% 회복 (⅓ {lv.get('r33', 0):,.0f} · ½ {lv.get('r50', 0):,.0f} · ⅔ {lv.get('r67', 0):,.0f})"
                     + (f" · 거래량 {vol}×{' 데드캣 특징' if vol is not None and vol < 1 else ''}" if vol is not None else ""))
    return "\n".join(lines)


def flow_block(fs):
    """💰 수급 연속 — 외인·기관 3일+ 연속 순매수 상위 N(동반 연속일 → 5일 금액 순)."""
    if not fs or not fs.get("counts"):
        return ""
    c = fs["counts"]
    lines = [f"💰 수급 연속 (외인·기관 3일+): 순매수 {c.get('buy', 0)} · 동반 2일+ {c.get('joint2', 0)} · 동반 순매도 {c.get('sell', 0)}"]
    for i, r in enumerate((fs.get("buy") or [])[:TOP_N], 1):
        lines.append(f"  {i}. {r.get('name')} 외인 +{r.get('f_streak', 0)}일 · 기관 +{r.get('i_streak', 0)}일 · 5일 {_eok((r.get('f5_eok') or 0) + (r.get('i5_eok') or 0))} · 당일 {pct(r.get('chg_pct'))}")
    sells = [r.get("name") for r in (fs.get("sell") or [])[:3]]
    if sells:
        lines.append(f"  동반 순매도: {' · '.join(sells)}")
    return "\n".join(lines)


def minervini_block(mn):
    """📈 미너비니 — 템플릿 8/8·VCP 셋업·돌파 수 + 셋업 상위 N(피벗·손절)."""
    if not mn or not mn.get("counts"):
        return ""
    c = mn["counts"]
    lines = [f"📈 미너비니: 템플릿 8/8 {c.get('template_pass', 0)} · VCP 셋업 {c.get('setups', 0)} · 오늘 돌파 {c.get('breakouts', 0)} (전체 {c.get('universe', 0)})"]
    for r in (mn.get("breakouts") or [])[:3]:
        v = r.get("vcp") or {}
        lines.append(f"  🚀 돌파 {r.get('name')} VCP {v.get('score', '—')} · 피벗 {v.get('pivot', 0):,.0f}")
    for i, r in enumerate((mn.get("setups") or [])[:TOP_N], 1):
        v = r.get("vcp") or {}
        lines.append(f"  {i}. {r.get('name')} VCP {v.get('score', '—')} · RS {r.get('rs', '—')} · 피벗 {v.get('pivot', 0):,.0f} (−{abs(v.get('dist_to_pivot_pct') or 0):.1f}%) · 손절 {v.get('stop', 0):,.0f}")
    if mn.get("gate_blocked"):
        lines.append("  ※ 게이트 차단 중 — 관찰용 워치리스트")
    return "\n".join(lines)


def short_block(sp, now, sent_asof=None):
    """🩳 공매도 압력·숏커버 — 로컬 PC 수집본이 2일 이내일 때만. 같은 기준일의 요약이 로컬(18:30)에서 이미 텔레그램으로 나갔으면 한 줄로 줄인다."""
    if not sp or not sp.get("counts"):
        return ""
    if sent_asof and sent_asof == sp.get("asof_volume"):
        c = sp["counts"]
        return f"🩳 공매도 (거래 {sp.get('asof_volume', '')}): 압력 상승 {c.get('pressure', 0)} · 숏커버 후보 {c.get('cover', 0)} — 종목은 18:30 공매도 요약 참조"
    try:
        gen = datetime.strptime(sp.get("generated_at", "")[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=KST)
        if now - gen > timedelta(hours=48):
            return ""
    except Exception:
        return ""
    c = sp["counts"]
    lines = [f"🩳 공매도 (거래 {sp.get('asof_volume', '')} · 잔고 {sp.get('asof_balance', '')}): 압력 상승 {c.get('pressure', 0)} · 숏커버 후보 {c.get('cover', 0)}"]
    for r in (sp.get("pressure") or [])[:3]:
        lines.append(f"  ▼ {r.get('name')}: {' · '.join(r.get('reasons') or [])}")
    for r in (sp.get("cover") or [])[:3]:
        lines.append(f"  ▲ {r.get('name')}: {' · '.join(r.get('reasons') or [])}")
    return "\n".join(lines)


def crypto_block(cb):
    """🪙 암호화폐 게이트 — crypto_breadth.json (같은 날 09:25 KST 생성)."""
    if not cb or not cb.get("breadth"):
        return ""
    g, br = cb.get("gate") or {}, cb["breadth"]
    lines = [f"🪙 암호화폐 게이트 {'열림' if g.get('open') else '차단'} · {cb.get('score', '—')}점 ({cb.get('grade', '')}) — 20일선 위 {br.get('pct_above_20', '—')}% · 50일선 위 {br.get('pct_above_50', '—')}% · 200일선 위 {br.get('pct_above_200', '—')}%"]
    btc = (cb.get("index") or {}).get("BTC") or {}
    bm = btc.get("bounce_major") or {}
    if btc.get("close") is not None:
        s = f"  BTC ${btc['close']:,.0f} 고점 대비 {pct(btc.get('drawdown_from_high_pct'))} · 저점 대비 {pct(btc.get('rebound_from_low_pct'))}"
        if bm.get("levels"):
            lv = bm["levels"]
            s += f" · 큰 파동 {bm.get('retrace_pct', '—')}% 회복 (⅓ ${lv.get('r33', 0):,.0f} · ½ ${lv.get('r50', 0):,.0f})"
        lines.append(s)
    mom = cb.get("momentum") or []
    if mom:
        lines.append("  모멘텀 연속: " + " · ".join(f"{r.get('symbol')} +{r.get('streak')}일" for r in mom[:5]))
    return "\n".join(lines)


def verdict(gate_open, grade, kospi):
    """한 줄 해석 — 규칙 기반(게이트 등급 + 반등 단계)."""
    if gate_open is None:
        return ""
    if not gate_open:
        return "🧭 해석: 게이트 차단 — 신규 진입 보류, 현금 비중 유지"
    b = (kospi or {}).get("bounce_major") or {}
    r33 = ((b.get("levels") or {}).get("r33"))
    stage = ""
    if b.get("retrace_pct") is not None and r33:
        stage = f" · 코스피 큰 파동 {b['retrace_pct']}% 회복, ⅓선 {r33:,.0f} {'돌파' if (b.get('close') or 0) >= r33 else '아래'}"
    vol = b.get("rebound_vol_ratio")
    vol_s = f" · 반등 거래량 {vol}×" if vol is not None else ""
    if grade == "강세":
        base = "게이트 강세 — 정상 비중, 셋업 종목 진입 가능"
    elif grade == "중립":
        base = "게이트 중립 — 셋업 종목 위주로 절반 비중"
    else:
        base = "게이트 열림이지만 약세 — 소량·선별·분할, 추격 금지"
    return f"🧭 해석: {base}{stage}{vol_s}"


def build_message(mb, fs, mn, sp, now):
    """전체 메시지. mb 가 없으면 '' (보낼 것이 없다)."""
    gb, meta = gate_block(mb)
    if not gb:
        return ""
    gate_open, grade = meta
    idx = (mb.get("index") or {})
    parts = [f"🌆 저녁 시장 보고 — {mb.get('as_of', '')} 종가 기준 ({now.strftime('%m-%d %H:%M')} 발송)", gb,
             index_block("코스피", idx.get("KOSPI")), index_block("코스닥", idx.get("KOSDAQ")),
             flow_block(fs), minervini_block(mn), short_block(sp, now, (L("short_pressure_state") or {}).get("telegram_asof")), crypto_block(L("crypto_breadth")), verdict(gate_open, grade, idx.get("KOSPI")),
             "※ 수급·스크리너는 보조 신호이며 매수 추천이 아닙니다 · 대시보드 한국 시장 메뉴에서 종목별 차트 확인"]
    return "\n\n".join(p for p in parts if p)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass
    now = datetime.now(KST)
    mb, fs, mn, sp = L("market_breadth"), L("flow_streak"), L("minervini"), L("short_pressure")
    text = build_message(mb, fs, mn, sp, now)
    if not text:
        print("[WARN] market_breadth.json 없음 — 보고 생략")
        return 1
    as_of = mb.get("as_of") or ""
    state = load_state(STATE_NAME)
    if state.get("last_as_of") == as_of and "--force" not in sys.argv:
        print(f"[SKIP] {as_of} 기준 보고는 이미 발송됨 ({state.get('sent_at')}). 다시 보내려면 --force")
        return 0
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump({"as_of": as_of, "generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "text": text}, f, ensure_ascii=False, separators=(",", ":"))
    print(text)
    if not get_secret("TELEGRAM_FINANCE_BOT_TOKEN"):
        print("[INFO] 텔레그램 토큰 없음 — 발송 생략(보고서 출력만).")
        return 0
    ok = send_message(text)
    if ok:
        save_state(STATE_NAME, {"last_as_of": as_of, "sent_at": now.strftime("%Y-%m-%d %H:%M:%S KST")})
    print(f"[{'OK' if ok else 'WARN'}] 텔레그램 발송{'' if ok else ' 실패'} ({len(text)}자)")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
