"""
모닝 브리핑 — 대시보드 수집 데이터 종합분석 보고서 (매일 아침 텔레그램 발송)
==================================================================================
docs/*.json (밤사이 해외·예측·심리·추세신호·공매도·개인수급·밸류·일정·뉴스)을
규칙 기반으로 종합해 한 편의 아침 보고서로 구성, 텔레그램으로 발송한다.
LLM 미사용(무료·결정적). 각 데이터는 없으면 해당 섹션 생략(방어적).

실행: GitHub Actions cron 21:15 UTC (= KST 06:15 예약, 큐 지연으로 실제 06:15~07:15 도착).
수동: python morning_report.py
🚨 정보 요약 · 투자자문 아님.
"""

import json
import os
import sys
from datetime import date, datetime, timezone, timedelta
from zoneinfo import ZoneInfo

KST = timezone(timedelta(hours=9))
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOCS = os.path.join(BASE_DIR, "docs")
SITE = "https://15678910.github.io/ai-finance/"
WD = ["월", "화", "수", "목", "금", "토", "일"]


def L(name):
    try:
        with open(os.path.join(DOCS, f"{name}.json"), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def pct(v):
    try:
        return f"{float(v):+.2f}%"
    except Exception:
        return "—"


# ── 생성 시각 조건 ──
# GitHub 예약 실행이 18시간 밀려 00:03 KST(미국 개장 33분 뒤)에 돌면서 장중 값으로 그날 브리핑이 굳었다(2026-12-16).
US_SETTLE_MIN = 15              # Yahoo 지수는 최대 15분 지연
DEADLINE_HOUR = 8               # KST 08시부터는 해외 자료가 덜 됐어도 만든다 — 브리핑이 아예 빠지는 것보다 낫다


def us_close_kst(now):
    """오늘(KST) 아침의 미국 정규장 마감 시각 — 서머타임 05:00, 겨울 06:00."""
    d = now.astimezone(KST).date() - timedelta(days=1)
    return datetime(d.year, d.month, d.day, 16, 0, tzinfo=ZoneInfo("America/New_York")).astimezone(KST)


def parse_kst(s):
    try:
        return datetime.strptime(str(s or "")[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=KST)
    except ValueError:
        return None


def wait_reason(now, overseas_at):
    """아직 만들면 안 되는 이유. 만들어도 되면 None."""
    ready = us_close_kst(now) + timedelta(minutes=US_SETTLE_MIN)
    if now < ready:
        return f"미국장 마감 전 ({ready:%H:%M} KST 이후 생성)"
    if now.hour < DEADLINE_HOUR and (overseas_at is None or overseas_at < ready):
        return f"해외 자료가 아직 마감 전 값 ({overseas_at:%m-%d %H:%M} KST)" if overseas_at else "해외 자료 없음"
    return None


def ewy_tag(it):
    """분배락 날 EWY 옆에 붙이는 설명 (ewy_quote.py 가 채운 값)."""
    if it.get("ex_dividend") == "confirmed":
        return f" (분배락 ${float(it.get('distribution') or 0):.2f} 보정 · 단순 {pct(it.get('raw_change_pct'))})"
    if it.get("ex_dividend") == "unconfirmed":
        return f" (분배락 여부 미확인 · 다른 한국 ETF FLKR {pct(it.get('flkr_change_pct'))})"
    return ""


# ── 시장 폭 괴리 (docs/market_breadth.json, 시총 상위 코스피·코스닥 각 400종목) ──
BREADTH_MIN_MOVE = 0.5          # 지수가 ±0.5% 이상 움직인 날만 본다 — 보합 근처의 엇갈림은 잡음
BREADTH_NARROW = 40.0           # 지수 상승인데 상승 종목 비율이 이보다 낮으면 '좁은 상승'
BREADTH_BROAD = 60.0            # 지수 하락인데 상승 종목 비율이 이보다 높으면 '지수만 하락'
BREADTH_MAX_AGE_DAYS = 5        # 금요일 자료를 월요일 아침에 쓰면 3일, 연휴를 감안해 5일까지


def breadth_divergence(mb, today):
    """지수와 종목 다수가 반대로 움직인 시장마다 경고 문장 하나. 괴리가 없거나 자료가 낡았으면 [].

    상승 종목 비율 = 상승 / (상승 + 하락) — 보합은 뺀다.
    """
    try:
        age = (today - date.fromisoformat(str(mb.get("as_of") or ""))).days
    except ValueError:
        return []
    if not 0 <= age <= BREADTH_MAX_AGE_DAYS:
        return []
    out = []
    for mkt in ("KOSPI", "KOSDAQ"):
        bm = (mb.get("by_market") or {}).get(mkt) or {}
        ix = (mb.get("index") or {}).get(mkt) or {}
        if ix.get("date") != mb.get("as_of"):          # 지수 봉이 종목 집계와 다른 날이면 비교하지 않는다
            continue
        try:
            chg = float(ix["change_pct"])
            adv, dec = int(bm["advancers"]), int(bm["decliners"])
        except (KeyError, TypeError, ValueError):
            continue
        if adv + dec <= 0:
            continue
        ratio = adv / (adv + dec) * 100
        head = f"{mkt} {chg:+.2f}% · 상위 {bm.get('n', adv + dec)}종목 중 상승 {adv} / 하락 {dec} (상승 {ratio:.0f}%)"
        if chg >= BREADTH_MIN_MOVE and ratio < BREADTH_NARROW:
            out.append(f"  ⚠️ {head}\n     → 소수 대형주가 끌어올린 '좁은 상승' — 지수 상승이 종목 전반으로 퍼지지 않았다")
        elif chg <= -BREADTH_MIN_MOVE and ratio > BREADTH_BROAD:
            out.append(f"  ℹ️ {head}\n     → 대형주 몇 개가 끌어내린 하락 — 종목 다수는 버텼다")
    return out


def crypto_section(bs, fg, mct, cb=None):
    """₿ 암호화폐 블록 — bitcoin_standard.json(BTC·도미넌스·스테이블코인·ETF)·fear_greed.json·market_cap_tracker.json(전체 시총).
    암호화폐는 주말에도 움직이므로 브리핑에 매일 넣는다. 데이터가 하나도 없으면 ''."""
    btc = (bs or {}).get("btc") or {}
    dom = (bs or {}).get("dominance") or {}
    stb = (bs or {}).get("stablecoins") or {}
    etf = (bs or {}).get("etf_flow") or {}
    cr = (fg or {}).get("crypto") or {}
    card = next((c for c in ((mct or {}).get("cards") or []) if c.get("key") == "crypto"), {})
    lines = []
    if btc.get("current") is not None:
        ma = "" if btc.get("above_ma200") is None else (" · 200일선 위" if btc.get("above_ma200") else f" · 200일선({btc.get('ma200'):,.0f}) 아래")
        lines.append(f"  BTC ${btc['current']:,.0f} 1일 {pct(btc.get('change_1d'))} · 1주 {pct(btc.get('change_1w'))} · 1개월 {pct(btc.get('change_1m'))}{ma}")
    if card.get("value_krw_t") is not None:
        lines.append(f"  전체 시총 {card['value_krw_t']:,.0f}조원 (${card.get('value_usd_t', 0):.2f}T) 1일 {pct(card.get('chg_1d_pct'))}")
    elif dom.get("total_market_cap_billion") is not None:
        lines.append(f"  전체 시총 ${dom['total_market_cap_billion'] / 1000:.2f}T")
    if dom.get("btc_dominance_pct") is not None:
        lines.append(f"  BTC 도미넌스 {dom['btc_dominance_pct']:.1f}% · ETH {dom.get('eth_dominance_pct', 0):.1f}%")
    usdt, usdc = stb.get("tether") or {}, stb.get("usd-coin") or {}
    if usdt.get("market_cap_billion") is not None:
        tot = usdt["market_cap_billion"] + (usdc.get("market_cap_billion") or 0)
        lines.append(f"  스테이블코인 USDT+USDC ${tot:,.0f}B (USDT 24h {pct(usdt.get('change_24h_pct'))}) — 늘면 대기 매수력, 줄면 이탈")
    if etf.get("signals"):
        lines.append(f"  현물 ETF {etf.get('level', '')}: {' · '.join(etf['signals'][:2])}")
    if cr.get("value") is not None:
        lines.append(f"  크립토 공포탐욕 {cr['value']} ({cr.get('rating', '')}) · 어제 {cr.get('yesterday', '—')} · 1주 전 {cr.get('week', '—')}")
    for a in ((bs or {}).get("alerts") or [])[:2]:
        lines.append(f"  ⚠️ {a if isinstance(a, str) else a.get('text') or a.get('message') or ''}")
    cb = cb or {}
    if cb.get("breadth"):
        gb, cbr = cb.get("gate") or {}, cb["breadth"]
        lines.append(f"  시장폭 게이트 {'열림' if gb.get('open') else '차단'} {cb.get('score', '—')}점 ({cb.get('grade', '')}) · 상위 100 중 50일선 위 {cbr.get('pct_above_50', '—')}% · 200일선 위 {cbr.get('pct_above_200', '—')}%")
    if not lines:
        return ""
    return "₿ 암호화폐 (24시간 시장 · 주말 포함)\n" + "\n".join(lines)


def us_section(ub, mu):
    """🇺🇸 미국 시장폭 게이트 + 미너비니(미국) — us_breadth.json · minervini_us.json (화~토 07:20 KST 생성)."""
    if not ub or not ub.get("breadth"):
        return ""
    g, br = ub.get("gate") or {}, ub["breadth"]
    lines = [f"  게이트 {'열림' if g.get('open') else '차단'} {ub.get('score', '—')}점 ({ub.get('grade', '')}) · 20일선 위 {br.get('pct_above_20', '—')}% · 50일선 위 {br.get('pct_above_50', '—')}% · 200일선 위 {br.get('pct_above_200', '—')}%",
             f"  신고가 {br.get('new_highs', '—')} / 신저가 {br.get('new_lows', '—')} · 상승 {br.get('advancers', '—')} / 하락 {br.get('decliners', '—')}"]
    for key, lab in (("SPX", "S&P 500"), ("NDX", "나스닥 100")):
        x = (ub.get("index") or {}).get(key) or {}
        if x.get("close") is None:
            continue
        bm = x.get("bounce_major") or {}
        s_ = f"  {lab} {x['close']:,.0f} ({pct(x.get('change_pct'))}) 고점 대비 {pct(x.get('drawdown_from_high_pct'))} · 저점 대비 {pct(x.get('rebound_from_low_pct'))}"
        if bm.get("levels"):
            s_ += f" · 큰 파동 {bm.get('retrace_pct', '—')}% 회복"
        if x.get("distribution_days_25") is not None:
            s_ += f" · 분배일 {x['distribution_days_25']}/25"
        lines.append(s_)
    mom = ub.get("momentum") or []
    if mom:
        lines.append("  모멘텀 연속: " + " · ".join(f"{r.get('code')} +{r.get('streak')}일" for r in mom[:5]))
    c = (mu or {}).get("counts") or {}
    if c:
        lines.append(f"  미너비니(미국): 템플릿 8/8 {c.get('template_pass', 0)} · VCP 셋업 {c.get('setups', 0)} · 돌파 {c.get('breakouts', 0)}"
                     + ("  → " + " · ".join(f"{r.get('name') or r.get('code')} VCP {(r.get('vcp') or {}).get('score', '—')}" for r in (mu.get("setups") or [])[:3]) if mu.get("setups") else ""))
    return f"🇺🇸 미국 시장폭 게이트 (기준 {ub.get('as_of', '')})\n" + "\n".join(lines)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore
        except Exception:
            pass

    now = datetime.now(KST)
    # 예비 예약(07:50 KST)이 추가되면서 하루 두 번 돌 수 있다 — 오늘 자 리포트가 이미 있으면 건너뛴다(텔레그램 중복 방지).
    # --force 를 주면 다시 만든다.
    if "--force" not in sys.argv:
        try:
            with open(os.path.join(DOCS, "morning_report.json"), encoding="utf-8") as f:
                prev_meta = json.load(f)
            if prev_meta.get("date") == now.strftime("%Y-%m-%d"):
                print(f"[SKIP] 오늘({prev_meta['date']}) 브리핑이 이미 있음 ({prev_meta.get('generated_at')}). 다시 만들려면 --force")
                return 0
        except Exception:
            pass
        why = wait_reason(now, parse_kst(L("overseas_market").get("generated_at")))
        if why:
            print(f"[SKIP] {why} — 다음 예비 실행에서 만든다. 지금 만들려면 --force")
            return 0
    S = []                                              # 섹션 리스트 (섹션별 문자열)

    # 생성 시각은 실제 값을 쓴다 — GitHub Actions 예약 실행은 상습 지연되므로
    # '07:00'을 하드코딩하면 07:50에 만든 리포트가 07:00짜리로 보인다(데이터 기준 시점 오해).
    S.append(f"🌅 AI Finance 모닝 브리핑\n{now:%Y-%m-%d} ({WD[now.weekday()]}) {now:%H:%M} KST 생성")

    # ── 밤사이 해외 ──
    ov = L("overseas_market")
    # 해외 수집기가 아직 안 돌았는데 브리핑만 먼저 나가면 '어제 밤사이'를 오늘 것으로 싣게 된다.
    # 예약 지연 폭이 매일 달라 순서가 뒤집힐 수 있으므로 기준 시각을 직접 확인한다.
    _ovg = str(ov.get("generated_at") or "")[:10]
    if _ovg and _ovg != now.strftime("%Y-%m-%d"):
        print(f"  [WARN] 해외 데이터가 {_ovg} 자 — 오늘({now:%Y-%m-%d}) 것이 아니다. "
              f"브리핑에 '기준' 표기를 덧붙인다.")
    mk = (ov.get("markets") or {})
    lines = []
    # 앞에서부터 [:4]로 자르면 목록 뒤쪽의 '필라델피아 반도체'가 매번 잘려나갔다.
    # 반도체 비중이 큰 관심종목 구성상 SOX는 나스닥보다도 중요한 선행지표라 우선순위를 명시한다.
    # 국내 야간선물(코스피200 야간물)은 넣고 싶어도 받을 경로가 없다 — 2026-08-09 재확인.
    #   · pykrx 선물 상품군 28개에 야간·EUREX·CME 연계 상품이 없다
    #   · 코스피200 선물 전 종목이 '(주간)' 으로만 조회되고 alternative=True 도 동일
    #   · 네이버 FUT API 는 거래시간이 09:00~15:30 (정규장)
    # 대신 같은 시간대(미국 정규장)에 거래되는 한국 대리지표 EWY 를 맨 앞에 세운다.
    # 야간선물과 EWY 는 같은 야간 뉴스를 반영하므로 '밤사이 한국'을 읽는 목적에는 대체 가능하다.
    PRIO = ["iShares MSCI 한국 ETF", "필라델피아 반도체", "Nasdaq", "S&P 500", "Dow Jones",
            "Russell 2000", "VIX", "Nasdaq 선물", "S&P 선물", "Dow 선물"]
    kr_proxy = [it for it in (mk.get("아시아") or [])
                if (it.get("name") or "").startswith("iShares MSCI 한국")]
    pool = kr_proxy + [it for grp in ("미국_지수", "미국_선물") for it in (mk.get(grp) or [])]
    pool.sort(key=lambda it: PRIO.index(it.get("name")) if it.get("name") in PRIO else len(PRIO))
    for it in pool:
        nm = it.get("name") or it.get("label") or "?"
        ch = it.get("change_pct", it.get("chg_pct", it.get("chg")))
        if ch is not None:
            arrow = "🔺" if float(ch) >= 0 else "🔻"
            if nm.startswith("iShares MSCI 한국"):
                nm, tag = "한국 ETF(EWY) — 밤사이 한국", " 🇰🇷" + ewy_tag(it)   # 야간선물 대용
            else:
                tag = " ⭐" if nm == "필라델피아 반도체" else ""    # 국내 반도체 직결 지표
            lines.append(f"  {arrow} {nm} {pct(ch)}{tag}")
    if lines:
        # 데이터가 오늘 것이 아니면 제목에 기준일을 박아 오해를 막는다.
        _at = parse_kst(ov.get("generated_at"))
        _t = "🌎 밤사이 해외" + (f" (기준 {_at:%m-%d %H:%M} — 미국 마감 전 값)" if _at and _at < us_close_kst(now)
                             else f" (기준 {_ovg})" if _ovg and _ovg != now.strftime("%Y-%m-%d") else "")
        _note = ("\n  ※ EWY=미국 상장 한국 ETF. 국내 야간선물은 공개 시세 경로가 없어 "
                 "같은 시간대 거래되는 EWY로 대신 봅니다.") if kr_proxy else ""
        S.append(_t + "\n" + "\n".join(lines[:10]) + _note)

    # ── 오늘 시초가·종합신호 ──
    cs = L("composite_signal")
    kp = ov.get("kospi_open_prediction")
    lines = []
    if kp:
        lines.append(f"  시초가: {kp}")
    if cs.get("bias"):
        fut = f" (야간선물 {pct(cs.get('futures_pct'))})" if cs.get("futures_pct") is not None else ""
        lines.append(f"  종합신호: {cs['bias']} · 점수 {cs.get('score')}{fut}")
    if cs.get("decoupling_warn"):
        lines.append(f"  ⚠️ {cs.get('warn_msg') or '디커플링 경고 — 선물신호 신뢰도 낮음'}")
    if lines:
        S.append("🔮 오늘 KOSPI\n" + "\n".join(lines))

    # ── 시장 폭 괴리 — 엇갈린 날에만 섹션이 생긴다 ──
    mb = L("market_breadth")
    lines = breadth_divergence(mb, now.date())
    if lines:
        S.append(f"📊 시장 폭 괴리 (기준 {mb.get('as_of')})\n" + "\n".join(lines)
                 + "\n  ※ 시총 상위 코스피·코스닥 각 400종목 기준, 보합 제외")

    # ── 시장 심리 ──
    vk = L("vkospi")
    fg = L("fear_greed")
    lines = []
    if vk.get("value") is not None:
        lines.append(f"  VKOSPI {vk['value']} ({pct(vk.get('change_pct'))}) {vk.get('status', '')}")
    us = fg.get("us") or {}
    cr = fg.get("crypto") or {}
    if us.get("score") is not None:
        lines.append(f"  美 공포탐욕 {us['score']:.0f} ({us.get('rating', '')}) · 크립토 {cr.get('value', '—')} ({cr.get('rating', '')})")
    if lines:
        S.append("😱 시장 심리\n" + "\n".join(lines))

    # ── 미국 시장폭 게이트 (2026-12-06 추가: 국내 게이트의 해외 짝) ──
    us = us_section(L("us_breadth"), L("minervini_us"))
    if us:
        S.append(us)

    # ── 암호화폐 (2026-12-06 추가: 심리 한 줄뿐이었다 — BTC·시총·도미넌스·스테이블코인·ETF 흐름을 한 블록으로) ──
    cs = crypto_section(L("bitcoin_standard"), fg, L("market_cap_tracker"), L("crypto_breadth"))
    if cs:
        S.append(cs)

    # ── 글로벌 매크로 ──
    # 지금까지 브리핑은 '한국 증시'에만 붙어 있었다. 그런데 국내 시초가를 흔드는 것은
    # 대개 환율·금리·유가와 해외 위험지표다. 이미 수집 중인데 화면에만 없었다.
    # 숫자를 나열하기보다 '레벨 + 변동 + 경고'만 추려 4줄 안에 담는다.
    def _find(group, name):
        for it in (mk.get(group) or []):
            if (it.get("name") or "") == name:
                return it
        return None

    def _lv(it, fmt="{:,.2f}", unit=""):
        if not it:
            return None
        p = it.get("price", it.get("current"))
        c = it.get("change_pct")
        if p is None:
            return None
        return f"{fmt.format(float(p))}{unit} ({pct(c)})" if c is not None else f"{fmt.format(float(p))}{unit}"

    # 한 줄에 여러 항목을 '·'로 붙이면 카드 폭에서 어지럽게 접힌다.
    # '밤사이 해외'처럼 소제목 아래 한 줄에 하나씩 둔다.
    # 대시보드 렌더가 앞 공백을 잘라내므로(l.trim()) 들여쓰기 대신
    # 화살표·신호등 이모지로 항목임을 표시한다.
    def _arrow(it):
        c = (it or {}).get("change_pct")
        return "🔺" if c is not None and float(c) >= 0 else ("🔻" if c is not None else "▪")

    DOT = {"green": "🟢", "amber": "🟡", "yellow": "🟡", "red": "🔴"}
    mlines = []
    fx = [(_find("통화_금리", "USD/KRW"), "USD/KRW", "{:,.2f}", ""),
          (_find("통화_금리", "달러 인덱스"), "달러인덱스", "{:.2f}", ""),
          (_find("통화_금리", "美 10Y 국채"), "美10Y", "{:.2f}", "%")]
    fxs = [f"  {_arrow(it)} {lab} {_lv(it, f_, u)}" for it, lab, f_, u in fx if _lv(it, f_, u)]
    if fxs:
        mlines.append("  💱 환율 · 금리")
        mlines += fxs
    cm = [(_find("원자재", "WTI 원유"), "WTI 원유", "${:,.2f}", ""),
          (_find("원자재", "금 (Gold)"), "금", "${:,.0f}", "")]
    cms = [f"  {_arrow(it)} {lab} {_lv(it, f_, u)}" for it, lab, f_, u in cm if _lv(it, f_, u)]
    if cms:
        mlines.append("  🛢 원자재")
        mlines += cms

    # 위험 게이지 — 네 파일에 흩어져 있던 것을 한 묶음으로 모은다.
    ls, cs2, jc = L("liquidity_stress"), L("credit_spread"), L("japan_crisis")
    gauges = []
    if ls.get("overall"):
        gauges.append(f"  {DOT.get(ls.get('overall_color'), '⚪')} 유동성 "
                      f"{str(ls['overall']).split('—')[0].strip().lstrip('🟢🟡🔴 ')}")
    if cs2.get("macro_regime"):
        gauges.append(f"  {cs2.get('macro_regime_emoji', '⚪')} 신용 {cs2['macro_regime']}")
    cp, cri = (jc.get("carry_pressure") or {}), (jc.get("crisis") or {})
    if cp.get("score") is not None:
        gauges.append(f"  {DOT.get(cp.get('severity'), '⚪')} 엔캐리 압력 "
                      f"{cp['score']}/100 ({cp.get('level', '')})")
    if cri.get("score") is not None:
        gauges.append(f"  {DOT.get(cri.get('severity'), '⚪')} 日 위기 점수 "
                      f"{cri['score']:.0f}/100 ({cri.get('level', '')})")
    if gauges:
        mlines.append("  🚦 위험 게이지")
        mlines += gauges

    # 환율 개입 압력 — 경고 수준일 때만. 원화 저평가는 외국인 수급과 직결된다.
    fi = (L("fx_intervention").get("signal") or {})
    if fi.get("level") and fi.get("color") in ("red", "amber"):
        mlines.append(f"  {fi['level']}")
        for r in (fi.get("reasons") or [])[:3]:
            mlines.append(f"  ▪ {r}")
    if mlines:
        S.append("🌐 글로벌 매크로\n" + "\n".join(mlines))

    # ── 추세추종 신호 (9종목) ──
    ts = L("trend_signal")
    lines = []
    emo = {"green": "🟢", "yellow": "🟡", "red": "🔴"}
    for t in (ts.get("tickers") or []):
        lines.append(f"  {emo.get(t.get('verdict_color'), '⚪')} {t.get('name')}: {t.get('verdict')}")
    if lines:
        S.append("🧭 추세추종 신호\n" + "\n".join(lines))

    # ── 공매도 잔고 특이 (주의/경고 + 5일 급증만) ──
    si = L("short_interest")
    lines = []
    for s in (si.get("stocks") or []):
        if s.get("signal") in ("caution", "warning"):
            tr = "▲" if s.get("trend") == "up" else "▼" if s.get("trend") == "down" else "—"
            lines.append(f"  {'🔴' if s['signal'] == 'warning' else '🟡'} {s['name']} {s.get('ratio')}% ({tr}{s.get('chg_5d'):+}%p/5일)")
        elif s.get("trend") == "up" and (s.get("chg_5d") or 0) >= 0.5:
            lines.append(f"  ⚠️ {s['name']} 잔고 급증 {s.get('chg_5d'):+}%p/5일 (현재 {s.get('ratio')}%)")
    # 거래 비중 급증 — 잔고(T+2)보다 하루 빠르고, 잔고가 정체여도 움직임이 잡힌다.
    # 두 '비중'은 분모가 달라(잔고=상장주식수 / 거래=당일거래량) 줄을 나눠 섞이지 않게 쓴다.
    vlines, vasof = [], ""
    for s_ in (si.get("stocks") or []):
        v = s_.get("volume") or {}
        if not v.get("ratio"):
            continue
        vasof = v.get("asof") or vasof
        if v.get("spike") or (v.get("vs_avg_pp") or 0) >= 5:
            mk = "⚡" if v.get("spike") else "▲"
            vlines.append(f"  {mk} {s_['name']} 거래비중 {v['ratio']}% "
                          f"(5일평균 {v.get('avg_5d')}% 대비 {v.get('vs_avg_pp'):+}%p)")
    if lines:
        S.append(f"🩳 공매도 잔고 특이 (T+2 · {si.get('asof', '')})\n" + "\n".join(lines))
    if vlines:
        S.append(f"⚡ 공매도 거래 급증 (T+1 · {vasof})\n" + "\n".join(vlines)
                 + "\n  ※ 거래비중=그날 거래량 중 공매도 비율 — 잔고(누적)와 분모가 다름")

    # ── 공매도 압력·숏커버 스크리너 (시총 상위 800, KRX × 시장폭·외인 수급) — 상위 3개씩만 ──
    sp = L("short_pressure")
    plines = [f"  ▼ {r.get('name')}: {' · '.join(r.get('reasons') or [])}" for r in (sp.get("pressure") or [])[:3]]
    clines = [f"  ▲ {r.get('name')}: {' · '.join(r.get('reasons') or [])}" for r in (sp.get("cover") or [])[:3]]
    if plines or clines:
        cnt = sp.get("counts") or {}
        S.append(f"🩳 공매도 압력 {cnt.get('pressure', 0)}종목 · 숏커버 후보 {cnt.get('cover', 0)}종목 (거래 {sp.get('asof_volume', '')} · 잔고 {sp.get('asof_balance', '')})\n"
                 + "\n".join(plines + clines)
                 + "\n  ※ 실행된 공매도의 결과를 보여줄 뿐 유입을 예측하지 않음 · 한국은 숏스퀴즈가 드묾")

    # ── 개인 수급 (감시 전 종목) ──
    # 이전엔 70% 이상만 보여줘서 보유·관심 종목이 통째로 빠졌다(SK하이닉스 45%·로보티즈 30% 등).
    # '물림이 적다'는 것도 매물대 부담이 가볍다는 유의미한 정보이므로 전 종목을 신호등으로 표시한다.
    pb = L("personal_buy_dist")
    rows = sorted((s for s in (pb.get("stocks") or []) if s.get("above_frac") is not None),
                  key=lambda s: -s["above_frac"])
    if rows:
        def _pl(s):
            f = s["above_frac"]
            ic = "🔴" if f >= 70 else "🟡" if f >= 40 else "🟢"
            va = s.get("vs_avg_pct")
            vs = f" · 평단대비 {va:+}%" if va is not None else ""
            return f"  {ic} {s['name']} 물린물량 {f}%{vs}"
        heavy = sum(1 for s in rows if s["above_frac"] >= 70)
        S.append(f"👥 개인 물림 현황 (매물대 부담 · {heavy}종목 주의)\n" + "\n".join(_pl(s) for s in rows)
                 + "\n  ※ 물린물량=현재가 위에서 개인이 순매수한 비율 — 높을수록 반등 시 매물 압박")

    # ── 밸류에이션 ──
    kv = L("kospi_valuation")
    if kv.get("per") is not None:
        _r2 = lambda v: (f"{float(v):.2f}".rstrip("0").rstrip(".") if v is not None else "—")
        # 기준일이 직전 거래일보다 뒤처지면 그대로 두지 않고 표기한다.
        # 폴백 출처가 하루 늦게 갱신돼 조용히 뒤처지는 일이 있었다(2026-08-07).
        _lag = kv.get("asof_lag_days")
        _lagtxt = f" ⚠️{_lag}일 지연" if _lag else ""
        S.append(f"📐 코스피 밸류 ({kv.get('asof', '')}{_lagtxt})\n"
                 f"  후행PER {_r2(kv.get('per'))} · PBR {_r2(kv.get('pbr'))} · 배당 {_r2(kv.get('div_yield'))}%")

    # ── 예측 성적 자기평가 ──
    # 제목만 싣고 본문을 비워 두면 "PQI 58.4"라는 숫자 하나만 남아 아무 판단도 못 한다.
    # prediction_quality.py 가 이미 진단·권고까지 만들어 두므로 그것을 함께 보인다.
    pq = L("prediction_quality")
    if pq.get("pqi_overall") is not None:
        head = (f"🎯 예측 자기평가: PQI {pq['pqi_overall']} {pq.get('grade', '')}"
                + (f" (추세 {pq.get('trend'):+})" if pq.get("trend") is not None else ""))
        lines = []
        dg = pq.get("diagnosis") or {}
        if dg:
            lines.append(f"  방향 {dg.get('dir_avg', '—')}% · 종가오차 {dg.get('mae_avg', '—')}% · "
                         f"밴드적중 {dg.get('range_avg', '—')}% · 급오차일 {dg.get('big_miss_avg', '—')}%")
        # 모델별 성적 — 어느 모델이 발목을 잡는지 한 줄로
        ms = [m for m in (pq.get("models") or []) if isinstance(m, dict) and m.get("pqi") is not None]
        if ms:
            ms.sort(key=lambda m: m["pqi"], reverse=True)
            lines.append("  " + " · ".join(f"{m.get('name')} {m['pqi']}" for m in ms[:4]))
        # 자동진단 권고 — 우선순위 순, 자동적용 가능 여부까지
        for r in (pq.get("recommendations") or [])[:2]:
            mark = "🔧" if r.get("auto_safe") else "⚠️"
            lines.append(f"  {mark} {r.get('issue')} → {r.get('fix')}")
        dv = pq.get("delta_vs_prev_version")
        if dv is not None:
            lines.append(f"  이전 모델 버전 대비 {dv:+}p")
        S.append(head + ("\n" + "\n".join(lines) if lines else ""))

    # ── 오늘·내일 일정 ──
    ec = L("economic_calendar")
    today_s = now.strftime("%Y-%m-%d")
    tomorrow_s = (now + timedelta(days=1)).strftime("%Y-%m-%d")
    evs = [e for e in (ec.get("events") or []) if e.get("date") in (today_s, tomorrow_s)]
    evs.sort(key=lambda e: (e.get("date"), 0 if e.get("impact") == "HIGH" else 1))
    lines = [f"  {'🔥' if e.get('impact') == 'HIGH' else '·'} [{('오늘' if e.get('date') == today_s else '내일')}] {e.get('title')}" for e in evs[:6]]
    if lines:
        S.append("📅 오늘·내일 주요 일정\n" + "\n".join(lines))

    # ── 이번 달 남은 주요 일정 (HIGH 임팩트 중심 — 미리 대비용) ──
    mon = now.strftime("%Y-%m")
    ahead = [e for e in (ec.get("events") or [])
             if str(e.get("date", "")).startswith(mon) and e.get("date") > tomorrow_s]
    ahead.sort(key=lambda e: e.get("date"))
    hi = [e for e in ahead if e.get("impact") == "HIGH"][:7]
    rest = [e for e in ahead if e.get("impact") != "HIGH"][:3]
    if hi or rest:
        def _fmt(e):
            d = str(e.get("date", ""))
            dd = f"{int(d[5:7])}/{int(d[8:10])}"
            return f"  {'🔥' if e.get('impact') == 'HIGH' else '·'} {dd} {e.get('title')}"
        body = "\n".join(_fmt(e) for e in hi + rest)
        S.append(f"🗓️ {now.month}월 남은 주요 일정 ({len(ahead)}건 중 상위)\n" + body)

    # ── 파생 만기일 (규칙 기반 자동 계산) ──
    try:
        from core.expiry import upcoming as _upcoming
        exp = _upcoming(today=now.date(), months=4)[:4]
    except Exception as e:
        print(f"  [WARN] 만기일 계산 실패: {e}")
        exp = []
    if exp:
        WDK = "월화수목금토일"

        def _fx(x):
            y, m, dd = (int(v) for v in x["date"].split("-"))
            wd = WDK[date(y, m, dd).weekday()]
            mark = "🔥" if (x["quad"] or x["d_day"] <= 3) else "·"
            near = "  ← 임박" if x["d_day"] <= 3 else ""
            adj = " (휴일보정)" if x.get("holiday_adjusted") else ""
            return f"  {mark} D-{x['d_day']:<3} {m}/{dd}({wd}) {x['region']} {x['title']}{adj}{near}"
        lines = [_fx(x) for x in exp]
        nxt = exp[0]
        if nxt["d_day"] <= 5:                       # 임박 시 대응 포인트 한 줄 부연
            lines.append(f"  ↳ {nxt['note']}")
        lines.append("  ※ 만기일=韓 둘째 목요일 · 美 셋째 금요일. 휴장일(설·추석 등 음력 공휴일, "
                     "美 Good Friday 포함)이면 직전 거래일로 자동 보정")
        S.append("⏳ 파생 만기일\n" + "\n".join(lines))

    # ── 주요 뉴스 톱3 ──
    # 텔레그램 본문에는 제목만 넣는다(구글 뉴스 URL이 300자+라 4096자 제한을 잡아먹음).
    # 원문 링크는 아래 JSON에만 실어 대시보드에서 클릭으로 열 수 있게 한다.
    mn = L("market_news")
    # market_news.json 은 최신순으로 저장된다(피드 성격). 브리핑은 3건만 실으므로
    # 최신순 앞 3건을 그대로 쓰면 방금 올라온 투자 칼럼이 뽑히고 정작 시장을 움직인
    # 헤드라인이 빠진다. priority(카테고리 가중 + 방향성 판정)로 다시 골라낸다.
    # 동점이면 원래 순서(=최신순)를 유지한다. pub 은 RFC 2822 문자열이라
    # 문자열 정렬하면 요일 이름순이 되어 의미가 없다.
    # priority 가 없는 예전 데이터면 전부 0 → 기존 동작(최신 3건) 그대로.
    items = [it for _, it in sorted(enumerate(mn.get("items") or []),
                                    key=lambda p: (-p[1].get("priority", 0), p[0]))][:3]
    news_links = []
    if items:
        S.append("📰 주요 뉴스\n" + "\n".join(f"  • {(it.get('title') or '')[:70]}" for it in items))
        for it in items:
            title = (it.get("title") or "").strip()
            if not title:
                continue
            # 구글 뉴스 제목은 "헤드라인 - 언론사" 형식 → 언론사를 분리해 따로 표시.
            # 야후 등 다른 소스는 접미사가 없고, 제목 중간의 ' - '를 언론사로 오인하면
            # 헤드라인이 잘리므로 짧고 문장부호로 끝나지 않을 때만 언론사로 본다.
            headline, _, tail = title.rpartition(" - ")
            if headline and len(tail) <= 40 and not tail.rstrip().endswith((".", "?", "!")):
                source = tail
            else:
                headline, source = title, ""
            news_links.append({
                "text": headline,
                "source": source,
                "url": it.get("link") or "",
                "category": it.get("category") or "",
                "cat_emoji": it.get("cat_emoji") or "",
                "sent_emoji": it.get("sent_emoji") or "",
                "region": it.get("region") or "",
            })

    # ── 데이터 신선도 경고 ──
    fr = L("freshness")
    if fr.get("stale_count"):
        S.append(f"🚨 데이터 정체 {fr['stale_count']}건 — 대시보드 배너 확인")

    S.append(f"🔗 대시보드: {SITE}\n※ 자동 생성 요약 · 투자자문 아님")

    report = "\n\n".join(S)
    print(report)
    print(f"\n[길이] {len(report)}자 · 섹션 {len(S)}개")

    # ── 대시보드용 JSON 저장 (섹션 구조 + 최근 7일 아카이브) ──
    try:
        sections = []
        for s in S:
            p = s.split("\n")
            sections.append({"title": p[0], "lines": [x for x in p[1:] if x.strip()]})

        # 섹션 부가정보 — lines(텍스트)는 그대로 두고 links를 덧붙인다.
        # 대시보드는 links가 있으면 클릭 가능한 항목으로, 없으면 기존 텍스트로 렌더한다
        # (아카이브된 지난 브리핑은 links가 없으므로 자동으로 텍스트 폴백).
        extras = {
            "📰 주요 뉴스": {"links": news_links, "jump": "market-news-section",
                             "jump_label": "전체 뉴스"},
            "🌎 밤사이 해외": {"jump": "overseas-market-section",
                              "jump_label": "해외 시장 동향"},
        }
        for sec in sections:
            for prefix, extra in extras.items():
                if sec["title"].startswith(prefix):
                    sec.update({k: v for k, v in extra.items() if v})
                    break

        today_str = now.strftime("%Y-%m-%d")
        out_path = os.path.join(DOCS, "morning_report.json")
        archive = []
        try:                                              # 기존 리포트를 아카이브로 밀어넣기
            with open(out_path, encoding="utf-8") as f:
                prev = json.load(f)
            if prev.get("date") and prev["date"] != today_str:
                archive.append({"date": prev["date"], "weekday": prev.get("weekday", ""),
                                "sections": prev.get("sections", [])})
            archive += [a for a in (prev.get("archive") or []) if a.get("date") != today_str]
        except Exception:
            pass
        payload = {
            "generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"),
            "date": today_str, "weekday": WD[now.weekday()],
            "sections": sections, "archive": archive[:7],
            "note": "매일 아침(KST 06~08시) 자동 생성 — 대시보드 수집 데이터의 규칙기반 종합 요약(LLM 미사용). 텔레그램과 동일 내용. 투자자문 아님.",
        }
        os.makedirs(DOCS, exist_ok=True)
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
        print(f"[OK] {out_path} (섹션 {len(sections)} · 아카이브 {len(archive[:7])}일)")
    except Exception as e:
        print(f"[WARN] JSON 저장 실패: {e}")

    # 텔레그램 발송 (4096자 제한 → 섹션 경계로 분할)
    try:
        from core import send_message, get_secret
        if not get_secret("TELEGRAM_FINANCE_BOT_TOKEN"):
            print("[INFO] 텔레그램 토큰 없음 — 발송 생략(보고서 출력만).")
            return 0
        chunks, cur = [], ""
        for sec in S:
            if len(cur) + len(sec) + 2 > 3800:
                chunks.append(cur)
                cur = sec
            else:
                cur = (cur + "\n\n" + sec) if cur else sec
        if cur:
            chunks.append(cur)
        ok = all(send_message(c) for c in chunks)
        print(f"[{'OK' if ok else 'WARN'}] 텔레그램 {len(chunks)}건 발송{'' if ok else ' (일부 실패)'}")
    except Exception as e:
        print(f"[WARN] 발송 실패: {e}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
