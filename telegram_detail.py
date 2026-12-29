"""텔레그램 상세 보고: AI 코멘트 · 종목 주가 · 지정학 리스크 · 포트폴리오.

docs/data.json(대시보드 데이터)과 config/sectors.json 구성을 받아 본문을 만든다.
네트워크를 쓰지 않는다. 전송은 daily_sector_analysis.send_telegram_report가 한다.
"""

LIMIT = 4000  # 텔레그램 제한 4096자에서 여유를 둔 값


def is_current(data, date_str):
    """data.json이 이 실행 날짜의 것인지 (대시보드 생성 실패 시 옛 값 전송 방지)."""
    return str(data.get("generated_at", ""))[:10].replace("-", "") == date_str


def _price(ticker, price):
    if price is None:
        return "주가 없음"
    if ticker.isdigit():
        return f"{price:,.0f}원"
    return f"${price:,.2f}"


def _change(pct):
    return "" if pct is None else f" ({pct:+.2f}%)"


def _commentary(ai):
    if not ai:
        return []
    lines = ["[AI 투자 코멘트]"]
    if ai.get("market_overview"):
        lines.append(f"- 종합: {ai['market_overview']}")
    groups = {}
    for p in ai.get("sector_picks") or []:
        groups.setdefault(p.get("signal", "기타"), []).append(p.get("sector", "?"))
    for signal, names in groups.items():
        lines.append(f"- 섹터 {signal}: {', '.join(names)}")
    for r in ai.get("risk_assessment") or []:
        lines.append(f"- 리스크({r.get('type')}/{r.get('severity')}): {r.get('description')}")
    for a in ai.get("action_items") or []:
        lines.append(f"- 권고({a.get('priority')}): {a.get('action')} - {a.get('detail')}")
    return lines


def _geopolitical(geo, prev_geo):
    if not geo or geo.get("risk_score") is None:
        return []
    score = float(geo["risk_score"])
    lines = ["[지정학 리스크]"]
    delta = "직전 값 없음" if prev_geo is None else f"직전 {prev_geo:.1f}, {score - prev_geo:+.1f}"
    lines.append(f"- 점수: {score:.1f}/100 [{geo.get('risk_level', '?')}] ({delta})")
    cats = [c for c in geo.get("categories") or [] if c.get("score")]
    if cats:
        lines.append("- 요인: " + ", ".join(f"{c['category']} {c['score']:g}" for c in cats[:3]))
    assets = [f"{a['name']} {a['current_value']:,} (주간 {a.get('week_change', '-')})"
              for a in geo.get("safe_haven_assets") or [] if a.get("current_value") is not None]
    lines += [f"- {x}" for x in assets[:5]]
    return lines


def _stocks(data, sectors):
    info = {}
    for s in data.get("sectors") or []:
        for x in s.get("stocks") or []:
            info.setdefault(x.get("ticker"), x)
    lines, marked = ["[종목별 레짐/심리/주가]"], False
    for sec in sectors.values():
        lines.append(f"{sec['name']}:")
        for ticker, name in sec["tickers"].items():
            x = info.get(ticker, {})
            price = _price(ticker, x.get("price")) + _change(x.get("change_pct"))
            mark = "*" if x.get("regime_basis") == "price" else ""
            marked = marked or bool(mark)
            lines.append(f"  {name} {price} | {x.get('regime') or '-'}{mark} | "
                         f"{x.get('sentiment_label') or '-'}({x.get('sentiment_score') or '-'})")
    if marked:
        lines.append("* 레짐 분석에 실패해 최근 주가로 대신 계산한 값")
    return lines


def _portfolios(data, sectors):
    rows = (data.get("portfolios") or {}).get("sectors") or []
    if not rows:
        return []
    by_name = {s["name"].replace("/", "_"): s for s in sectors.values()}
    lines = ["[포트폴리오 추천 (과거 수익률 기반 모델 산출)]"]
    def _stable_sharpe(p):
        value = ((p.get("allocations") or {}).get("stable") or {}).get("sharpe")
        return value if value is not None else (p.get("sharpe_ratio") or 0)

    for p in sorted(rows, key=_stable_sharpe, reverse=True):
        stable = (p.get("allocations") or {}).get("stable") or {}
        weights = stable.get("weights") or {}
        equal = (f"샤프 {p.get('sharpe_ratio')}, 연 {p.get('annual_return')}, "
                 f"최대낙폭 {p.get('max_drawdown')}")
        if not weights:
            lines.append(f"- {p['name']}: 동일 비중 {equal}")
            continue
        # 가중치 키는 8자로 잘린 영문명이지만 순서는 sectors.json과 같다
        names = list(by_name.get(p["name"], {}).get("tickers", {}).values())
        labels = names if len(names) == len(weights) else list(weights)
        # 추천 비중과 그 비중으로 계산한 성과를 나란히 둔다. 동일 비중 성과는 비교용이다.
        lines.append(f"- {p['name']} 안정형: 샤프 {stable.get('sharpe', '-')}, 연 {stable.get('return', '-')}, "
                     f"변동성 {stable.get('volatility', '-')}")
        lines.append("  비중: " + ", ".join(f"{n.strip()} {w}" for n, w in zip(labels, weights.values())))
        lines.append(f"  (동일 비중이면 {equal})")
    return lines


def split_text(text, limit=LIMIT):
    """줄 경계에서 limit 이하로 나눈다."""
    parts, cur = [], ""
    for line in text.split("\n"):
        while len(line) > limit:
            if cur:
                parts.append(cur)
                cur = ""
            parts.append(line[:limit])
            line = line[limit:]
        if cur and len(cur) + 1 + len(line) > limit:
            parts.append(cur)
            cur = line
        else:
            cur = f"{cur}\n{line}" if cur else line
    if cur.strip():
        parts.append(cur)
    return parts


def build_messages(data, sectors, prev_geo=None):
    header = [f"AI Finance 상세 ({data.get('generated_at', '?')} 기준)"]
    blocks = [header, _commentary(data.get("ai_commentary")),
              _geopolitical(data.get("geopolitical"), prev_geo),
              _stocks(data, sectors), _portfolios(data, sectors)]
    return split_text("\n\n".join("\n".join(b) for b in blocks if b))
