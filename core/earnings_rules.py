"""실적 급증 + 시장 반응 규칙 (순수 함수) — 모의 기록 earnings_paper.py 가 쓴다.

규칙은 2027-01-01 과거 검증(2022~26년)에 쓴 그대로 고정한다. 기록이 쌓이는 동안 숫자를 바꾸면 기록이 무의미해진다.
"""
import re
from datetime import date, timedelta
from html import unescape

MIN_CAP = 5e11          # 시총 5천억
MIN_VALUE = 1e9         # 20일 평균 거래대금 10억
MIN_BARS = 60           # 거래량이 있는 날이 이만큼 이어져야 대상
TOP = 0.8               # 직전 365일 발표의 상위 20%
MIN_HISTORY = 200
HOLD = 60               # 거래일
COST = 0.003
UNITS = {"원": 1, "천원": 1e3, "백만원": 1e6, "억원": 1e8, "십억원": 1e9, "조원": 1e12}


def num(s):
    """'1,234' '-1,234' '△1,234' '(1,234)' → float. 빈칸·'-'·글자는 None"""
    s = re.sub(r"[\s,]", "", str(s or ""))
    m = re.fullmatch(r"([-△▲−]?)(\(?)(-?)(\d+(?:\.\d+)?)\)?", s)
    if not m:
        return None
    return -float(m[4]) if m[1] or m[2] or m[3] else float(m[4])


def _rows(html):
    html = re.sub(r"(?is)<(style|script).*?</\1>", "", html)
    for tr in re.findall(r"(?is)<tr\b.*?</tr>", html):
        yield [re.sub(r"\s+", " ", unescape(re.sub(r"<[^>]+>", " ", c))).strip()
               for c in re.findall(r"(?is)<t[dheu]\b[^>]*>(.*?)</t[dheu]>", tr)]


def _unit(text):
    m = re.search(r"단위\s*:\s*([^\s,)]+)", text)
    return UNITS.get(m[1]) if m else None


def _d(s):
    m = re.fullmatch(r"(\d{4})-(\d\d)-(\d\d)", s)
    return date(*map(int, m.groups())) if m else None


def skip_title(name):
    """실적 공시가 아니거나, 자회사 실적·월별 실적·전망이면 True"""
    name = re.sub(r"\s+", "", name)
    return not ("잠정" in name or "손익구조" in name) or any(w in name for w in ("자회사", "월별", "전망"))


def parse_filing(html):
    """공시 원문 → {kind: 'q'|'y', end, cur, prev, con} (원 단위). 읽을 수 없으면 ValueError(이유)"""
    rows = [r for r in _rows(html) if r]
    flat = " ".join(" ".join(r) for r in rows[:25])
    if "당해사업연도" in flat.replace(" ", "") and "손익구조" in flat.replace(" ", ""):
        return _parse_year(rows)
    span, unit, op = {}, None, None
    for r in rows:
        key = r[0].replace(" ", "")
        if key in ("당기실적", "전년동기실적") and len(r) >= 4 and key not in span:
            span[key] = (_d(r[1]), _d(r[-1]))
        if unit is None and "단위" in " ".join(r):
            unit = _unit(" ".join(r))
            if unit is None:
                raise ValueError("단위를 읽지 못함")
        if op is None and key == "영업이익" and len(r) >= 7 and r[1].replace(" ", "") == "당해실적":
            op = (num(r[2]), num(r[6]))
    cur, prev = span.get("당기실적"), span.get("전년동기실적")
    if not cur or not cur[0] or not cur[1]:
        raise ValueError("실적 기간을 읽지 못함")
    if not 80 <= (cur[1] - cur[0]).days <= 100 or cur[1].month % 3:
        raise ValueError("분기 실적이 아님")
    if prev and prev[1] and not 355 <= (cur[1] - prev[1]).days <= 375:
        raise ValueError("작년 같은 분기가 아님")
    if not op or None in op:
        raise ValueError("영업이익이 없음")
    if unit is None:
        raise ValueError("단위를 읽지 못함")
    return {"kind": "q", "end": cur[1].isoformat(), "cur": op[0] * unit, "prev": op[1] * unit, "con": "연결실적" in flat.replace(" ", "")}


def _parse_year(rows):
    unit = end = op = None
    con = False
    for r in rows:
        key = r[0].replace(" ", "")
        if "재무제표의종류" in key:
            con = "연결" in r[-1]
        if end is None and key.endswith("종료일") and len(r) >= 2:
            end = _d(r[1])
        if "손익구조" in key and "단위" in key and unit is None:
            unit = _unit(r[0])
        if op is None and key.lstrip("-") == "영업이익" and len(r) >= 3:
            op = (num(r[1]), num(r[2]))
    if not end or end.month != 12:
        raise ValueError("12월 결산 연간 실적이 아님")
    if not op or None in op:
        raise ValueError("영업이익이 없음")
    if unit is None:
        raise ValueError("단위를 읽지 못함")
    return {"kind": "y", "end": end.isoformat(), "cur": op[0] * unit, "prev": op[1] * unit, "con": con}


def quantile(vals, q):
    """pandas 기본과 같은 선형 보간"""
    v = sorted(vals)
    k = (len(v) - 1) * q
    i = int(k)
    return v[i] + (v[min(i + 1, len(v) - 1)] - v[i]) * (k - i)


def threshold(history, day):
    """history: [[발표일, 코드, 연도, 분기, S]] → 직전 365일(당일 제외) 상위 20% 기준. 표본이 모자라면 None"""
    lo = (date.fromisoformat(day) - timedelta(days=365)).isoformat()
    v = [h[4] for h in history if lo <= h[0] < day]
    return quantile(v, TOP) if len(v) >= MIN_HISTORY else None


# ── 시세: charts[code] = {날짜: (시가, 종가, 거래량)}, days = 거래일 목록(오래된 순)
def close_at(ch, days, i):
    """i일 종가. 거래정지·상장폐지로 비면 마지막 종가"""
    for k in range(i, -1, -1):
        b = ch.get(days[k])
        if b and b[1] > 0:
            return b[1]
    return None


def in_universe(ch, shares, days, i):
    """i일 종가 기준으로 대상인가"""
    b = ch.get(days[i]) if i >= 0 else None
    if not b or not shares or b[0] <= 0 or b[2] <= 0 or b[1] * shares < MIN_CAP or i + 1 < MIN_BARS:
        return False
    if any(days[k] not in ch for k in range(i - MIN_BARS + 1, i + 1)):
        return False
    return sum(ch[days[k]][1] * ch[days[k]][2] for k in range(i - 19, i + 1)) / 20 >= MIN_VALUE


def mean(v):
    v = list(v)
    return sum(v) / len(v) if v else None


def reaction(charts, shares, days, i, code):
    """발표 전날 종가 → 발표 다음 거래일 종가, 대상 평균 대비"""
    def ret(c):
        a, b = close_at(charts[c], days, i - 1), close_at(charts[c], days, i + 1)
        return b / a - 1 if a and b else None
    base = [ret(c) for c in charts if in_universe(charts[c], shares.get(c), days, i - 1)]
    m, r = mean(x for x in base if x is not None), ret(code)
    return None if m is None or r is None else r - m


def held_return(ch, days, entry, last):
    """entry일 시가 → last일 종가. 시가가 없으면(거래정지) None"""
    b = ch.get(days[entry])
    c = close_at(ch, days, last)
    return c / b[0] - 1 if b and b[0] > 0 and b[2] > 0 and c else None
