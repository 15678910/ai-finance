"""실적 급증 모의 기록 — 공시 해석, 기준선, 기록 시각, 수익 계산."""
import copy
from datetime import date, datetime, timedelta, timezone

import pytest

import earnings_paper as P
from core import earnings_rules as R

KST = timezone(timedelta(hours=9))


def table(*rows):
    return "<table>" + "".join("<tr>" + "".join(f"<td><span>{c}</span></td>" for c in r) + "</tr>" for r in rows) + "</table>"


def quarter(unit="백만원", start="2026-07-01", end="2026-09-30", pstart="2025-07-01", pend="2025-09-30", cur="25,452", prev="2,726"):
    return table(["당기실적", start, "~", end], ["전년동기실적", pstart, "~", pend], [f"1. 연결실적내용", f"단위 : {unit}, %"],
                 ["매출액", "당해실적", "1", "1", "1", "-", "1", "1", "-"],
                 ["영업이익", "당해실적", cur, "22,174", "14.8", "-", prev, "833.7", "-"], ["누계실적", "70,000", "-", "-", "-", "5", "-", "-"])


def year(cur="357,120,975", prev="358,760,767"):
    return table(["1. 재무제표의 종류", "연결"], ["- 시작일", "2025-01-01", "2024-01-01"], ["- 종료일", "2025-12-31", "2024-12-31"],
                 ["3. 매출액 또는 손익구조 변동내용(단위:천원)", "당해사업연도", "직전사업연도"], ["- 영업이익", cur, prev, "-1", "-0.5"])


@pytest.mark.parametrize("text,want", [("1,234", 1234), ("-1,234", -1234), ("△1,234", -1234), ("(1,234)", -1234), ("-", None), ("", None), ("흑자전환", None)])
def test_num(text, want):
    assert R.num(text) == want


def test_quarter_filing():
    p = R.parse_filing(quarter())
    assert (p["kind"], p["end"], p["cur"], p["prev"], p["con"]) == ("q", "2026-09-30", 25_452e6, 2_726e6, True)
    assert R.parse_filing(quarter(unit="억원", cur="-3", prev="5"))["cur"] == -3e8


def test_year_filing():
    p = R.parse_filing(year())
    assert (p["kind"], p["end"], p["cur"], p["con"]) == ("y", "2025-12-31", 357_120_975e3, True)


@pytest.mark.parametrize("kw,why", [
    (dict(start="2026-09-01"), "분기 실적이 아님"), (dict(start="2026-01-01"), "분기 실적이 아님"), (dict(start="2026-06-01", end="2026-08-31"), "분기 실적이 아님"),
    (dict(pend="2026-06-30"), "작년 같은 분기가 아님"), (dict(cur="-"), "영업이익이 없음"), (dict(prev="-"), "영업이익이 없음"), (dict(unit="달러"), "단위")])
def test_unusable_filing_is_rejected(kw, why):
    with pytest.raises(ValueError, match=why):
        R.parse_filing(quarter(**kw))


@pytest.mark.parametrize("name,skip", [
    ("연결재무제표기준영업(잠정)실적(공정공시)", False), ("매출액또는손익구조30%(대규모법인은15%)이상변경", False),
    ("영업(잠정)실적(공정공시)(자회사의 주요경영사항)", True), ("영업(잠정)실적(공정공시)(월별)", True), ("영업실적등에대한전망(공정공시)", True), ("주주총회소집결의", True)])
def test_titles(name, skip):
    assert R.skip_title(name) is skip


def test_wanted_prefers_preliminary_and_skips_known():
    row = lambda no, nm, code="000010", d="20270201": {"rcept_no": no, "report_nm": nm, "stock_code": code, "rcept_dt": d}
    rows = [row("3", "사업보고서 (2026.12)"), row("2", "영업(잠정)실적(공정공시)"), row("1", "연결재무제표기준영업(잠정)실적(공정공시)"),
            row("4", "[기재정정]영업(잠정)실적(공정공시)"), row("5", "영업(잠정)실적(공정공시)", code="999990"), row("6", "영업(잠정)실적(공정공시)")]
    assert [r["rcept_no"] for r in P.wanted(rows, {"000010"}, {"6"})] == ["1", "2", "3"]


def test_threshold_uses_only_the_previous_year():
    h = [["2026-06-01", "x", 2026, 1, i / 1000] for i in range(300)]
    t = R.threshold(h, "2026-07-01")
    assert t == pytest.approx(0.2392)
    assert R.threshold(h + [["2026-07-01", "x", 2026, 2, 9.0], ["2025-06-30", "x", 2025, 1, 9.0]], "2026-07-01") == t
    assert R.threshold(h[:199], "2026-07-01") is None


def history():
    return [["2026-12-01", f"h{i}", 2026, 3, i / 10000] for i in range(300)]


def blank():
    return {"started": "2027-01-01", "scanned": "2027-01-01", "history": history(), "events": [], "trades": [], "cohorts": {}, "seen": [], "unread": {}}


def filing(**kw):
    return {"rcept_no": "1", "rcept_dt": "20270201", "stock_code": "000010", "corp_name": "가", "report_nm": "영업(잠정)실적(공정공시)", **kw}


def test_add_event_once_per_quarter():
    s = blank()
    assert P.add_event(s, filing(), (2026, 4, 100e8, 0, ), 1e12)
    assert not P.add_event(s, filing(rcept_no="2"), (2026, 4, 900e8, 0), 1e12)
    e = s["events"][0]
    assert e["s"] == 0.01 and e["hit"] is False and len(s["events"]) == 1
    assert P.add_event(s, filing(stock_code="000020"), (2026, 4, 500e8, 0), 1e12) and s["events"][1]["hit"] is True
    assert not P.add_event(s, filing(stock_code="000030"), (2026, 3, 500e8, 0), 1e12)     # 분기 끝나고 100일 넘음


def test_periodic_report_of_recorded_quarter_is_not_read_again():
    s = blank()
    s["history"].append(["2027-02-01", "000010", 2026, 4, 0.1])
    assert P.already(s, filing(report_nm="사업보고서 (2026.12)"))
    assert not P.already(s, filing(report_nm="분기보고서 (2027.03)"))
    assert not P.already(s, filing())


def test_fourth_quarter_is_year_minus_nine_months(monkeypatch):
    monkeypatch.setattr(P, "filing_html", lambda k, no: year("400", "300"))
    monkeypatch.setattr(P, "accounts", lambda k, corps, y, m: {("000010", "CFS"): (1, 300_000 if y == 2025 else 250_000)})
    assert P.read_filing("k", filing(corp_code="c")) == (2025, 4, 100_000, 50_000)
    monkeypatch.setattr(P, "accounts", lambda *a: {})
    with pytest.raises(ValueError, match="3분기 누적"):
        P.read_filing("k", filing(corp_code="c"))


# ── 시세가 있는 흐름: 거래일 140일, 비교 종목 150개는 늘 100원
N = 140
DAYS = [(date(2027, 1, 1) + timedelta(days=i)).isoformat() for i in range(N)]


def market(n, jump=1.1, after=1.0, sig=100):
    """000010 은 sig-1일 종가 100 → sig일 종가 100*jump, 그 뒤 시가 그대로에서 after 배로"""
    days = DAYS[:n]
    flat = {d: (100.0, 100.0, 10 ** 8) for d in days}
    ch = {f"{i:05d}0": flat for i in range(100, 250)}
    x = {}
    for k, d in enumerate(days):
        p = 100.0 if k < sig else 100 * jump
        x[d] = (p, p if k <= sig else p * after, 10 ** 8)
    ch["000010"] = x
    return ch, {c: 1e10 for c in ch}, days


def state_with_event():
    s = blank()
    s["events"] = [{"code": "000010", "name": "가", "y": 2026, "q": 4, "date": DAYS[99], "s": 0.1, "hit": True}]
    return s


def at(day, hour=19):
    return datetime.fromisoformat(f"{day}T{hour:02d}:30:00").replace(tzinfo=KST)


def test_waits_for_reaction_day():
    s = state_with_event()
    P.update(s, *market(100), at(DAYS[99]))
    assert not s["trades"] and "result" not in s["events"][0]


def test_signal_entry_and_return():
    s = state_with_event()
    P.update(s, *market(101, after=1.2), at(DAYS[100]))
    t = s["trades"][0]
    assert t["status"] == "대기" and t["signal_day"] == DAYS[100] and t["rx"] == pytest.approx(0.1, abs=0.002)
    assert len(s["cohorts"][DAYS[100]]) == 151
    P.update(s, *market(102, after=1.2), at(DAYS[101]))
    assert t["status"] == "보유" and t["entry_day"] == DAYS[101] and t["days"] == 1
    assert t["ret"] == pytest.approx(0.2) and t["excess"] == pytest.approx(0.2 - 0.2 / 151 - R.COST, abs=1e-4)
    assert P.stats(s["trades"], "보유")["n"] == 1 and P.stats(s["trades"], "종료") == {"n": 0}


def test_closes_on_sixtieth_trading_day(monkeypatch):
    monkeypatch.setattr(R, "HOLD", 30)
    s = state_with_event()
    P.update(s, *market(101), at(DAYS[100]))
    P.update(s, *market(130), at(DAYS[129]))
    assert s["trades"][0]["status"] == "보유" and s["trades"][0]["days"] == 29
    P.update(s, *market(138), at(DAYS[137]))
    t = s["trades"][0]
    assert t["status"] == "종료" and t["exit_day"] == DAYS[130] and t["days"] == 30 and s["cohorts"] == {}
    done = copy.deepcopy(t)
    P.update(s, *market(140, after=5), at(DAYS[139]))
    assert t == done


def test_rule_numbers_are_frozen():
    assert (R.MIN_CAP, R.MIN_VALUE, R.TOP, R.HOLD, R.COST) == (5e11, 1e9, 0.8, 60, 0.003)


def test_late_record_is_excluded():
    s = state_with_event()
    P.update(s, *market(103), at(DAYS[102]))
    assert s["trades"][0]["status"] == "제외" and "excess" not in s["trades"][0]
    s = state_with_event()                                  # 매수일 아침 7시에 기록 → 유효
    P.update(s, *market(101), at(DAYS[101], 7))
    P.update(s, *market(102), at(DAYS[101]))
    assert s["trades"][0]["status"] == "보유"


def test_weak_reaction_and_small_company_are_dropped():
    s = state_with_event()
    P.update(s, *market(101, jump=0.99), at(DAYS[100]))
    assert not s["trades"] and "약함" in s["events"][0]["result"]
    s = state_with_event()
    ch, sh, d = market(101)
    sh["000010"] = 1e9
    P.update(s, ch, sh, d, at(DAYS[100]))
    assert not s["trades"] and "미달" in s["events"][0]["result"]


def test_halted_on_entry_day_is_excluded():
    s = state_with_event()
    P.update(s, *market(101), at(DAYS[100]))
    ch, sh, d = market(102)
    ch["000010"][DAYS[101]] = (0.0, 110.0, 0)
    P.update(s, ch, sh, d, at(DAYS[101]))
    assert s["trades"][0]["status"] == "제외"


def test_missing_price_keeps_last_value_then_closes(monkeypatch):
    monkeypatch.setattr(R, "HOLD", 10)
    s = state_with_event()
    P.update(s, *market(101), at(DAYS[100]))
    P.update(s, *market(105, after=0.5), at(DAYS[104]))
    before = s["trades"][0]["excess"]
    ch, sh, d = market(106)
    del ch["000010"]
    P.update(s, ch, sh, d, at(DAYS[105]))
    assert s["trades"][0]["status"] == "보유" and s["trades"][0]["excess"] == before
    ch, sh, d = market(115)
    del ch["000010"]
    P.update(s, ch, sh, d, at(DAYS[114]))
    assert s["trades"][0]["status"] == "종료" and s["trades"][0]["excess"] == before


def test_http_error_hides_key(monkeypatch):
    def boom(*a, **k):
        raise OSError("https://x?crtfc_key=SECRET")
    monkeypatch.setattr(P.urllib.request, "urlopen", boom)
    monkeypatch.setattr(P.time, "sleep", lambda s: None)
    with pytest.raises(RuntimeError) as e:
        P.dart("SECRET", "list")
    assert "SECRET" not in str(e.value) and e.value.__cause__ is None and e.value.__context__ is None


def test_payload_hides_nothing_needed_by_view():
    s = state_with_event()
    P.update(s, *market(101), at(DAYS[100]))
    out = P.payload(s, DAYS[:101], at(DAYS[100]))
    assert out["open"] == {"n": 0} and out["hits"] == 1 and out["waiting"] == [] and out["trades"][0]["status"] == "대기"
