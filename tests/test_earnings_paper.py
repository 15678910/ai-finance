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
    ch, sh, d = market(116)
    del ch["000010"]
    P.update(s, ch, sh, d, at(DAYS[115]))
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


# ── 일시 장애가 기록을 지우거나 바꾸지 않는지 ──────────────────────────
def test_waiting_and_unfinished_trades_end_when_price_never_comes(monkeypatch):
    monkeypatch.setattr(R, "HOLD", 10)
    s = state_with_event()
    P.update(s, *market(101), at(DAYS[100]))
    for n, want in ((104, "대기"), (110, "제외")):
        ch, sh, d = market(n)
        del ch["000010"]
        P.update(s, ch, sh, d, at(DAYS[n - 1]))
        assert s["trades"][0]["status"] == want


def test_one_empty_answer_on_the_last_day_does_not_close(monkeypatch):
    monkeypatch.setattr(R, "HOLD", 10)
    s = state_with_event()
    P.update(s, *market(101), at(DAYS[100]))
    P.update(s, *market(105), at(DAYS[104]))
    ch, sh, d = market(111)
    del ch["000010"]
    P.update(s, ch, sh, d, at(DAYS[110]))
    assert s["trades"][0]["status"] == "보유"
    P.update(s, *market(112, after=2), at(DAYS[111]))
    assert s["trades"][0]["status"] == "종료" and s["trades"][0]["ret"] == pytest.approx(1.0)


def test_event_without_price_does_not_wait_forever():
    s = state_with_event()
    ch, sh, d = market(112)
    del ch["000010"]
    P.update(s, ch, sh, d, at(DAYS[111]))
    assert "시세" in s["events"][0]["result"] and not s["trades"]


def test_half_market_list_is_refused(monkeypatch):
    rows = {"KOSPI": 900, "KOSDAQ": 100}
    monkeypatch.setattr(P, "_fetch_market", lambda m, n: [{"code": f"{i:05d}0", "name": "x", "mv_eok": 6000} for i in range(rows[m])])
    with pytest.raises(RuntimeError, match="KOSDAQ"):
        P.fetch_caps()
    rows["KOSDAQ"] = 1700
    assert P.fetch_caps()["000000"] == 6000e8


class Run:
    """run() 을 네트워크 없이 돌린다"""
    def __init__(self, mp, tmp):
        self.state, self.rows, self.read, self.listing, self.seen_scan = {**blank(), "history": [[f"{DAYS[90]}", f"h{i}", 2026, 3, i / 1e6] for i in range(300)]}, [], {}, None, []
        self.state["scanned"] = DAYS[99]
        self.n = 100
        mp.setattr(P, "DOCS", str(tmp))
        mp.setattr(P, "_key", lambda: "k")
        mp.setattr(P, "load_state", lambda *a: self.state)
        mp.setattr(P, "save_state", lambda n, s, d: bool(self.__setattr__("state", copy.deepcopy(s))) or True)
        mp.setattr(P, "fetch_caps", lambda: {c: 1e12 for c in self.market()[0]})
        mp.setattr(P.time, "sleep", lambda s: None)
        mp.setattr(P, "fetch_chart", lambda c, a, b: dict(self.market()[0].get(c) or self.market()[0]["001000"]))
        mp.setattr(P, "dart_list", self.list)
        mp.setattr(P, "read_filing", self.reader)

    def market(self):
        return market(self.n)

    def list(self, key, kind, a, b):
        if self.listing:
            raise self.listing
        return [r for r in self.rows if kind == "I" and a <= r["rcept_dt"] <= b]

    def reader(self, key, row):
        v = self.read.get(row["rcept_no"])
        if isinstance(v, Exception):
            raise v
        return v or (2026, 4, 9e11, 0.0)

    def go(self, n):
        self.n = n
        P.run(at(DAYS[n - 1]))


@pytest.fixture
def runner(monkeypatch, tmp_path):
    return Run(monkeypatch, tmp_path)


def row_at(k, **kw):
    return filing(rcept_dt=DAYS[k].replace("-", ""), **kw)


@pytest.mark.parametrize("err", [RuntimeError("DART 재무 오류 900"), P.NotReady("공시 원문이 아직 없음")])
def test_failed_filing_is_read_again_even_after_the_scan_window(runner, err):
    runner.rows, runner.read = [row_at(99, rcept_no="7")], {"7": err}
    runner.state["history"] = [[DAYS[90], f"h{i}", 2026, 3, i / 1e6] for i in range(300)]
    runner.go(100)
    assert "7" in runner.state["retry"] and not runner.state["events"] and runner.state["scanned"] == DAYS[99]
    runner.rows = []                          # 목록 창을 벗어나도
    runner.go(101)
    assert "7" in runner.state["retry"]
    runner.read = {"7": quarter_of(DAYS[99])}
    runner.go(102)
    assert runner.state["events"][0]["rcept_no"] == "7" and not runner.state["retry"] and "7" in runner.state["seen"]


def quarter_of(day):
    """그 날짜 직전에 끝난 분기"""
    y, m = int(day[:4]), int(day[5:7])
    q = (m - 1) // 3
    return (y, q, 9e11, 0.0) if q else (y - 1, 4, 9e11, 0.0)


def test_listing_failure_still_updates_open_trades(runner):
    runner.state["events"] = state_with_event()["events"]
    runner.go(101)
    assert runner.state["trades"][0]["status"] == "대기"
    runner.listing = RuntimeError("DART 목록 오류 800")
    with pytest.raises(RuntimeError, match="800"):
        runner.go(102)
    assert runner.state["trades"][0]["status"] == "보유" and runner.state["scanned"] == DAYS[100]


def test_many_failures_turn_the_run_red_after_saving(runner):
    runner.rows = [row_at(99, rcept_no=str(i), stock_code="000010") for i in range(3)]
    runner.read = {str(i): RuntimeError("x") for i in range(3)}
    with pytest.raises(RuntimeError, match="3건"):
        runner.go(100)
    assert len(runner.state["retry"]) == 3


@pytest.mark.parametrize("has_cfs", [True, False])
def test_separate_figures_only_when_there_is_no_consolidated(monkeypatch, has_cfs):
    monkeypatch.setattr(P, "filing_html", lambda *a: "")
    monkeypatch.setattr(R, "parse_filing", lambda h: {"kind": "q", "con": False, "end": "2026-09-30", "cur": 2.0, "prev": 1.0})
    monkeypatch.setattr(P, "accounts", lambda *a: {("000010", "CFS" if has_cfs else "OFS"): (1.0, 3.0)})
    row = filing(corp_code="c")
    if has_cfs:
        with pytest.raises(ValueError, match="별도"):
            P.read_filing("k", row)
    else:
        assert P.read_filing("k", row) == (2026, 3, 2.0, 1.0)


def test_report_not_loaded_yet_is_read_later(monkeypatch):
    row = filing(corp_code="c", report_nm="분기보고서 (2026.09)")
    monkeypatch.setattr(P, "accounts", lambda k, c, y, m: {} if y == 2026 else {("000010", "CFS"): (1.0, 3.0)})
    with pytest.raises(P.NotReady):
        P.read_filing("k", row)
    monkeypatch.setattr(P, "accounts", lambda k, c, y, m: {} if y == 2025 else {("000010", "CFS"): (1.0, 3.0)})
    with pytest.raises(ValueError):
        P.read_filing("k", row)


def test_non_json_answer_is_a_runtime_error(monkeypatch):
    monkeypatch.setattr(P, "_http", lambda u: b"<html>")
    monkeypatch.setattr(P.time, "sleep", lambda s: None)
    with pytest.raises(RuntimeError, match="list"):
        P.dart("secret", "list")


def test_one_broken_chart_does_not_stop_the_run(runner, monkeypatch):
    real = P.fetch_chart

    def chart(c, a, b):
        if c == "001200":
            raise RuntimeError("요청 실패")
        return real(c, a, b)
    monkeypatch.setattr(P, "fetch_chart", chart)
    runner.go(100)
    assert runner.state["scanned"] == DAYS[99]


def test_late_entry_bar_waits():
    s = state_with_event()
    P.update(s, *market(101), at(DAYS[100]))
    ch, sh, d = market(102)
    del ch["000010"][DAYS[101]]
    P.update(s, ch, sh, d, at(DAYS[101]))
    assert s["trades"][0]["status"] == "대기"
    P.update(s, *market(103), at(DAYS[102]))
    assert s["trades"][0]["status"] == "보유" and s["trades"][0]["entry_day"] == DAYS[101]


def test_unknown_market_cap_is_tried_again(runner):
    runner.rows = [row_at(99, rcept_no="5", stock_code="h1")]
    runner.go(100)
    assert "5" in runner.state["retry"] and "5" not in runner.state["seen"]
