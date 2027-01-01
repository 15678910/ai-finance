"""loan_balance_monitor.py — KOFIA '대차거래내역' 표 파싱·날짜 고르기·이력·저장 (가짜 FreeSIS 응답).

응답 모양은 2027-01-01에 실제 화면(주식 › 대차거래 › 대차거래내역)의 요청을 보고 옮겼다.
"""

import json
import os
import sys
from datetime import datetime, timezone, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

import loan_balance_monitor as LB

KST = timezone(timedelta(hours=9))
NOW = datetime(2027, 1, 1, 18, 30, tzinfo=KST)          # 금요일 · 휴장
HOLIDAYS = {"20270101", "20261225"}


def _row(code, name, balance, amount=10):
    return {"TMPV1": name, "TMPV2": code, "TMPV3": 0, "TMPV4": 0, "TMPV5": balance, "TMPV6": amount}


def _table(market, balance=1000, n=600):
    first = {"1": _row("005930", "삼성전자", balance, 13282224), "2": _row("0015G0", "그린광학", balance)}[market]
    return {"unit": "", "ds1": [first] + [_row(f"{int(market) * 100000 + i:06d}", f"종목{i}", 500) for i in range(n - 1)], "dsmHeader": []}


class FakeKofia:
    """휴장일·주말은 빈 표. 잔고는 날짜마다 1씩 커진다."""

    def __init__(self, override=None):
        self.calls, self.override = [], override or {}

    def __call__(self, day, market):
        self.calls.append((day, market))
        if (day, market) in self.override:
            v = self.override[(day, market)]
            if isinstance(v, Exception):
                raise v
            return v
        if day in HOLIDAYS or datetime.strptime(day, "%Y%m%d").weekday() >= 5:
            return {"unit": "", "ds1": [], "dsmHeader": []}
        return _table(market, balance=1000 + int(day[4:]))


@pytest.fixture
def run(tmp_path, monkeypatch):
    monkeypatch.setattr(LB, "OUTPUT_FILE", str(tmp_path / "loan_balance.json"))
    monkeypatch.setattr(LB, "STATE_DIR", str(tmp_path))

    def _run(fetch, now=NOW):
        rc = LB.main(now=now, fetch=fetch)
        p = tmp_path / "loan_balance.json"
        return rc, json.loads(p.read_text(encoding="utf-8")) if p.exists() else None
    return _run


def test_request_asks_for_the_per_stock_table_of_one_market():
    q = LB.request_body("20261230", "2")["dmSearch"]
    assert q["OBJ_NM"] == "STATSCU0100000130BO"
    assert q["tmpV45"] == "20261230" and q["tmpV74"] == "2,0,,1" and q["tmpV1"] == "D"
    assert q["tmpV41"] == "1"                            # 주 단위 — 바뀌면 잔고가 1,000배 틀린다


def test_parse_keeps_codes_with_letters():
    got = LB.parse_table({"ds1": [_row("005930", "삼성전자", 75424327, 13282224), _row("0030R0", "대신밸류리츠", 7), _row("", "합계", 9)]})
    assert got == {"005930": {"name": "삼성전자", "balance": 75424327, "amount": 13282224},
                   "0030R0": {"name": "대신밸류리츠", "balance": 7, "amount": 10}}


def test_parse_rejects_changed_columns():
    with pytest.raises(ValueError):
        LB.parse_table({"ds1": [{"TMPV1": "20261230", "TMPV2": "26352505", "TMPV3": 1}]})
    with pytest.raises(ValueError):
        LB.parse_table({"error": "x"})


def test_first_run_fills_history_and_dates_the_last_published_day(run):
    rc, out = run(FakeKofia())
    assert rc == 0 and out["asof"] == "2026-12-31"
    s = out["stocks"]["005930"]
    assert s["balance"] == 2231 and s["amount"] == 13282224 and s["market"] == "KOSPI"
    assert out["stocks"]["0015G0"]["market"] == "KOSDAQ"
    assert out["counts"]["stocks"] == 1200 and out["counts"]["history_days"] == LB.KEEP_DAYS
    # 5거래일 전 = 12-23 (12-25·주말 제외), 20거래일 전 = 12-02
    assert s["series"][-6] == 2223 and s["chg5_pct"] == round((2231 / 2223 - 1) * 100, 1)
    assert s["chg20_pct"] == round((2231 / 2202 - 1) * 100, 1) and len(s["series"]) == 20


def test_next_run_asks_only_for_new_and_recent_days(run):
    run(FakeKofia())
    later = FakeKofia({("20261231", "1"): _table("1", balance=7777)})
    rc, out = run(later, now=NOW + timedelta(days=3))     # 01-04 월요일
    assert rc == 0 and out["asof"] == "2027-01-04"
    assert out["stocks"]["005930"]["series"][-2] == 7777  # 협회가 고친 최근 값은 다시 받는다
    assert min(d for d, _ in later.calls) >= "20261229" and len(later.calls) <= 12


def test_day_with_one_market_missing_is_not_used(run):
    rc, out = run(FakeKofia({("20261231", "2"): {"ds1": []}}))
    assert rc == 0 and out["asof"] == "2026-12-30" and "0015G0" in out["stocks"]


def test_half_filled_table_is_not_used(run):
    _, out = run(FakeKofia({("20261231", "2"): _table("2", n=80)}))
    assert out["asof"] == "2026-12-30"


def test_table_of_zero_balances_is_not_used(run):
    zero = {"ds1": [_row(f"{i:06d}", "x", 0) for i in range(600)]}
    _, out = run(FakeKofia({("20261231", "1"): zero}))
    assert out["asof"] == "2026-12-30"


def test_error_keeps_old_files_and_reports_failure(run, tmp_path):
    run(FakeKofia())
    before = {f: (tmp_path / f).read_bytes() for f in ("loan_balance.json", "loan_balance_state.json")}
    rc, _ = run(FakeKofia({("20270104", "1"): OSError("HTTP Error 500")}), now=NOW + timedelta(days=3))
    assert rc == 1
    assert {f: (tmp_path / f).read_bytes() for f in before} == before


def test_stale_data_is_reported_as_failure(run):
    run(FakeKofia())
    empty = type("Empty", (), {"__call__": lambda self, d, m: {"ds1": []}})()
    rc, _ = run(empty, now=NOW + timedelta(days=5))
    assert rc == 0                                         # 연휴일 수 있다
    rc, _ = run(empty, now=NOW + timedelta(days=12))
    assert rc == 1


def test_nothing_published_writes_nothing(run):
    rc, out = run(lambda d, m: {"ds1": []})
    assert rc == 1 and out is None


def test_day_with_far_fewer_stocks_than_before_is_not_used(run):
    run(FakeKofia())
    rc, out = run(FakeKofia({("20270104", "2"): _table("2", n=510)}), now=NOW + timedelta(days=3))
    assert rc == 0 and out["asof"] == "2026-12-31"          # 1,200 → 1,110종목: 덜 채워진 표


def test_same_table_for_both_markets_is_an_error(run):
    rc, out = run(lambda d, m: _table("1"))                 # 시장 구분 값이 무시된 경우
    assert rc == 1 and out is None


def test_interrupted_write_keeps_the_old_output(run, tmp_path):
    run(FakeKofia())
    before = (tmp_path / "loan_balance.json").read_bytes()
    bad = _table("1")
    bad["ds1"][5]["TMPV1"] = "깨진\ud800이름"                # UTF-8로 쓸 수 없는 글자
    with pytest.raises(UnicodeEncodeError):
        run(FakeKofia({("20270104", "1"): bad}), now=NOW + timedelta(days=3))
    assert (tmp_path / "loan_balance.json").read_bytes() == before


def test_cut_response_is_retried(monkeypatch):
    import http.client
    import io
    answers = [http.client.IncompleteRead(b""), io.BytesIO(b'{"ds1": []}')]

    def urlopen(req, timeout):
        a = answers.pop(0)
        if isinstance(a, Exception):
            raise a
        return a
    monkeypatch.setattr(LB.urllib.request, "urlopen", urlopen)
    monkeypatch.setattr(LB.time, "sleep", lambda s: None)
    assert LB.fetch_table("20261230", "1") == {"ds1": []}
