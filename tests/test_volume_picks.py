"""저녁 확정 수집기 — volume_picks.py (가짜 KRX로 검증)"""
import json
from datetime import date, datetime, timedelta, timezone

import pytest

pd = pytest.importorskip("pandas")
import volume_picks as VP  # noqa: E402

KST = timezone(timedelta(hours=9))


def weekdays(n, end):
    out, d = [], end
    while len(out) < n:
        if d.weekday() < 5:
            out.append(d.isoformat())
        d -= timedelta(days=1)
    return out[::-1]


DAYS = weekdays(60, date(2026, 12, 29))
TODAY = datetime(2026, 12, 30, 18, 30, tzinfo=KST)


def chart(n=60):
    return {"d": DAYS[-n:], "o": [100] * n, "h": [101] * n, "l": [99] * n, "c": [100] * n, "v": [1000] * n, "cpre": [100] * 100}


class FakeKrx:
    """AAA… 종목 봉과 수급. bars[날짜][코드] = (시,고,저,종,량,등락률)"""
    def __init__(self, bars, flows):
        self.bars, self.flows, self.flow_calls = bars, flows, []
        self.no_kosdaq = self.no_kosdaq_flow = False

    def get_market_ohlcv_by_ticker(self, d, market):
        rows = self.bars.get(d, {})
        if market == "KOSDAQ" and rows:
            rows = {} if self.no_kosdaq else {"900001": FLAT if any(r[4] for r in rows.values()) else (0, 0, 0, 100, 0, 0.0)}
        return pd.DataFrame.from_dict(rows, orient="index", columns=["시가", "고가", "저가", "종가", "거래량", "등락률"])

    def get_market_net_purchases_of_equities(self, a, b, market, investor):
        self.flow_calls.append(a)
        rows = self.flows.get(a, {}).get(investor, {})
        if market == "KOSDAQ" and rows:
            rows = {} if self.no_kosdaq_flow else {"900001": 1}
        return pd.DataFrame.from_dict({k: [v] for k, v in rows.items()}, orient="index", columns=["순매수거래대금"])


FLAT = (100, 101, 99, 100, 1000, 0.0)
UP = (100, 106, 99.5, 105, 2500, 5.0)


@pytest.fixture
def env(tmp_path, monkeypatch):
    monkeypatch.setattr(VP, "DOCS", str(tmp_path))
    monkeypatch.setattr(VP, "MIN_FLOW_ROWS", 1)
    monkeypatch.setattr(VP, "load_sectors", lambda now: {"names": ["반도체"], "map": {"000001": [0]}})
    codes = ["000001", "000002", "000003", "0030R0"]
    (tmp_path / "stock_charts.json").write_text(json.dumps({c: chart() for c in codes + ["000009"]}), encoding="utf-8")
    (tmp_path / "market_breadth.json").write_text(json.dumps({"stocks": [
        {"code": c, "name": "종목" + c, "market": "KOSPI", "mcap_b": 1.0} for c in codes]
        + [{"code": "000009", "name": "소형", "market": "KOSPI", "mcap_b": 0.4}]}), encoding="utf-8")
    return tmp_path


def out(p, name="volume_picks.json"):
    return json.loads((p / name).read_text(encoding="utf-8"))


def good_flow():
    return {"외국인": {"000001": 500, "000002": -500, "0030R0": 0}, "기관합계": {"000001": 300, "000002": -300}, "개인": {"000001": -800, "000002": 800}}


def krx(bar=UP, flow=None):
    b = {c: bar for c in ("000001", "000002", "0030R0", "000009")}
    b["000003"] = FLAT
    return FakeKrx({"20261230": b}, {"20261230": good_flow() if flow is None else flow})


def test_flow_decides_confirmed_waiting_and_avoid(env):
    assert VP.run(krx(), TODAY) == 0
    d = out(env)
    assert d["as_of"] == "2026-12-30"
    assert [x["code"] for x in d["confirmed"]] == ["000001"]
    assert d["confirmed"][0]["both"] is True and d["confirmed"][0]["sectors"] == [0]
    assert [x["code"] for x in d["avoid"]] == ["000002"] and "개인만" in d["avoid"][0]["avoid"][0]
    assert [x["code"] for x in d["waiting"]] == ["0030R0"]


def test_base_covers_large_caps_and_includes_today(env):
    VP.run(krx(), TODAY)
    b = out(env)["base"]
    assert b["as_of"] == "2026-12-30" and "000009" not in b["stocks"]
    assert b["stocks"]["000001"]["c1"] == 105 and b["stocks"]["000001"]["v1"] == 2500


def test_missing_flow_keeps_old_file(env):
    (env / "volume_picks.json").write_text('{"old":1}', encoding="utf-8")
    assert VP.run(krx(flow={}), TODAY) == 1
    assert out(env) == {"old": 1}
    assert not (env / "volume_picks_state.json").exists()


def test_holiday_zero_table_is_skipped(env):
    k = krx()
    k.bars["20261231"] = {c: (0, 0, 0, 105, 0, 0.0) for c in ("000001", "000002", "000003", "0030R0")}
    assert VP.run(k, datetime(2026, 12, 31, 18, 30, tzinfo=KST)) == 0
    assert out(env)["as_of"] == "2026-12-30" and "20261231" not in k.flow_calls


def test_today_is_not_used_before_the_close(env):
    k = krx()
    VP.run(k, datetime(2026, 12, 30, 11, 0, tzinfo=KST))
    assert "20261230" not in k.flow_calls


def test_split_day_is_skipped(env):
    k = krx()
    k.bars["20261230"]["000001"] = (20, 21.2, 19.9, 21, 12500, 5.0)      # 5대1 분할: 전일 종가 100 → 기준가 20
    VP.run(k, TODAY)
    d = out(env)
    assert "000001" not in [x["code"] for x in d["confirmed"] + d["avoid"]]
    assert "000001" not in d["base"]["stocks"]


def test_rerun_does_not_duplicate_the_record(env):
    VP.run(krx(), TODAY)
    VP.run(krx(), TODAY)
    d = out(env)
    assert len(d["history"]) == 1 and len(d["confirmed"]) == 1


def test_returns_are_filled_after_five_days_against_the_market(env):
    VP.run(krx(), TODAY)
    k, later = krx(), ["20261231", "20270104", "20270105", "20270106", "20270107"]
    for n, d in enumerate(later):
        k.bars[d] = {"000001": (115, 116, 114, 115.5, 1000, 10.0 if n == 0 else 0.0),
                     "000002": (105, 106, 104, 105, 1000, 0.0), "000003": FLAT, "0030R0": (105, 106, 104, 105, 1000, 0.0)}
        k.flows[d] = good_flow()
    assert VP.run(k, datetime(2027, 1, 7, 18, 30, tzinfo=KST)) == 0
    h = [x for x in out(env)["history"] if x["date"] == "2026-12-30"][0]
    assert h["r5"] == 10.0 and h["x5"] == 10.0 and h.get("r10") is None
    assert out(env)["stats"]["d5"] == {"n": 1, "median": 10.0, "excess": 10.0, "win": 100}


def test_sector_map_builds_from_themes_and_keeps_old_on_failure(tmp_path, monkeypatch):
    import sector_map as S
    path = tmp_path / "sector_map.json"
    def fetch(url):
        return {"stocks": [{"itemCode": "000660"}, {"itemCode": "<b>"}]} if "page=1&" in url else {"stocks": []}
    m = S.load(str(path), TODAY, fetch)
    assert m["names"] == S.NAMES and m["map"] == {"000660": list(range(8))}
    def boom(url):
        raise OSError("down")
    assert S.load(str(path), TODAY + timedelta(days=30), boom)["map"] == m["map"]


def test_empty_price_table_on_a_trading_day_is_a_failure_not_a_holiday(env):
    k = krx()
    k.flows["20261229"] = good_flow()          # 전날은 정상이라 휴장일로 넘기면 전날 기준으로 성공해 버린다
    del k.bars["20261230"]
    assert VP.run(k, TODAY) == 1
    assert not (env / "volume_picks.json").exists()


def test_one_market_without_prices_is_a_failure(env):
    k = krx()
    k.no_kosdaq = True
    assert VP.run(k, TODAY) == 1


def test_empty_price_table_on_a_known_holiday_is_fine(env):
    assert VP.run(krx(), datetime(2027, 1, 1, 18, 30, tzinfo=KST)) == 0        # 12-31 폐장일·1-1 모두 빈 표
    assert out(env)["as_of"] == "2026-12-30"


def test_one_market_without_flow_is_a_failure(env):
    k = krx()
    k.no_kosdaq_flow = True
    assert VP.run(k, TODAY) == 1
    assert not (env / "volume_picks.json").exists()


def test_day_with_missing_flow_is_retried_after_a_later_day_succeeds(env):
    k = krx()
    k.bars["20261229"] = {c: FLAT for c in ("000001", "000002", "000003", "0030R0")}
    k.flows["20261229"] = good_flow()
    assert VP.run(k, datetime(2026, 12, 29, 18, 30, tzinfo=KST)) == 0
    k.bars["20270104"] = {c: (105, 106, 104, 105, 1000, 0.0) for c in ("000001", "000002", "0030R0")} | {"000003": FLAT}
    k.flows["20270104"] = good_flow()
    missing = k.flows.pop("20261230")
    later = datetime(2027, 1, 4, 18, 30, tzinfo=KST)
    assert VP.run(k, later) == 1                                                # 빠진 날이 있으면 알린다
    assert out(env)["as_of"] == "2027-01-04" and out(env, "volume_picks_state.json")["last_date"] == "2026-12-29"
    k.flows["20261230"] = missing
    assert VP.run(k, later) == 0
    assert [h["date"] for h in out(env)["history"]] == ["2026-12-30"]


def test_backfilled_records_are_counted_apart(env):
    rec = {"code": "000001", "name": "가", "both": True, "r5": 3.0, "x5": 2.0}
    s = VP.summarize([{**rec, "seeded": True}, {**rec, "seeded": False, "r5": -1.0, "x5": -2.0}])
    assert s["d5"]["n"] == 1 and s["d5"]["median"] == -1.0
    assert s["seeded"]["d5"]["n"] == 1 and s["seeded"]["d5"]["median"] == 3.0


def test_partial_bar_for_today_is_replaced(env):
    charts = json.loads((env / "stock_charts.json").read_text(encoding="utf-8"))
    for key, val in zip("dohlcv", ("2026-12-30", 100, 101, 99, 100, 10)):
        charts["000001"][key].append(val)
    (env / "stock_charts.json").write_text(json.dumps(charts), encoding="utf-8")
    assert VP.run(krx(), TODAY) == 0
    assert [x["code"] for x in out(env)["confirmed"]] == ["000001"]
    assert out(env)["base"]["stocks"]["000001"]["v1"] == 2500
