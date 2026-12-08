"""nbim_kr_holdings.py — 스냅샷 선택·국내 행 추출·전년 대비·DART 증분 (가짜 응답)."""

import os
import sys
from datetime import datetime, timezone, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

NB = pytest.importorskip("nbim_kr_holdings")
KST = timezone(timedelta(hours=9))


def _row(rid, code, name, usd, own, cc="KR"):
    return {"id": rid, "cc": cc, "n": name, "a": {"e": usd, "n": usd * 10}, "o": own,
            "eq": {"vid": code, "v": own, "s": "Technology"}}


def _snap(rows, filler=NB.MIN_KR_ROWS):
    pad = [_row(f"pad{i}", f"9{i:05d}", f"Pad {i}", 1, 0.01) for i in range(filler)]
    return {"data": rows + pad + [_row("us1", "AAPL", "Apple", 9e9, 1.2, cc="US"),
                                  {"id": "kfi", "cc": "KR", "n": "KR bond", "fi": {}}]}


INIT = {"data": {"details": [
    {"label": "2025", "date": "2025-12-31T00:00:00+01:00", "fileName": "2025-12-31.json"},
    {"label": "H1 2026", "date": "2026-06-30T00:00:00+02:00", "fileName": "2026-06-30.json"},
    {"label": "H1 2025", "date": "2025-06-30T00:00:00+02:00", "fileName": "2025-06-30.json"},
    {"label": "bad", "fileName": "../../etc/passwd"},
]}}


def test_parse_and_pick_snapshots():
    snaps = NB.parse_snapshots(INIT)
    assert [s["date"] for s in snaps] == ["2026-06-30", "2025-12-31", "2025-06-30"]   # 잘못된 파일명 제외
    cur, prev, yoy = NB.pick_snapshots(snaps)
    assert (cur["date"], prev["date"], yoy["date"]) == ("2026-06-30", "2025-12-31", "2025-06-30")


def test_parse_snapshots_schema_error():
    with pytest.raises(NB.SchemaError):
        NB.parse_snapshots({"data": {}})


def test_parse_kr_rows_filters_and_validates():
    rows = NB.parse_kr_rows(_snap([_row("a1", "005930", "Samsung", 100, 1.88), _row("a2", "", "NoCode", 5, 0.1),
                                   _row("BAD ID", "000660", "x", 1, 1)]))
    assert rows["a1"]["code"] == "005930" and rows["a2"]["code"] is None
    assert "us1" not in rows and "kfi" not in rows and "BAD ID" not in rows


def test_parse_kr_rows_too_few_is_schema_error():
    with pytest.raises(NB.SchemaError):
        NB.parse_kr_rows(_snap([_row("a1", "005930", "S", 1, 1)], filler=3))


def test_build_holdings_yoy_status_and_code_fill():
    yoy = NB.parse_kr_rows(_snap([_row("a1", "005930", "Samsung", 100, 1.50), _row("a2", "000660", "Hynix", 50, 1.40),
                                  _row("a3", "035420", "Naver", 30, 2.0), _row("a4", "111111", "Gone", 20, 0.5)]))
    cur = NB.parse_kr_rows(_snap([_row("a1", "005930", "Samsung", 150, 1.88), _row("a2", "000660", "Hynix", 40, 1.42),
                                  _row("a3", "", "Naver", 20, 1.0), _row("a5", "222222", "New", 10, 0.3)]))
    h, exited = NB.build_holdings(cur, None, yoy)
    by = {x["id"]: x for x in h}
    assert by["a1"]["status"] == "up" and by["a1"]["yoy_own_pp"] == 0.38 and by["a1"]["yoy_value_pct"] == 50.0
    assert by["a2"]["status"] == "flat"              # +0.02%p < 0.05
    assert by["a3"]["status"] == "down" and by["a3"]["code"] == "035420"   # 빈 코드는 전년 스냅샷에서 채움
    assert by["a5"]["status"] == "new"
    assert [e["id"] for e in exited] == ["a4"]
    assert h[0]["id"] == "a1"                        # 평가액 내림차순


def test_collect_nbim_caches_snapshots():
    calls = []
    payloads = {"init.json": INIT, "2026-06-30.json": _snap([_row("a1", "005930", "S", 1, 1)]),
                "2025-12-31.json": _snap([]), "2025-06-30.json": _snap([])}

    def get(url, timeout=60):
        calls.append(url)
        return payloads[url.rsplit("/", 1)[1]]
    state = {"nbim_rows": {"2023-12-31": {}}}
    NB.collect_nbim(state, get=get, log=lambda *a: None)
    assert len(calls) == 4 and set(state["nbim_rows"]) == {"2026-06-30", "2025-12-31", "2025-06-30"}
    calls.clear()
    NB.collect_nbim(state, get=get, log=lambda *a: None)
    assert calls == [NB.NBIM + "/init.json"]          # 캐시 적중 — 큰 파일은 다시 받지 않는다


def test_dart_windows():
    w = NB.dart_windows("20260101", "20260415", days=90)
    assert w[0] == ("20260101", "20260331") and w[-1] == ("20260401", "20260415")


def _dart_get(list_pages, major):
    def get(url, timeout=30):
        if "/list.json" in url:
            page = int(url.split("page_no=")[1].split("&")[0])
            return list_pages.get(page, {"status": "013"})
        return major
    return get


LIST_P1 = {"status": "000", "total_page": 1, "list": [
    {"corp_code": "00113410", "corp_name": "CJ대한통운", "stock_code": "000120", "flr_nm": "NorgesBank"},
    {"corp_code": "00000001", "corp_name": "기타", "stock_code": "123456", "flr_nm": "국민연금공단"},
    {"corp_code": "<script>", "corp_name": "x", "stock_code": "1", "flr_nm": "Norges Bank"}]}
MAJOR = {"status": "000", "list": [
    {"rcept_no": "20260507000123", "rcept_dt": "2026-05-07", "repror": "NorgesBank", "stkrt": "6.16", "stkrt_irds": "1.11",
     "stkqy": "1,405,000", "report_resn": "장내매수"},
    {"rcept_no": "20260115000456", "rcept_dt": "2026-01-15", "repror": "NorgesBank", "stkrt": "5.05", "stkrt_irds": "5.05",
     "stkqy": "1,150,000", "report_resn": "신규"},
    {"rcept_no": "javascript:1", "rcept_dt": "2026-05-08", "repror": "NorgesBank", "stkrt": "9"},
    {"rcept_no": "20260101000001", "rcept_dt": "2026-01-01", "repror": "BlackRock", "stkrt": "7"}]}


def test_collect_dart_and_build():
    state = {"dart_last_de": "20261130"}
    saved = []
    NB.collect_dart(state, "k", "20261208", get=_dart_get({1: LIST_P1}, MAJOR), log=lambda *a: None,
                    save=lambda st: saved.append(st["dart_last_de"]), sleep=lambda s: None)
    assert state["dart_last_de"] == "20261208" and saved
    assert set(state["dart_events"]) == {"20260507000123", "20260115000456"}   # 잘못된 rcept_no·다른 보고자 제외
    latest, recent = NB.build_dart(state)
    assert len(latest) == 1 and latest[0]["stkrt"] == 6.16 and latest[0]["code"] == "000120"
    assert [r["rcept_no"] for r in recent] == ["20260507000123", "20260115000456"]


def test_collect_dart_list_failure_keeps_last_de():
    state = {"dart_last_de": "20261130"}
    NB.collect_dart(state, "k", "20261208", get=_dart_get({1: {"status": "020"}}, MAJOR), log=lambda *a: None,
                    sleep=lambda s: None)
    assert state["dart_last_de"] == "20261130" and not state.get("dart_events")


def test_collect_dart_budget_defers_windows():
    state = {}
    t = iter(range(0, 10_000, 100))
    deferred = NB.collect_dart(state, "k", "20261208", get=_dart_get({1: {"status": "013"}}, MAJOR),
                               log=lambda *a: None, sleep=lambda s: None, clock=lambda: next(t), budget_s=250)
    assert deferred > 0 and state["dart_last_de"] < "20261208"


def test_build_output_shape():
    cache = {"2026-06-30": NB.parse_kr_rows(_snap([_row("a1", "005930", "S", 100, 5.5)])),
             "2025-06-30": NB.parse_kr_rows(_snap([]))}
    cur = {"date": "2026-06-30", "label": "H1 2026"}
    yoy = {"date": "2025-06-30", "label": "H1 2025"}
    out = NB.build_output(cur, None, yoy, cache, {}, datetime(2026, 12, 8, 19, tzinfo=KST))
    assert out["summary"]["new"] == 1 and out["summary"]["pct5"] == 1
    assert out["yoy_snapshot"]["label"] == "H1 2025" and out["prev_snapshot"] is None


def test_nan_and_infinity_rejected():
    assert NB._num(float("nan")) is None and NB._num(float("inf")) is None and NB._num(1.5) == 1.5
    assert NB._float("NaN") is None and NB._float("1,234.5") == 1234.5
    with pytest.raises(NB.SchemaError):
        NB._reject_const("NaN")


def test_trailing_newline_not_accepted():
    snaps = NB.parse_snapshots({"data": {"details": [{"fileName": "2026-06-30.json\n"}, {"fileName": "2025-12-31.json"}]}})
    assert [s["file"] for s in snaps] == ["2025-12-31.json"]
    rows = NB.parse_kr_rows(_snap([_row("a1", "005930\n", "S", 1, 1)]))
    assert rows["a1"]["code"] is None


def test_majorstock_failure_keeps_last_de():
    state = {"dart_last_de": "20261130"}
    NB.collect_dart(state, "k", "20261208", get=_dart_get({1: LIST_P1}, {"status": "020"}), log=lambda *a: None,
                    sleep=lambda s: None)
    assert state["dart_last_de"] == "20261130" and state["dart_deferred"] == 1


def test_list_page_cap():
    endless = {"status": "000", "total_page": 10_000, "list": []}
    assert NB.dart_list_norges("k", "20260101", "20260331", get=lambda u, timeout=30: endless) is None


CORPS = [("005930", "삼성전자", "SAMSUNG ELECTRONICS CO.,LTD"), ("000660", "SK하이닉스", "SK hynix Inc."),
         ("123450", "로보티즈", "ROBOTIS CO.,LTD."), ("111110", "가나", "Twin Co., Ltd"), ("111120", "다라", "TWIN Corp")]


def test_norm_eng():
    assert NB.norm_eng("Robotis Co Ltd") == NB.norm_eng("ROBOTIS CO.,LTD.") == "robotis"
    assert NB.norm_eng("YooSung T&S Co Ltd") == "yoosungtands"


def test_ensure_kr_names_codes_and_eng_match():
    cache = {"d": NB.parse_kr_rows(_snap([_row("a1", "005930", "Samsung", 1, 1), _row("a2", "000660", "Hynix", 1, 1),
                                          _row("a3", "", "Robotis Co Ltd", 1, 1), _row("a4", "", "Twin Co Ltd", 1, 1),
                                          _row("a5", "", "Nowhere Inc", 1, 1)]))}
    calls = []

    def corp_list(key):
        calls.append(key)
        return CORPS
    rs = {"kr_names": {"005930": "삼성전자"}}
    assert NB.ensure_kr_names(rs, cache, "k", corp_list=corp_list, log=lambda *a: None)
    assert rs["kr_names"]["000660"] == "SK하이닉스" and rs["kr_names"]["900000"] == ""   # 패딩 코드 — 못 찾음 표시
    assert rs["eng_codes"]["robotis"] == "123450" and rs["kr_names"]["123450"] == "로보티즈"
    assert rs["eng_codes"]["twin"] == "" and rs["eng_codes"]["nowhere"] == ""          # 동명 2개·없음 → 잇지 않음
    assert not NB.ensure_kr_names(rs, cache, "k", corp_list=corp_list)                  # 두 번째는 호출 없음
    assert len(calls) == 1
    h, _ = NB.build_holdings(cache["d"], None, None, rs["kr_names"], rs["eng_codes"])
    by = {x["id"]: x for x in h}
    assert by["a3"]["code"] == "123450" and by["a3"]["name_kr"] == "로보티즈"
    assert by["a4"]["code"] is None and by["a4"]["name_kr"] is None


def test_ensure_kr_names_failure_and_no_key():
    cache = {"d": NB.parse_kr_rows(_snap([_row("a1", "005930", "S", 1, 1)]))}
    rs = {}
    assert not NB.ensure_kr_names(rs, cache, None, corp_list=lambda k: CORPS)

    def boom(k):
        raise OSError("net")
    assert not NB.ensure_kr_names(rs, cache, "k", corp_list=boom, log=lambda *a: None)
    assert rs["kr_names"] == {}


def test_build_holdings_name_kr():
    cur = NB.parse_kr_rows(_snap([_row("a1", "005930", "Samsung", 1, 1)]))
    yoy = NB.parse_kr_rows(_snap([_row("a1", "005930", "Samsung", 1, 1), _row("a9", "035420", "Naver", 1, 1)]))
    h, ex = NB.build_holdings(cur, None, yoy, {"005930": "삼성전자", "035420": "NAVER", "900001": ""})
    by = {x["id"]: x for x in h}
    assert by["a1"]["name_kr"] == "삼성전자" and by["pad1"]["name_kr"] is None
    assert ex[0]["name_kr"] == "NAVER"
