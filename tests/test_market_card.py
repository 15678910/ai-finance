"""'오늘의 시장 상황' 카드(docs/market_card.js)의 판정 규칙과 화면 연결"""
import copy
import json
import pathlib
import shutil
import subprocess

import pytest

ROOT = pathlib.Path(__file__).resolve().parent.parent
NOW = "2027-01-01T23:00:00+09:00"
BASE = {
    "breadth": {"as_of": "2026-12-30", "breadth": {"n": 795, "pct_above_50": 71.5, "pct_above_200": 32.0},
                "index": {"KOSPI": {"close": 5177.8, "drawdown_from_high_pct": -43.19, "above_50dma": False, "above_200dma": False, "date": "2026-12-30"}}},
    "flow": {"markets": {"kospi": {"rows": [{"date": "2026-12-30", "foreign": -1}] * 20, "summary_5d": {"foreign": -493360}, "summary_20d": {"foreign": -12648863}}}},
    "credit": {"results": [{"id": "BAMLH0A0HYM2", "latest_value": 3.56, "latest_date": "2026-12-30", "median_1y": 2.85, "max_1y": 3.91},
                           {"id": "DGS10", "latest_value": 5.06, "latest_date": "2026-12-30"}]},
    "trade": {"period": "2026-11", "summary": {"total_export_bn": 461.18, "yoy_pct": 221.3, "headline_label": "반도체 수출 (HS 8541+8542)"}},
    "world": {"generated_at": "2027-01-01 22:35:53 KST", "all_markets": [{"ticker": "^SOX", "current": 9339.92, "high_52w": 14655.29}]},
}


def call(fn, src=None, now=NOW):
    exe = shutil.which("node")
    if not exe:
        pytest.skip("node 없음")
    js = "const m=require(process.argv[1]),i=JSON.parse(require('fs').readFileSync(0,'utf8'));process.stdout.write(JSON.stringify(m[process.argv[2]](i.s,new Date(i.now))))"
    r = subprocess.run([exe, "-e", js, str(ROOT / "docs/market_card.js"), fn], input=json.dumps({"s": BASE if src is None else src, "now": now}),
                       capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def edit(**paths):
    d = copy.deepcopy(BASE)
    for path, v in paths.items():
        *keys, last = path.split("__")
        o = d
        for k in keys:
            o = o[int(k)] if k.isdigit() else o[k]
        o[last] = v
    return d


def states(src=None, **kw):
    return {r["key"]: r["state"] for r in call("judge", src, **kw)["rows"]}


def test_values_of_2026_12_30():
    d = call("judge")
    assert states() == {"breadth": "mid", "trend": "bad", "foreign": "bad", "credit": "mid", "chip": "mid"}
    assert d["title"] == "장기 약세 속 단기 반등"
    assert (d["good"], d["mid"], d["bad"]) == (0, 3, 2)


@pytest.mark.parametrize("p50,p200,state,title", [
    (60, 55, "good", "상승이 넓게 퍼진 시장"), (50, 50, "good", "상승이 넓게 퍼진 시장"), (49.9, 50, "mid", "장기 강세 속 단기 조정"),
    (49.9, 49.9, "bad", "약한 종목이 더 많은 시장")])
def test_breadth_decides_the_headline(p50, p200, state, title):
    d = call("judge", edit(breadth__breadth={"n": 795, "pct_above_50": p50, "pct_above_200": p200}))
    assert d["rows"][0]["state"] == state and d["title"] == title


@pytest.mark.parametrize("a50,a200,state", [(True, True, "good"), (True, False, "mid"), (False, True, "mid"), (False, False, "bad"), (None, False, "none")])
def test_trend(a50, a200, state):
    s = edit(breadth__index__KOSPI__above_50dma=a50, breadth__index__KOSPI__above_200dma=a200)
    assert states(s)["trend"] == state


@pytest.mark.parametrize("d5,d20,state", [(-1, 1, "good"), (1, -1, "mid"), (0, -1, "bad"), (-1, -1, "bad"), (None, -1, "none")])
def test_foreign(d5, d20, state):
    assert states(edit(flow__markets__kospi__summary_5d={"foreign": d5}, flow__markets__kospi__summary_20d={"foreign": d20}))["foreign"] == state


@pytest.mark.parametrize("v,state", [(2.85, "good"), (2.86, "mid"), (3.91, "bad"), (4.2, "bad")])
def test_credit(v, state):
    assert states(edit(credit__results__0__latest_value=v))["credit"] == state


def test_credit_five_percent_is_bad_even_below_the_year_high():
    assert states(edit(credit__results__0__latest_value=5.0, credit__results__0__max_1y=8.0))["credit"] == "bad"


@pytest.mark.parametrize("yoy,sox,state", [(10, 80, "good"), (10, 79.9, "mid"), (-1, 80, "mid"), (-1, 79, "bad")])
def test_chip(yoy, sox, state):
    s = edit(trade__summary__yoy_pct=yoy, world__all_markets=[{"ticker": "^SOX", "current": sox, "high_52w": 100}])
    assert states(s)["chip"] == state


def row(key, src):
    return next(r for r in call("judge", src)["rows"] if r["key"] == key)


@pytest.mark.parametrize("v,median", [(6.0, 2.85), (5.5, 6.0)])
def test_credit_text_agrees_with_a_bad_state(v, median):
    r = row("credit", edit(credit__results__0__latest_value=v, credit__results__0__median_1y=median, credit__results__0__max_1y=8.0))
    assert r["state"] == "bad" and "5%p 이상" in r["read"]
    assert "6.00 이하면 좋음" not in r["next"]


def test_sox_above_its_recorded_high_is_not_a_negative_drop():
    r = row("chip", edit(world__all_markets=[{"ticker": "^SOX", "current": 103, "high_52w": 100}]))
    assert r["state"] == "good" and "-" not in r["value"] and "1년 고점 부근" in r["value"]


def test_other_export_item_is_not_read_as_chips():
    assert row("chip", edit(trade__summary__headline_label="승용차 수출"))["state"] == "none"


def test_stale_export_shows_the_export_month_not_todays_date():
    r = row("chip", edit(trade__period="2026-08"))
    assert r["value"] == "오래된 자료" and r["date"] == "08/01"


def test_fewer_than_20_days_is_not_called_20_days():
    assert row("foreign", edit(flow__markets__kospi__rows=[{"date": "2026-12-30"}] * 12))["state"] == "none"


def test_missing_or_old_data_is_never_judged():
    d = call("judge", {})
    assert [r["state"] for r in d["rows"]] == ["none"] * 5 and d["title"] == "판단 보류"
    old = call("judge", now="2027-01-20T09:00:00+09:00")
    assert {r["state"] for r in old["rows"]} == {"none"} and old["title"] == "판단 보류"
    assert "오래된 자료" in call("render", now="2027-01-20T09:00:00+09:00")
    s = edit(flow__stale=True)
    assert states(s)["foreign"] == "none"


def test_export_month_lag_is_normal():
    fresh = edit(world__generated_at="2027-01-14 22:00:00 KST")
    assert states(fresh, now="2027-01-14T23:00:00+09:00")["chip"] == "mid"
    late = edit(world__generated_at="2027-03-01 22:00:00 KST")
    assert states(late, now="2027-03-01T23:00:00+09:00")["chip"] == "none"


@pytest.mark.parametrize("src", [None, {}, {"breadth": None, "flow": {"markets": {}}, "credit": {"results": []}, "trade": {}, "world": {"all_markets": []}}])
def test_render_has_no_broken_values(src):
    h = call("render", src)
    assert "undefined" not in h and "NaN" not in h and "null" not in h
    assert 'class="section-label"' in h and "매수·매도 신호가 아닙니다" in h


def test_render_shows_numbers_and_escapes():
    h = call("render")
    for x in ("71.5%", "32.0%", "5,178", "43%", "−12.6조", "−0.5조", "3.56%p", "5.06%", "반도체 수출 461억 달러", "36%", "12/30"):
        assert x in h, x
    assert "<img" not in call("render", edit(breadth__as_of="2026-12-30<img src=x>", trade__period="2026-11<img src=x>"))


def test_dashboard_wiring():
    html = (ROOT / "docs/index.html").read_text(encoding="utf-8")
    assert '<script src="./market_card.js"></script>' in html and "MarketCard.start(b, scheduleNavRebuild)" in html
    # 메뉴 재배치가 섹션을 카테고리 순서로 옮기므로, 첫 카테고리의 첫 키워드여야 맨 위에 남는다
    assert "['시장 개요', /오늘의 시장 상황|" in html
