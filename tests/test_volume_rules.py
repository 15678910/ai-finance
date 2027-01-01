"""거래량 돌파 규칙 — core/volume_rules.py"""
import pytest

from core import volume_rules as R


def series(closes=None, vol=1000):
    c = closes or [100.0] * 70
    return {"o": [x for x in c], "h": [x + 1 for x in c], "l": [x - 1 for x in c], "c": c, "v": [vol] * 60}


def base(**kw):
    s = series(**kw)
    return R.baseline(s["h"][-60:], s["c"], s["v"], [f"d{i}" for i in range(60)])


def test_breakout_day_is_a_signal():
    j = R.judge(base(), 100, 106, 99.5, 105, 2500)
    assert j["signal"] and not j["avoid"]
    assert j["vol_x"] == 2.5 and j["vol_prev_x"] == 2.5 and j["lines"] == [20, 60]
    assert j["broke_peak"] is True


@pytest.mark.parametrize("bar", [
    (100, 106, 99.5, 105, 1999),      # 거래량 2배 미만
    (105.5, 106, 99.5, 105, 2500),    # 음봉
    (100, 112, 99.5, 105, 2500),      # 윗꼬리 30% 초과
    (98, 100, 97, 99.9, 2500),        # 이평선 아래
])
def test_each_step_can_reject(bar):
    assert not R.judge(base(), *bar)["signal"]


def test_volume_must_also_double_the_previous_day():
    b = base()
    b["v1"] = 1500
    assert not R.judge(b, 100, 106, 99.5, 105, 2500)["signal"]


def test_already_above_both_lines_is_not_a_first_break():
    assert not R.judge(base(closes=[100.0] * 69 + [103.0]), 103, 106, 102, 105.5, 2500)["signal"]


def test_long_upper_wick_bearish_candle_is_avoided():
    j = R.judge(base(), 102, 112, 100, 101, 2500)
    assert not j["signal"] and any("윗꼬리" in r for r in j["avoid"])


def test_surged_stock_is_avoided_even_when_it_looks_like_a_break():
    j = R.judge(base(), 100, 125, 99.5, 124, 9000)
    assert not j["signal"] and any("급등" in r for r in j["avoid"])


def test_no_avoid_reason_on_ordinary_volume():
    assert R.judge(base(), 102, 112, 100, 101, 1500)["avoid"] == []


def test_classify_uses_flow():
    j = R.judge(base(), 100, 106, 99.5, 105, 2500)
    assert R.classify(j, 10, -5, 0) == ("confirmed", [])
    assert R.classify(j, 0, 0, 0)[0] == "waiting"
    kind, why = R.classify(j, -10, -5, 15)
    assert kind == "avoid" and "개인만" in why[0]


def test_halted_or_short_history_gives_nothing():
    assert R.judge(base(), 0, 0, 0, 100, 0) is None
    assert R.baseline([1] * 60, [1.0] * 59, [1] * 60, ["d"] * 60) is None
    assert R.baseline([1] * 60, [1.0] * 70, [0] * 60, ["d"] * 60) is None
