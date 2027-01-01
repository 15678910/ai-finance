"""대시보드 공매도 표의 대차잔고 열 — docs/loan_balance_view.js 를 node 로 직접 실행한다."""
import json
import pathlib
import shutil
import subprocess

import pytest

ROOT = pathlib.Path(__file__).resolve().parent.parent
JS = ROOT / "docs" / "loan_balance_view.js"
DATA = ("{asof:'2026-12-31',stocks:{'005930':{name:'삼성전자',balance:75425286,amount:13282393,"
        "series:[85083938,75424327,75425286],chg5_pct:-7.2,chg20_pct:-12.6},"
        "'0030R0':{name:'새종목',balance:9000,amount:50,series:[9000],chg5_pct:null,chg20_pct:null},"
        "'111111':{name:'증가',balance:20000,amount:100,series:[10000,20000],chg5_pct:100,chg20_pct:0}}}")


def _node(expr):
    node = shutil.which("node")
    if not node:
        pytest.skip("node 없음")
    r = subprocess.run([node, "-e", "const L=require(process.argv[1]);const D=%s;process.stdout.write(JSON.stringify(%s))"
                        % (DATA, expr), str(JS)], capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def test_cell_shows_balance_and_both_changes():
    out = _node("L.cell(D,'005930')")
    assert "7,543만주" in out and "-7.2%" in out and "-12.6%" in out
    assert "13.3조원" in out


def test_change_colours_match_the_rest_of_the_table():
    up, down = _node("L.cell(D,'111111')"), _node("L.cell(D,'005930')")
    assert "#22c55e" in up and "#f87171" not in up
    assert "#f87171" in down and "#22c55e" not in down


def test_unknown_values_are_dashes_not_zero():
    assert _node("L.cell(null,'005930')") == "—"
    assert _node("L.cell(D,'999999')") == "—"
    out = _node("L.cell(D,'0030R0')")
    assert "9,000주" in out and "%" not in out


def test_trend_lists_recent_balances_and_is_empty_without_history():
    assert "8,508 → 7,542 → 7,543" in _node("L.trend(D,'005930')")
    assert _node("L.trend(D,'0030R0')") == ""
    assert _node("L.trend(null,'005930')") == ""


def test_dashboard_loads_the_view_and_its_data():
    page = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    assert "loan_balance_view.js" in page and "./loan_balance.json" in page
