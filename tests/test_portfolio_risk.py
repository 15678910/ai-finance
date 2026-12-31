"""포트폴리오 쏠림·동반 하락 점검 — 비중, 상관, 하락 가정 손실, 이스케이프, 비공개 원칙."""
import json
import re
import shutil
import subprocess
from pathlib import Path

import pytest

DOCS = Path(__file__).resolve().parent.parent / "docs"
JS = DOCS / "portfolio_risk.js"

# 60거래일 시세: 기준 수익률 f 에 대해 A(삼성전자)·B(SK하이닉스)=f, C=2f, D=-f, E=서로 무관
SETUP = """
const R=require(process.argv[1]);
const D=Array.from({length:60},(_,i)=>new Date(Date.UTC(2026,0,1+i)).toISOString().slice(0,10));
const f=D.map((_,i)=>0.01*Math.sin(i*1.7));
const e=D.map((_,i)=>0.01*(i%2?1:-1)*(i%4<2?1:-1));
const mk=(fn)=>{let p=1e6;return {d:D.slice(),c:D.map((_,i)=>i?(p*=1+fn(i)):p)}};
const charts=()=>({'005930':mk(i=>f[i]),'000660':mk(i=>f[i]),'111111':mk(i=>2*f[i]),'222222':mk(i=>-f[i]),'333333':mk(i=>e[i])});
const row=(code,val,name)=>({code,name:name||code,val});
"""


def _node(expr):
    node = shutil.which("node")
    if not node:
        pytest.skip("node 없음")
    r = subprocess.run([node, "-e", SETUP + "process.stdout.write(JSON.stringify(%s))" % expr, str(JS)],
                       capture_output=True, encoding="utf-8", timeout=30)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def test_weights_merge_same_code_and_measure_concentration():
    a = _node("R.analyze([row('005930',300),row('111111',400),row('005930',300)],charts())")
    assert a["total"] == 1000
    assert [(x["code"], round(x["w"], 3)) for x in a["items"]] == [("005930", 0.6), ("111111", 0.4)]
    assert a["effectiveN"] == pytest.approx(1 / (0.36 + 0.16))


def test_theme_weights_keep_unclassified_visible():
    a = _node("R.analyze([row('005930',700),row('111111',300)],charts())")
    assert [(t["name"], round(t["w"], 2)) for t in a["themes"]] == [("반도체·AI 부품", 0.7), ("미분류", 0.3)]


def test_correlation_sign_and_order():
    a = _node("R.analyze([row('005930',1),row('111111',1),row('222222',1)],charts())")
    got = {frozenset((p["a"], p["b"])): p["r"] for p in a["pairs"]}
    assert got[frozenset(("005930", "111111"))] == pytest.approx(1, abs=1e-6)
    assert got[frozenset(("005930", "222222"))] == pytest.approx(-1, abs=1e-6)
    assert [p["r"] for p in a["pairs"]] == sorted((p["r"] for p in a["pairs"]), reverse=True)


def test_shock_loss_uses_beta_caps_at_total_loss_and_ignores_hedge_gain():
    a = _node("R.analyze([row('005930',1000),row('111111',1000),row('222222',1000)],charts())")
    s = {x["shock"]: x for x in a["scenarios"]}
    assert s[30]["loss"] == pytest.approx(300 + 600, rel=1e-6)   # 역방향 종목의 이익은 더하지 않는다
    assert s[30]["rate"] == pytest.approx(0.3, rel=1e-6)
    big = _node("(()=>{const c=charts();c['444444']=mk(i=>5*f[i]);return R.analyze([row('444444',100)],c)})()")
    assert {x["shock"]: x["loss"] for x in big["scenarios"]}[30] == pytest.approx(100)


def test_unmeasurable_holdings_are_reported_not_counted_as_safe():
    a = _node("""(()=>{const c=charts();c['555555']=mk(()=>0);c['666666']={d:D.slice(0,10),c:D.slice(0,10).map(()=>5)};
      return R.analyze([row('005930',500),row('555555',100),row('666666',100),row('999999',300),row('777777',null)],c)})()""")
    assert a["coverage"] == pytest.approx(0.5)
    assert {x["code"] for x in a["unmeasured"]} == {"555555", "666666", "999999"}
    assert [x["code"] for x in a["unpriced"]] == ["777777"]
    assert {x["shock"]: x["rate"] for x in a["scenarios"]}[30] == pytest.approx(0.3, rel=1e-6)


def test_split_like_jump_is_not_treated_as_a_return():
    a = _node("(()=>{const c=charts();c['111111'].c=c['111111'].c.map((x,i)=>i<30?x*5:x);return R.analyze([row('111111',100)],c)})()")
    assert a["items"][0]["beta"] == pytest.approx(2, rel=1e-6)


def test_returns_align_by_date_not_position():
    a = _node("""(()=>{const c=charts();const x=c['111111'];x.d.splice(20,1);x.c.splice(20,1);
      return R.analyze([row('005930',1),row('111111',1)],c)})()""")
    assert a["pairs"][0]["r"] == pytest.approx(1, abs=1e-6)


def test_missing_basket_or_empty_inputs_do_not_invent_numbers():
    a = _node("(()=>{const c=charts();delete c['000660'];return R.analyze([row('005930',100)],c)})()")
    assert a["scenarios"] is None
    assert _node("R.analyze([],charts())")["total"] == 0
    assert "보유 종목" in _node("R.html(R.analyze([],charts()))")
    assert "받지 못" in _node("R.html(R.analyze([row('005930',100)],{}))")


def test_html_escapes_names_and_shows_coverage():
    out = _node("R.html(R.analyze([row('005930',700,'<img src=x onerror=1>'),row('999999',300)],charts()))")
    assert "<img" not in out and "&lt;img" in out
    assert "보유 평가액의 <b>70%</b>만" in out and "999999" in out
    assert "NaN" not in out and "undefined" not in out


def test_theme_codes_are_unique_six_digit_codes():
    codes = [c for m in _node("R.THEMES").values() for c in m]
    assert len(codes) == len(set(codes))
    assert all(re.fullmatch(r"\d{6}", c) for c in codes)


def test_prototype_like_codes_are_plain_unclassified_holdings():
    a = _node("R.analyze([row('constructor',1),row('__proto__',1),row('toString',2)],charts())")
    assert [(t["name"], t["w"]) for t in a["themes"]] == [("미분류", 1)]
    assert len(a["unmeasured"]) == 3


def test_halted_days_without_volume_are_not_returns():
    a = _node("""(()=>{const c=charts();const x=c['111111'];x.v=x.c.map((_,i)=>i>=50?0:10);
      for(let i=50;i<60;i++)x.c[i]=x.c[49];return R.analyze([row('111111',1)],c)})()""")
    assert a["items"][0]["beta"] == pytest.approx(2, rel=1e-6)


def test_html_states_limits_and_offers_retry_only_on_load_failure():
    ok = _node("R.html(R.analyze([row('005930',700),row('222222',300)],charts()))")
    assert "상관은 반영하지 않은" in ok and "반대로 움직인 종목" in ok and "종목코드" in ok
    assert "__pfRiskRetry" not in ok
    assert "__pfRiskRetry" in _node("R.html(R.analyze([row('005930',700)],{}))")


def test_module_never_sends_or_stores_holdings():
    src = JS.read_text(encoding="utf-8")
    assert not re.search(r"fetch\(|XMLHttpRequest|sendBeacon|WebSocket|localStorage|https?://", src)


def test_module_runs_without_any_browser_or_network_globals():
    out = _node("""(()=>{const vm=require('vm'),src=require('fs').readFileSync(process.argv[1],'utf8');
      const box={};vm.runInNewContext('var self=this;'+src,box);const P=box.PortfolioRisk;
      return P.html(P.analyze([row('005930',1),row('111111',1)],charts())).length})()""")
    assert out > 500


def test_dashboard_wires_the_tab():
    page = (DOCS / "index.html").read_text(encoding="utf-8")
    assert '<script src="./portfolio_risk.js"></script>' in page
    assert "['risk'," in page and "PFV === 'risk'" in page
