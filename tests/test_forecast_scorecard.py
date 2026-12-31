"""2027 예측 채점표 — 데이터 규칙, 등록 확률 고정, 채점 계산, 이스케이프."""
import hashlib
import json
import shutil
import subprocess
from datetime import date
from pathlib import Path

import pytest

DOCS = Path(__file__).resolve().parent.parent / "docs"
DATA = json.loads((DOCS / "forecast_2027.json").read_text(encoding="utf-8"))
ITEMS = [i for g in DATA["groups"] for i in g["items"]]

# 결과를 본 뒤 확률·기한을 고치지 못하게 등록 시점(2026-12-31) 값을 고정한다.
REGISTERED = {
    "o1": (85, "2027-01-27"), "o2": (55, "2027-02-02"), "o3": (51, "2027-02-28"),
    "o4": (60, "2027-03-20"), "o5": (45, "2027-04-09"), "o6": (54, "2027-06-30"),
    "o7": (60, "2027-09-14"), "o8": (44, "2027-09-22"), "o9": (83, "2027-11-16"),
    "k1": (42, "2027-01-08"), "k2": (15, "2027-01-14"), "k3": (48, "2027-01-31"),
    "k4": (60, "2027-02-25"), "k5": (60, "2027-06-30"), "k6": (45, "2027-11-25"),
    "k7": (18, "2027-12-30"), "k8": (60, "2027-12-31"),
    # 원 예측 나머지 9건 (2027-01-01 등록)
    "o10": (60, "2027-01-14"),
    "o11": (15, "2027-01-25"),
    "o12": (30, "2027-02-14"),
    "o13": (43, "2027-03-14"),
    "o14": (30, "2027-05-08"),
    "o15": (55, "2027-07-13"),
    "o16": (1, "2027-10-28"),
    "o17": (8, "2027-11-16"),
    "o18": (13, "2027-12-31"),
    # 한국 정치 편 (2026-12-31 등록)
    "p1": (35, "2027-06-30"),
    "p2": (45, "2027-06-30"),
    "p3": (60, "2027-12-31"),
    "p4": (12, "2027-12-31"),
    "p5": (5, "2027-12-31"),
    "p6": (30, "2027-12-31"),
    "p7": (20, "2027-12-31"),
}

# 앞 16자만 적는다 — 64자 전체는 비밀키 검사(test_threat_scenarios)에 걸린다.
RULES_SHA256 = {
    ("original", "korea"): "74a86c903a19ecde",
    ("politics",): "f2f0ef7073e528ed",
    ("original_rest",): "894916f16cd48de7",
}


def test_registered_forecasts_unchanged():
    assert len(ITEMS) == len(REGISTERED)
    assert {i["id"]: (i["prob"], i["deadline"]) for i in ITEMS} == REGISTERED
    assert {g["id"] for g in DATA["groups"]} == {i for ids in RULES_SHA256 for i in ids}
    for ids, expected in RULES_SHA256.items():
        rules = json.dumps([[i["id"], i["title"], i["rule"]] for g in DATA["groups"]
                            if g["id"] in ids for i in g["items"]], ensure_ascii=False)
        assert hashlib.sha256(rules.encode()).hexdigest()[:16] == expected, "판정 기준이 등록 뒤 바뀜"


def test_outcomes_are_valid_and_evidenced():
    for i in ITEMS:
        assert i["rule"].strip()
        o = i["outcome"]
        assert o is None or o is True or o is False or o == "void", i["id"]
        if o is not None:
            assert date.fromisoformat(DATA["registered_on"]) <= date.fromisoformat(i["resolved_on"]) <= date.today()
            assert i["evidence"].startswith("https://"), i["id"]


def _node(expr):
    node = shutil.which("node")
    if not node:
        pytest.skip("node 없음")
    code = "const S=require(process.argv[1]);process.stdout.write(JSON.stringify(%s))" % expr
    r = subprocess.run([node, "-e", code, str(DOCS / "forecast_scorecard.js")],
                       capture_output=True, encoding="utf-8", timeout=30)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def test_score_math():
    s = _node("S.score([{prob:80,outcome:true},{prob:60,outcome:false},"
              "{prob:99,outcome:null},{prob:99,outcome:'void'}])")
    assert s["n"] == 2 and s["hits"] == 1
    assert s["expected"] == pytest.approx(1.4)
    assert s["brier"] == pytest.approx((0.04 + 0.36) / 2)


def test_score_empty_and_coin_flip():
    assert _node("S.score([{prob:80,outcome:null}])")["brier"] is None
    assert _node("S.score([{prob:50,outcome:true},{prob:50,outcome:false}])")["brier"] == 0.25


def test_verdict_wording():
    assert "보다 나음" in _node("S.verdict(S.score([{prob:90,outcome:true}]))")
    assert "보다 못함" in _node("S.verdict(S.score([{prob:90,outcome:false}]))")


def test_status_due_only_after_deadline():
    f = "S.status({deadline:'2027-01-27',outcome:%s},'%s')"
    assert _node(f % ("null", "2027-01-27")) == "open"
    assert _node(f % ("null", "2027-01-28")) == "open"  # 미국 시차 여유 하루
    assert _node(f % ("null", "2027-01-29")) == "due"
    assert _node(f % ("'true'", "2027-01-01")) == "bad"
    assert _node(f % ("false", "2027-01-01")) == "miss"


def test_kst_date():
    assert _node("S.kstToday(Date.UTC(2027,0,27,15,0))") == "2027-01-28"


def test_html_escapes_and_drops_bad_links():
    out = _node("S.html({title:'t',registered_on:'x',note:'n',groups:[{id:'g',name:'<b>',desc:'d',"
                "sources:['javascript:alert(1)'],items:[{id:'a',title:'<img src=x>',prob:50,"
                "deadline:'2027-01-01',rule:'r',outcome:null}]}]},'2026-12-31')")
    assert "<img" not in out and "&lt;img" in out and "javascript:" not in out
