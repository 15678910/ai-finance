"""해마다 쌓는 예측 채점표 — 등록 값 고정, 뻔한 문제 분류, 비교·누적 계산, 이스케이프."""
import hashlib
import json
import shutil
import subprocess
from datetime import date
from pathlib import Path

import pytest

DOCS = Path(__file__).resolve().parent.parent / "docs"
DATA = json.loads((DOCS / "forecast_yearly.json").read_text(encoding="utf-8"))
YEARS = {y["year"]: y for y in DATA["years"]}

# 연도별 등록 값: id 번호 → (우리 확률, 상대 확률, 마감, 판정 시작). 새해에는 그 해 묶음을 더하고 지난 값은 고치지 않는다.
REGISTERED = {
    2027: {
        1: (78, 97, "2027-01-31", None), 2: (99, 100, "2027-12-31", "2028-01-05"),
        3: (82, 88, "2027-01-28", None), 4: (60, 75, "2027-02-25", None),
        5: (0.1, 0.1, "2027-02-28", None), 6: (85, 81, "2027-12-31", "2028-01-20"),
        7: (87, 96, "2027-12-31", "2028-01-10"), 8: (66, 53, "2027-04-25", "2027-05-01"),
        9: (96, 65, "2027-12-31", "2028-01-07"), 10: (42, 48, "2027-12-31", "2028-01-07"),
        11: (6, 15, "2027-12-31", "2028-01-07"), 12: (52, 60, "2027-06-30", None),
        13: (80, 47, "2027-12-31", "2028-01-15"), 14: (62, 80, "2027-06-30", None),
        15: (58, 62, "2027-12-31", "2028-01-04"), 16: (0.1, 0, "2027-12-31", "2028-01-04"),
        17: (100, 100, "2027-08-02", None), 18: (97, 96, "2027-12-31", "2028-01-20"),
        19: (45, 95, "2027-08-08", "2027-08-15"), 20: (72, 85, "2027-09-30", None),
        21: (27, 45, "2027-12-31", "2028-01-04"), 22: (22, 33, "2027-12-31", "2028-01-04"),
        23: (2, 6, "2027-12-31", "2028-01-04"), 24: (46, 41, "2027-12-31", "2028-01-04"),
        25: (12, 19, "2027-12-31", "2028-01-04"), 26: (60, 63, "2027-12-31", "2028-01-15"),
        27: (72, 80, "2027-12-31", "2028-02-28"),
    },
}
# 앞 16자만 적는다 — 64자 전체는 비밀키 검사(test_threat_scenarios)에 걸린다.
RULES_SHA256 = {2027: "02d80c791edafc6d"}


def test_registered_forecasts_unchanged():
    assert len(DATA["years"]) == len(YEARS)
    assert set(YEARS) == set(REGISTERED) == set(RULES_SHA256)
    for year, y in YEARS.items():
        got = {i["id"]: (i["prob"], i["rival_prob"], i["deadline"], i.get("check_from")) for i in y["items"]}
        assert len(got) == len(y["items"])
        assert got == {f"v{year % 100}-{n:02d}": v for n, v in REGISTERED[year].items()}
        rules = json.dumps([[i["id"], i["title"], i["rule"]] for i in y["items"]], ensure_ascii=False)
        assert hashlib.sha256(rules.encode()).hexdigest()[:16] == RULES_SHA256[year], "판정 기준이 등록 뒤 바뀜"


def test_easy_flag_follows_the_stated_rule():
    for y in YEARS.values():
        for i in y["items"]:
            p = (i["prob"], i["rival_prob"])
            assert i.get("easy", False) is (min(p) >= 95 or max(p) <= 5), i["id"]


def test_items_and_outcomes_are_valid():
    for y in YEARS.values():
        for i in y["items"]:
            assert i["rule"].strip() and i["basis"].strip()
            assert all(u.startswith("https://") for u in i["sources"]), i["id"]
            assert date.fromisoformat(i["deadline"]).year == y["year"]
            assert i.get("check_from", i["deadline"]) >= i["deadline"]
            o = i["outcome"]
            assert o is None or o is True or o is False or o == "void", i["id"]
            if o is not None:
                assert date.fromisoformat(y["registered_on"]) <= date.fromisoformat(i["resolved_on"]) <= date.today()
                assert i["evidence"].startswith("https://"), i["id"]
            if o is False:
                assert i["resolved_on"] >= i["deadline"], "마감 전에는 빗나감으로 적지 않는다"


def _node(expr):
    node = shutil.which("node")
    if not node:
        pytest.skip("node 없음")
    code = "const Y=require(process.argv[1]);process.stdout.write(JSON.stringify(%s))" % expr
    r = subprocess.run([node, "-e", code, str(DOCS / "forecast_yearly.js")],
                       capture_output=True, encoding="utf-8", timeout=30)
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def test_compare_names_the_better_side():
    f = "Y.compare([{prob:%d,rival_prob:%d,outcome:true},{prob:1,rival_prob:99,outcome:null}],'영상')"
    assert "우리가 앞섬" in _node(f % (90, 60)) and "1건 판정" in _node(f % (90, 60))
    assert "영상 쪽이 앞섬" in _node(f % (60, 90))
    assert "비슷함" in _node(f % (70, 70))
    assert "2건 대기" in _node("Y.compare([{outcome:null},{outcome:null}],'영상')")


def test_calibration_bins():
    b = _node("Y.calibration([{prob:0,outcome:false},{prob:20,outcome:true},{prob:70,outcome:true},"
              "{prob:70,outcome:false},{prob:100,outcome:true},{prob:70,outcome:null},{prob:70,outcome:'void'}])")
    assert [x["n"] for x in b] == [1, 1, 0, 2, 1]
    assert b[3]["said"] == 70 and b[3]["actual"] == 50 and b[2]["actual"] is None


def test_due_waits_for_statistics():
    f = "Y.status({deadline:'2027-12-31',check_from:'2028-02-28',outcome:null},'%s')"
    assert _node(f % "2028-01-15") == "open"
    assert _node(f % "2028-03-01") == "due"


def test_total_skips_easy_and_adds_years():
    y = ("{year:%d,registered_on:'x',note:'n',rival:{name:'영상',title:'t',url:'https://a'},items:["
         "{id:'a',title:'t',prob:80,rival_prob:50,deadline:'2027-01-01',rule:'r',basis:'b',outcome:true},"
         "{id:'b',title:'t',prob:99,rival_prob:99,easy:true,deadline:'2027-01-01',rule:'r',basis:'b',outcome:true}]}")
    out = _node("Y.html({title:'t',years:[%s,%s]},'2028-01-01')" % (y % 2027, y % 2028))
    assert "2개 연도" in out and '"total" style="font-size:0.68rem;color:var(--text);margin:5px 0;">2건 판정' in out
    assert out.index('data-year="2028"') < out.index('data-year="2027"')


def test_html_escapes_and_drops_bad_links():
    out = _node("Y.html({title:'<b>',years:[{year:2027,registered_on:'x',note:'<i>',rival:{name:'<u>',title:'t',"
                "url:'javascript:alert(1)'},items:[{id:'a',title:'<img src=x>',prob:50,rival_prob:50,"
                "deadline:'2027-01-01',rule:'<s>',basis:'b',sources:['javascript:alert(2)'],outcome:null}]}]},'2027-01-01')")
    assert "javascript:" not in out and not any(t in out for t in ("<img", "<b>", "<i>", "<u>", "<s>"))
