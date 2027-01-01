"""장중 후보 화면(docs/volume_picks_view.js)과 중계 서버(naver-stock-proxy-worker.js) — node 로 직접 실행한다."""
import json
import pathlib
import random
import re
import shutil
import subprocess

import pytest

from core import volume_rules as R

ROOT = pathlib.Path(__file__).resolve().parent.parent
VIEW = ROOT / "docs" / "volume_picks_view.js"
WORKER = ROOT / "naver-stock-proxy-worker.js"


def node(script, *args, tmp=None, stdin=None):
    exe = shutil.which("node")
    if not exe:
        pytest.skip("node 없음")
    cmd = [exe, "-e", script, *args] if tmp is None else [exe, str(tmp), *args]
    r = subprocess.run(cmd, input=stdin, capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stderr
    return json.loads(r.stdout)


def view(expr, data=None):
    return node("const V=require(process.argv[1]);const D=JSON.parse(require('fs').readFileSync(0,'utf8'));process.stdout.write(JSON.stringify(%s))" % expr,
                str(VIEW), stdin=json.dumps(data))


BASE = {"s19": 1900, "s59": 5900, "c1": 100, "m20": 100, "m60": 100, "v20": 1000, "v1": 1000, "c5": 100, "pk": 101, "pkd": "2026-12-01",
        "n": "종목<b>", "m": "KOSPI", "cap": 1.0, "s": [0]}
QUOTE = {"open": 100, "high": 106, "low": 99.5, "close": 105, "change": 5.0, "volume": 2500, "at": "2027-01-04T10:00:00+09:00"}


def payload(**kw):
    d = {"base": {"as_of": "2026-12-30", "stocks": {"000001": BASE}}, "q": {"000001": {**QUOTE, **kw}}}
    return d


def evaluate(d, hm="1530", day="2027-01-04"):
    d = {**d, "now": {"date": day, "hm": hm}}
    return view("V.evaluate(D.base,D.q,D.now)", d)


def test_javascript_rules_match_python():
    rnd = random.Random(7)
    cases = []
    for _ in range(400):
        c = [100 * (1 + rnd.uniform(-.12, .12)) for _ in range(70)]
        v = [rnd.randint(500, 1500) for _ in range(60)]
        b = R.baseline([x * 1.02 for x in c[-60:]], c, v, [str(i) for i in range(60)])
        o = c[-1] * (1 + rnd.uniform(-.03, .03))
        cl = o * (1 + rnd.uniform(-.1, .25))
        hi, lo = max(o, cl) * (1 + rnd.uniform(0, .05)), min(o, cl) * (1 - rnd.uniform(0, .02))
        cases.append({"b": b, "bar": [o, hi, lo, cl, rnd.randint(500, 9000)]})
    js = view("D.map(x=>V.judge(x.b,...x.bar))", cases)
    py = [R.judge(x["b"], *x["bar"]) for x in cases]
    assert any(p["signal"] for p in py) and any(p["avoid"] for p in py)
    for a, b in zip(js, py):
        assert (a["signal"], a["lines"], a["broke_peak"], len(a["avoid"])) == (b["signal"], b["lines"], b["broke_peak"], len(b["avoid"]))
        assert a["vol_x"] == pytest.approx(b["vol_x"], abs=.011)


def test_candidate_after_the_close():
    r = evaluate(payload())
    assert r["status"] == "ok" and [x["code"] for x in r["candidates"]] == ["000001"]


def test_intraday_volume_is_projected_to_a_full_day():
    r = evaluate(payload(volume=600), hm="1000")           # 10:00 누적 비중 약 0.217 → 하루 약 2,765
    assert len(r["candidates"]) == 1 and r["candidates"][0]["now_x"] == 0.6
    assert evaluate(payload(volume=600), hm="1400")["candidates"] == []


def test_no_judgement_before_half_past_nine():
    assert evaluate(payload(), hm="0929")["status"] == "early"


def test_quote_from_another_day_is_ignored():
    assert evaluate(payload(at="2026-12-30T15:30:00+09:00"))["status"] == "closed"


def test_stale_base_is_reported():
    assert evaluate(payload(change=-5.0))["status"] == "stale"       # 전일 종가 110.5 ≠ 기준 100


def test_old_relay_is_reported():
    d = payload()
    d["q"]["000001"] = {"price": 105, "rate": 5, "at": QUOTE["at"]}
    assert evaluate(d)["status"] == "relay"


def test_already_settled_day_is_not_judged_again():
    assert evaluate(payload(), day="2026-12-30")["status"] == "settled"


def doc():
    row = {"code": "000001", "name": "<img src=x>", "market": "KOSPI", "mcap_b": 1.2, "sectors": [0], "close": 105, "chg": 5.0, "foreign": 2e9,
           "inst": 1e9, "indiv": -3e9, "both": True, "vol_x": 2.5, "vol_prev_x": 2.5, "lines": [20], "dist20": 4.8, "wick": 15,
           "broke_peak": True, "avoid": []}
    return {"as_of": "2026-12-30", "generated_at": "2026-12-30 18:31:00 KST", "confirmed": [row], "waiting": [],
            "avoid": [{**row, "code": "000002", "name": "회피주", "avoid": ["개인만 순매수, 외국인·기관 동반 순매도"]}],
            "stats": {"d5": {"n": 12, "median": -0.4, "excess": -0.6, "win": 42}, "d10": {"n": 0}}, "history": [],
            "sectors": ["반도체", "로봇"], "base": {"as_of": "2026-12-30", "stocks": {"000001": BASE}}}


def html(tab="confirmed", sector=-1, live=None):
    return view("V.render(D.d,D.s)", {"d": doc(), "s": {"tab": tab, "sector": sector, "live": live}})


def test_page_escapes_names_and_shows_flow_and_results():
    h = html()
    assert "<img" not in h and "&lt;img" in h
    assert "동반" in h and "반도체" in h and "42%" in h and "매수 신호가 아닙니다" in h


def test_sector_filter_and_avoid_reason():
    assert "회피주" in html("avoid") and "개인만" in html("avoid")
    assert "&lt;img" not in html(sector=1)


def test_live_rows_say_flow_comes_after_the_close():
    live = evaluate(payload())
    h = html("live", live=live)
    assert "마감 후 확인" in h and "종목&lt;b&gt;" in h
    assert "재배포" in html("live", live={"status": "relay", "candidates": [], "avoid": []})


def test_relay_passes_bar_fields_and_rejects_bad_codes(tmp_path):
    f = tmp_path / "t.mjs"
    f.write_text(WORKER.read_text(encoding="utf-8").replace("export default", "const W =") + """
let asked=[];
globalThis.fetch=async u=>{asked.push(u);return new Response(JSON.stringify({datas:[{itemCode:'0030R0',stockName:'가',closePrice:'1,050',
 openPrice:'1,000',highPrice:'1,060',lowPrice:'995',fluctuationsRatio:'5.00',accumulatedTradingVolume:'2,500',marketStatus:'OPEN',
 localTradedAt:'t',overMarketPriceInfo:{overMarketStatus:'OPEN',overPrice:'1,070',fluctuationsRatio:'7.00'}}]}))};
const get=async q=>{const r=await W.fetch(new Request('https://x/?codes='+encodeURIComponent(q)));return [r.status,await r.json()]};
const many=Array.from({length:150},(_,i)=>String(i).padStart(6,'0')).join(',');
const a=await get('0030R0,../x,12345,000660?y=1'),b=await get('../etc');await get(many);
console.log(JSON.stringify({a,b,asked}));""", encoding="utf-8")
    r = node("", tmp=f)
    q = r["a"][1]["0030R0"]
    assert q["price"] == 1070 and q["rate"] == 7                      # 기존 필드는 그대로
    assert (q["open"], q["high"], q["low"], q["close"], q["change"], q["volume"]) == (1000, 1060, 995, 1050, 5, 2500)
    assert r["asked"][0].endswith("/stock/0030R0") and r["b"][0] == 400
    assert len(r["asked"][1].rsplit("/", 1)[1].split(",")) == 100


def test_no_quotes_at_all_is_an_error_not_a_holiday():
    assert evaluate({**payload(), "q": {}})["status"] == "error"


def test_code_that_is_not_a_stock_code_never_reaches_a_handler():
    d = doc()
    d["confirmed"][0]["code"] = "x');alert(1);('"
    h = view("V.render(D.d,D.s)", {"d": d, "s": {"tab": "confirmed", "sector": -1, "live": None}})
    assert not any("alert" in a for a in re.findall(r'onclick="([^"]*)"', h))
    assert "pick('x" not in h


def test_backfilled_results_are_labelled():
    d = doc()
    d["stats"]["seeded"] = {"d5": {"n": 60, "median": 0.3, "excess": 0.1, "win": 50}, "d10": {"n": 0}}
    h = view("V.render(D.d,D.s)", {"d": d, "s": {"tab": "confirmed", "sector": -1, "live": None}})
    assert "소급" in h and "60건" in h


def polls(steps, reply="Q", fresh=None):
    """steps = [KST 시각]. 시각마다 타이머를 한 번 돌리고 그때까지의 요청 주소 목록 길이를 돌려준다."""
    script = """
const D=JSON.parse(require('fs').readFileSync(0,'utf8'));let now=0,tick,calls=[],html='';
Date.now=()=>now;const at=s=>Date.parse(s+'+09:00');
globalThis.setInterval=f=>{tick=f;return 1};
const el={set outerHTML(h){html=h}};
globalThis.document={hidden:false,getElementById:()=>el};
globalThis.fetch=async u=>{calls.push(u);return {ok:true,json:async()=>u.includes('volume_picks.json')?D.fresh:D.reply}};
const V=require(process.argv[1]),wait=()=>new Promise(r=>setTimeout(r,5));
(async()=>{const out=[];now=at(D.steps[0]);V.start(D.d,'https://relay/',()=>{});await wait();out.push([calls.length,html]);
for(const s of D.steps.slice(1)){now=at(s);tick();await wait();out.push([calls.length,html])}
process.stdout.write(JSON.stringify({out,calls}))})()"""
    q = {"000001": QUOTE} if reply == "Q" else reply
    return node(script, str(VIEW), stdin=json.dumps({"d": doc(), "steps": steps, "reply": q, "fresh": fresh or doc()}))


def test_quotes_are_asked_only_while_they_can_be_judged():
    r = polls(["2027-01-04T09:10:00", "2027-01-04T10:00:00", "2027-01-04T15:45:00", "2027-01-04T15:46:00"])
    assert [n for n, _ in r["out"]] == [0, 1, 2, 2]          # 개장 직후 0회, 마감 뒤에는 한 번만


def test_polling_stops_for_the_day_on_a_holiday():
    old = {"000001": {**QUOTE, "at": "2026-12-30T15:30:00+09:00"}}
    r = polls(["2027-01-04T10:00:00", "2027-01-04T10:01:00", "2027-01-04T10:02:00"], reply=old)
    assert len([u for u in r["calls"] if "codes=" in u]) == 1


def test_open_tab_picks_up_the_next_base():
    newer = doc()
    newer["as_of"] = newer["base"]["as_of"] = "2027-01-04"
    r = polls(["2027-01-04T10:00:00", "2027-01-05T10:00:00"], fresh=newer)
    assert any("volume_picks.json" in u for u in r["calls"]) and "2027-01-04" in r["out"][1][1]
