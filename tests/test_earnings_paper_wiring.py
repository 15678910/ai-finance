"""모의 기록이 자동 실행·지연 감시·대시보드에 연결돼 있고, 화면이 어떤 값에도 깨지지 않는지"""
import json
import pathlib
import shutil
import subprocess
from datetime import datetime, timedelta, timezone

import pytest

import freshness_monitor as F

ROOT = pathlib.Path(__file__).resolve().parent.parent
NOW = datetime(2027, 1, 5, 9, 0, tzinfo=timezone(timedelta(hours=9)))
T = {"code": "000010", "name": "<img src=x>", "y": 2026, "q": 4, "date": "2027-02-01", "s": 0.05, "rx": 0.03, "signal_day": "2027-02-02"}


def render(**kw):
    exe = shutil.which("node")
    if not exe:
        pytest.skip("node 없음")
    d = {"started": "2027-01-01", "as_of": "2027-02-10", "rule": {"hold": 60}, "closed": {"n": 0}, "open": {"n": 0}, "events": 1, "hits": 1,
         "waiting": [], "trades": [], **kw}
    r = subprocess.run([exe, "-e", "process.stdout.write(require(process.argv[1]).render(JSON.parse(require('fs').readFileSync(0,'utf8'))))",
                        str(ROOT / "docs" / "earnings_paper_view.js")], input=json.dumps(d), capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stderr
    assert "undefined" not in r.stdout and "NaN" not in r.stdout
    return r.stdout


def test_empty_view_says_it_is_paper():
    h = render()
    assert 'class="section-label"' in h     # 메뉴는 이 클래스가 있는 제목만 모은다
    assert "매수 추천 아님" in h and "합격선을 넘지 못했습니다" in h and "성적에서 뺀" not in h


def test_view_shows_every_status_and_escapes():
    full = {**T, "entry_day": "2027-02-03", "entry": 1000.0, "price": 1100.0, "days": 5, "ret": 0.1, "bench": 0.02, "excess": 0.077}
    h = render(waiting=[T], trades=[{**T, "status": "대기"}, {**full, "status": "보유"}, {**full, "status": "종료"}, {**T, "status": "제외", "reason": "매수 시각 뒤에 기록됨"}],
               open={"n": 1, "mean": 0.077, "median": 0.077, "win": 1})
    assert "<img" not in h and "5/60" in h and "+7.7%p" in h and "매수 시각 뒤에 기록됨" in h
    render(trades=[{**T, "status": "보유", "entry_day": "2027-02-03"}])


def test_workflow_runs_and_publishes_it():
    y = (ROOT / ".github/workflows/earnings-paper.yml").read_text(encoding="utf-8")
    assert "python earnings_paper.py" in y and "secrets.DART_API_KEY" in y and "earnings_paper.py ||" not in y
    assert "git add docs/earnings_paper.json docs/earnings_paper_state.json" in y


def test_freshness_watches_it():
    assert "earnings_paper.json" in F.WEEKDAY_ONLY
    chk = F.CONTENT_CHECKS["earnings_paper.json"]
    assert chk({"as_of": "2027-01-04"}, NOW)[0]
    assert not chk({"as_of": "2026-12-30"}, NOW)[0]


def test_dashboard_loads_it():
    html = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    assert "./earnings_paper_view.js" in html and "./earnings_paper.json?v=" in html
    assert "실적 급증|" in next(x for x in html.splitlines() if x.strip().startswith("['한국 시장', /"))
