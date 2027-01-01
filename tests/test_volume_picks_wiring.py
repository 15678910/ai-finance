"""거래량 돌파 후보가 자동 실행·지연 감시·대시보드에 연결돼 있는지"""
import pathlib
from datetime import datetime, timedelta, timezone

import freshness_monitor as F

ROOT = pathlib.Path(__file__).resolve().parent.parent
NOW = datetime(2027, 1, 5, 9, 0, tzinfo=timezone(timedelta(hours=9)))


def test_batch_runs_and_publishes_it():
    bat = (ROOT / "update_kospi_valuation.bat").read_text(encoding="utf-8", errors="replace")
    loop = next(x for x in bat.splitlines() if x.startswith("for %%c in ("))
    paths = next(x for x in bat.splitlines() if x.startswith('set "PATHS='))
    assert "volume_picks" in loop
    for f in ("volume_picks.json", "volume_picks_state.json", "sector_map.json"):
        assert "docs/" + f in paths


def test_freshness_watches_it():
    assert "volume_picks.json" in F.WEEKDAY_ONLY
    chk = F.CONTENT_CHECKS["volume_picks.json"]
    full = {"stocks": {str(i): {} for i in range(465)}}
    assert chk({"as_of": "2027-01-04", "base": full}, NOW)[0]
    assert not chk({"as_of": "2026-12-30", "base": full}, NOW)[0]            # 새로 만들었는데 기준일이 밀림
    assert chk({"as_of": "2026-12-30", "base": full}, NOW.replace(day=4))[0]  # 연말 휴장·주말은 정상
    assert not chk({"base": {"stocks": {}}}, NOW)[0]


def test_dashboard_loads_it():
    html = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    assert './volume_picks_view.js' in html and "./volume_picks.json?v=" in html


def test_menu_puts_it_under_the_korean_market():
    html = (ROOT / "docs" / "index.html").read_text(encoding="utf-8")
    line = next(x for x in html.splitlines() if x.strip().startswith("['한국 시장', /"))
    assert "거래량 돌파|" in line
