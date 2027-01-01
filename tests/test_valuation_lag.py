"""코스피 밸류에이션의 지연 일수 — 한국 휴장일을 거래일로 세면 최신 자료가 '지연'으로 찍힌다."""
import json
from datetime import datetime

import pytest

import kospi_valuation_monitor as m
from core import expiry


def _lag(monkeypatch, tmp_path, today, asof):
    class Clock(datetime):
        @classmethod
        def now(cls, tz=None):
            return cls(*today, 18, 30, tzinfo=tz)

    out = tmp_path / "docs" / "kospi_valuation.json"
    monkeypatch.setattr(m, "datetime", Clock)
    monkeypatch.setattr(m, "OUTPUT_FILE", str(out))
    monkeypatch.setattr(m, "from_krx", lambda: {"per": 7.15, "asof": asof, "source": "시험"})
    assert m.main() == 0
    return json.loads(out.read_text(encoding="utf-8"))["asof_lag_days"]


def test_year_end_closing_day_is_not_a_delay(monkeypatch, tmp_path):
    assert _lag(monkeypatch, tmp_path, (2027, 1, 1), "2026-12-30") == 0


@pytest.mark.skipif(not expiry.holiday_data_ok(), reason="holidays 패키지 없음 — 음력 공휴일을 모름")
def test_chuseok_is_not_a_delay(monkeypatch, tmp_path):
    # 추석 연휴 2026-09-24(목)·25(금) 뒤 월요일
    assert _lag(monkeypatch, tmp_path, (2026, 9, 28), "2026-09-23") == 0


def test_us_only_holiday_is_still_a_korean_trading_day(monkeypatch, tmp_path):
    # 미국 추수감사절 2026-11-26(목)에도 한국은 거래한다
    assert _lag(monkeypatch, tmp_path, (2026, 11, 27), "2026-11-25") == 1
