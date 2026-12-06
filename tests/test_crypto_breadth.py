"""crypto_breadth.py — 유니버스 필터·일봉 파싱·증분 수집·게이트 분석 (가짜 CoinGecko)."""

import os
import sys
import json
from datetime import datetime, timezone, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

CB = pytest.importorskip("crypto_breadth")
KST = timezone(timedelta(hours=9))
NOW = datetime(2026, 12, 7, 9, 25, tzinfo=KST)        # UTC 12-07 00:25
TODAY = "2026-12-07"


def _markets(n=60):
    rows = [{"id": "bitcoin", "symbol": "btc", "name": "Bitcoin", "current_price": 43000, "market_cap": 860e9, "total_volume": 30e9, "price_change_percentage_24h": -2.0},
            {"id": "ethereum", "symbol": "eth", "name": "Ethereum", "current_price": 2200, "market_cap": 265e9, "total_volume": 15e9, "price_change_percentage_24h": 1.0},
            {"id": "tether", "symbol": "usdt", "name": "Tether", "current_price": 1, "market_cap": 172e9, "total_volume": 50e9},
            {"id": "wrapped-bitcoin", "symbol": "wbtc", "name": "Wrapped Bitcoin", "current_price": 43000, "market_cap": 12e9, "total_volume": 1e9},
            {"id": "staked-ether", "symbol": "steth", "name": "Lido Staked Ether", "current_price": 2200, "market_cap": 20e9, "total_volume": 1e8},
            {"id": "usd1-wlfi", "symbol": "usd1", "name": "World Liberty USD", "current_price": 1, "market_cap": 2e9, "total_volume": 1e8}]
    for i in range(n):
        rows.append({"id": f"coin{i}", "symbol": f"c{i}", "name": f"Coin {i}", "current_price": 10 + i, "market_cap": (100 - i) * 1e9 / 10, "total_volume": 1e8, "price_change_percentage_24h": 0.5})
    return rows


def _chart(start, days=365, trend=1.0, last=None):
    """일봉 흉내 — 매일 trend 배 곱, 마지막 점은 '현재' (같은 날짜 두 점)."""
    base = datetime(2026, 12, 7, tzinfo=timezone.utc) - timedelta(days=days)
    prices, vols, p = [], [], start
    for i in range(days):
        ts = int((base + timedelta(days=i)).timestamp() * 1000)
        prices.append([ts, p]); vols.append([ts, 1e9])
        p *= trend
    ts = int((base + timedelta(days=days - 1, hours=12)).timestamp() * 1000)
    prices.append([ts, last if last is not None else p]); vols.append([ts, 2e9])
    return {"prices": prices, "total_volumes": vols}


class FakeCG:
    def __init__(self):
        self.calls = []
    def __call__(self, url):
        self.calls.append(url)
        if "/coins/markets" in url:
            return _markets()
        cid = url.split("/coins/")[1].split("/")[0]
        if cid == "bitcoin":
            return _chart(100000, trend=0.997)                   # 1년 내내 하락 → 200일선 아래
        if cid == "ethereum":
            return _chart(1000, trend=1.002)                     # 상승
        i = int(cid.replace("coin", ""))
        return _chart(10, trend=1.003 if i % 2 == 0 else 0.998)  # 짝수 상승 · 홀수 하락


def test_parse_markets_excludes_stables_and_wrapped():
    u = CB.parse_markets(_markets(), top_n=100)
    ids = [c["id"] for c in u]
    assert ids[:2] == ["bitcoin", "ethereum"] and "tether" not in ids and "wrapped-bitcoin" not in ids and "staked-ether" not in ids and "usd1-wlfi" not in ids
    assert len(ids) == 62 and u[0]["mcap_b"] == 860.0 and u[0]["chg_1d"] == -2.0


def test_parse_chart_takes_last_point_per_utc_day():
    cl, vl = CB.parse_chart(_chart(100, days=5, trend=1.1, last=999))
    assert len(cl) == 5 and cl[max(cl)] == 999 and vl[max(vl)] == 2e9
    assert CB.streak_up([1, 2, 3, 4]) == 3 and CB.streak_up([5, 4, 3]) == -2 and CB.streak_up([1, 1]) == 0


def test_collect_full_then_incremental_and_analyze():
    cg = FakeCG()
    state = {}
    universe, hc, hv, calls = CB.collect(state, NOW, get=cg, sleep=lambda s: None, log=lambda *a: None)
    assert calls == 62 and len(universe) == 62 and len(hc["bitcoin"][1]) == 366 and hc["bitcoin"][0][-1] == TODAY   # 일봉 365 + 오늘
    assert hc["bitcoin"][1][-1] == 43000                               # 오늘 종가 = markets 현재가
    out = CB.analyze(universe, hc, hv, TODAY)
    b = out["breadth"]
    assert b["n"] == 62 and b["pct_above_200"] is not None and out["gate"]["open"] in (True, False) and out["score"] is not None
    btc = out["index"]["BTC"]
    assert btc["above_200dma"] is False and btc["bounce_major"] and btc["bounce_major"]["levels"]["r33"] > btc["bounce_major"]["low"]
    assert out["index"]["ETH"]["above_200dma"] is True
    mom_ids = [r["id"] for r in out["momentum"]]
    assert "ethereum" in mom_ids and all(r["streak"] >= 3 and r["d20"] > 0 for r in out["momentum"])
    assert out["rs_top"][0]["rs_btc30"] >= out["rs_top"][-1]["rs_btc30"]
    # 두 번째 실행: 이력이 충분하므로 일봉 호출 0, markets 1회만
    n0 = len(cg.calls)
    universe2, hc2, _, calls2 = CB.collect(state, NOW + timedelta(days=1), get=cg, sleep=lambda s: None, log=lambda *a: None)
    assert calls2 == 0 and len(cg.calls) == n0 + 1 and hc2["bitcoin"][0][-1] == "2026-12-08" and len(hc2["bitcoin"][1]) == 367


def test_main_writes_output_and_history(monkeypatch, tmp_path):
    cg = FakeCG()
    docs = tmp_path / "docs"; docs.mkdir()
    monkeypatch.setattr(CB, "OUTPUT_FILE", str(docs / "crypto_breadth.json"))
    monkeypatch.setattr(CB, "DOCS", str(docs))
    monkeypatch.setattr(CB, "_get_json", cg)
    monkeypatch.setattr(CB.time, "sleep", lambda s: None)
    st = {}
    monkeypatch.setattr(CB, "load_state", lambda name: st)
    monkeypatch.setattr(CB, "save_state", lambda name, data: st.update(data) or True)
    assert CB.main() == 0
    out = json.load(open(docs / "crypto_breadth.json", encoding="utf-8"))
    assert out["universe"]["n"] == 62 and out["history"] and out["history"][-1][1] == out["score"] and "xref" in out
    assert out["coins"][0]["id"] == "bitcoin" and out["counts"]["above20"] + out["counts"]["below20"] == 62


def test_collect_budget_and_periodic_save():
    cg = FakeCG()
    t = [0.0]
    saves = []
    state = {}
    u, hc, hv, calls = CB.collect(state, NOW, get=cg, sleep=lambda s: t.__setitem__(0, t[0] + 30.0), log=lambda *a: None,
                                  budget_s=100, save=lambda st: saves.append(len(st["closes"])), clock=lambda: t[0])
    assert 1 <= calls <= 5 and state["deferred_last_run"] >= 55 and saves          # 예산 100초 → 서너 코인만 받고 나머지는 미룸, 중간 저장 호출
    out = CB.analyze(u, hc, hv, TODAY)
    assert out["universe"]["with_history"] == calls                                   # 받은 코인만 이력 보유
    t[0] = 0.0
    _, hc2, _, calls2 = CB.collect(state, NOW, get=cg, sleep=lambda s: t.__setitem__(0, t[0] + 30.0), log=lambda *a: None, budget_s=100, clock=lambda: t[0])
    assert calls2 >= 1 and len(hc2) >= len(hc)                                       # 다음 실행이 이어서 받는다
