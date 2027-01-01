"""short_pressure_screener.py — 가짜 pykrx 모듈로 수집·이력·스크리닝 검증 (KRX는 샌드박스에서 막혀 있다)."""

import os
import sys
import json
from datetime import datetime, timezone, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

pd = pytest.importorskip("pandas")
SP = pytest.importorskip("short_pressure_screener")

KST = timezone(timedelta(hours=9))
NOW = datetime(2026, 12, 5, 18, 30, tzinfo=KST)        # 금요일 저녁 — 거래비중은 12-04(T+1), 잔고는 12-03(T+2)


class FakeStock:
    """pykrx.stock 흉내 — 날짜별로 비어 있는 날(휴장)을 섞는다. 호출 횟수를 센다."""
    def __init__(self):
        self.calls = []

    def get_shorting_volume_by_ticker(self, date, market="KOSPI"):
        self.calls.append(("vol", date, market))
        if date != "20261204":
            return pd.DataFrame()
        n = 60 if market == "KOSPI" else 55
        codes = [f"{(1 if market == 'KOSPI' else 2) * 100000 + i:06d}" for i in range(n)]
        data = {"공매도": [1000 + i for i in range(n)], "매수": [10000] * n, "비중": [round(1 + i * 0.5, 2) for i in range(n)]}
        df = pd.DataFrame(data, index=codes)
        if market == "KOSPI":
            df.loc["042700"] = [40000, 100000, 40.0]     # 한미반도체: 거래비중 40% (급증, 합성 최대 30.5%보다 큼)
            df.loc["005930"] = [500, 100000, 0.5]        # 삼성전자: 조용
        return df

    def get_shorting_volume_top50(self, date, market="KOSPI"):
        self.calls.append(("voltop", date, market))
        if market != "KOSPI":
            return pd.DataFrame()
        return pd.DataFrame({"순위": [1, 2], "공매도거래대금": [1, 1], "총거래대금": [5, 5], "공매도비중": [40.0, 12.0],
                             "직전40일거래대금평균": [1, 1], "공매도거래대금증가율": [100.0, 10.0],
                             "직전40일공매도평균비중": [8.0, 11.0], "공매도비중증가율": [150.0, 9.0], "주식종류": ["보통주"] * 2},
                            index=["042700", "100001"])

    def get_shorting_balance_top50(self, date, market="KOSPI"):
        self.calls.append(("bal", date, market))
        if date != "20261203":
            return pd.DataFrame()
        if market == "KOSDAQ":
            codes = [f"{200000 + i:06d}" for i in range(10)]
            return pd.DataFrame({"순위": range(1, 11), "공매도잔고": 100, "상장주식수": 1000, "공매도금액": 1,
                                 "시가총액": 1, "비중": 0.5}, index=codes)
        codes = ["042700", "108490", "999999"] + [f"{100000 + i:06d}" for i in range(10)]
        return pd.DataFrame({"순위": list(range(1, len(codes) + 1)), "공매도잔고": [100] * len(codes), "상장주식수": [1000] * len(codes),
                             "공매도금액": [1] * len(codes), "시가총액": [1] * len(codes),
                             "비중": [7.1, 4.8, 9.9] + [0.5] * 10}, index=codes)

    def get_market_ticker_name(self, code):
        return "장외종목" if code == "999999" else code


def _xref():
    breadth = {"042700": {"code": "042700", "name": "한미반도체", "market": "KOSPI", "mcap_b": 15.0, "close": 150000, "d20": -6.0, "d50": -12.0, "d200": -3.0, "d_end": "2026-12-04"},
               "005930": {"code": "005930", "name": "삼성전자", "market": "KOSPI", "mcap_b": 1100.0, "close": 188800, "d20": -1.4, "d50": -14.0, "d200": -22.0, "d_end": "2026-12-04"},
               "108490": {"code": "108490", "name": "로보티즈", "market": "KOSPI", "mcap_b": 1.2, "close": 50000, "d20": 4.0, "d50": 2.0, "d200": 30.0, "d_end": "2026-12-04"}}
    for i in range(60):
        c = f"{100000 + i:06d}"
        breadth[c] = {"code": c, "name": f"코스피{i}", "market": "KOSPI", "mcap_b": 1.0, "close": 1000, "d20": 1.0, "d50": 1.0, "d200": 1.0, "d_end": "2026-12-04"}
    for i in range(55):
        c = f"{200000 + i:06d}"
        breadth[c] = {"code": c, "name": f"코스닥{i}", "market": "KOSDAQ", "mcap_b": 0.5, "close": 1000, "d20": -1.0, "d50": -1.0, "d200": 1.0, "d_end": "2026-12-04"}
    flows = {"042700": [[f"2026-12-0{d}", -100000, 1000, 150000] for d in (4, 3, 2, 1)] + [["2026-11-28", -50000, 0, 150000]],
             "108490": [[f"2026-12-0{d}", 80000, 1000, 50000] for d in (4, 3, 2, 1)] + [["2026-11-28", 20000, 0, 50000]]}
    charts = {"108490": {"v": [100000] * 20 + [200000] * 5}, "042700": {"v": [100000] * 25}}
    fin = {"042700": {"per": 35.2, "name": "한미반도체"}}
    return {"breadth": breadth, "breadth_d_end": "2026-12-04", "flows": flows, "flows_as_of": "2026-12-04", "charts": charts, "fin": fin}


def test_collect_walks_back_to_trading_day_and_parses_all_tables():
    class NoKosdaqBalance(FakeStock):
        def get_shorting_balance_top50(self, date, market="KOSPI"):
            return super().get_shorting_balance_top50(date, market) if market == "KOSPI" else pd.DataFrame()
    st = NoKosdaqBalance()
    raw = SP.collect(st, NOW)
    assert raw["asof_vol"] == "2026-12-04" and raw["asof_bal"] == "2026-12-03"
    assert raw["vol"]["042700"]["ratio"] == 40.0 and raw["vol"]["042700"]["market"] == "KOSPI"
    assert len(raw["vol"]) == 62 + 55                                      # 코스피 60 + 한미반도체·삼성전자 추가
    assert raw["bal"]["042700"]["ratio"] == 7.1 and raw["bal"]["999999"]["ratio"] == 9.9
    assert raw["vol_top"]["042700"]["avg40"] == 8.0 and raw["vol_top"]["042700"]["chg_pct"] == 150.0
    # 12-05 → 12-04 로 한 번만 거슬러 갔는지 (시장당 거래비중 2회 호출)
    assert [c for c in st.calls if c[0] == "vol" and c[2] == "KOSPI"] == [("vol", "20261205", "KOSPI"), ("vol", "20261204", "KOSPI")]
    assert any("KOSDAQ 잔고상위50" in e for e in raw["errors"])      # 코스닥 잔고는 비어 있음 → 오류 기록, 전체는 계속


def test_history_accumulates_and_averages_need_three_days():
    raw = SP.collect(FakeStock(), NOW)
    state = SP.update_history({}, raw)
    assert state["vol"]["042700"] == [["2026-12-04", 40.0]] and state["asof_bal"] == "2026-12-03"
    state = SP.update_history(state, raw)                                  # 같은 날 재실행 → 중복 없음
    assert len(state["vol"]["042700"]) == 1
    assert SP._avg_prev([3.0, 4.0]) is None and SP._avg_prev([3.0, 4.0, 5.0, 20.0]) == 4.0


def test_screen_pressure_and_cover_lists():
    raw = SP.collect(FakeStock(), NOW)
    state = SP.update_history({}, raw)
    out = SP.screen(raw, state, _xref(), names={"999999": "장외종목"})
    assert out["counts"]["universe"] == 117 and out["counts"]["balance_rows"] == 13 + 10 and out["counts"]["history_days"] == 1
    p = {r["code"]: r for r in out["pressure"]}
    hm = p["042700"]
    # 한미반도체: 거래비중 40% ≥ 40일 평균 8% × 1.5 → 급증, 잔고 7.1%, 20·50일선 아래, 외인 5일 순매도 → 4점
    assert hm["vol_spike"] and hm["score"] == 4 and hm["per"] == 35.2 and hm["frg5"] == -450000
    assert hm["reasons"][0].startswith("거래비중 급증 40.0%")
    assert "005930" not in p                                               # 거래비중 0.5% → 압력 아님
    c = {r["code"]: r for r in out["cover"]}
    rb = c["108490"]                                                       # 로보티즈: 잔고 4.8% + 20일선 위 + 외인 순매수 + 거래량 2× → 4점
    assert rb["score"] == 4 and rb["volume_x"] == 2.0 and "042700" not in c
    assert out["top_balance"][0]["code"] == "999999" and out["top_balance"][0]["name"] == "장외종목"
    assert out["top_volume"][0]["code"] == "042700"
    assert len(out["docs"]["pressure"]) == 5 and out["asof_volume"] == "2026-12-04"


def test_run_writes_output_and_state(tmp_path):
    docs = tmp_path / "docs"; docs.mkdir()
    x = _xref()
    (docs / "market_breadth.json").write_text(json.dumps({"stocks": list(x["breadth"].values())}), encoding="utf-8")
    (docs / "flow_streak_state.json").write_text(json.dumps({"as_of": "2026-12-04", "flows": x["flows"]}), encoding="utf-8")
    (docs / "stock_charts.json").write_text(json.dumps(x["charts"]), encoding="utf-8")
    out_file = docs / "short_pressure.json"
    assert SP.run(FakeStock(), NOW, docs=str(docs), output=str(out_file)) == 0
    out = json.load(open(out_file, encoding="utf-8"))
    assert out["generated_at"].startswith("2026-12-05") and out["counts"]["pressure"] >= 1 and out["xref"]["breadth_d_end"] == "2026-12-04"
    st = json.load(open(docs / "short_pressure_state.json", encoding="utf-8"))
    assert st["asof_vol"] == "2026-12-04" and "042700" in st["bal"]

    class Dead(FakeStock):
        def get_shorting_volume_by_ticker(self, date, market="KOSPI"):
            raise RuntimeError("LOGOUT")
    assert SP.run(Dead(), NOW, docs=str(docs), output=str(out_file)) == 1
    assert json.load(open(out_file, encoding="utf-8"))["generated_at"].startswith("2026-12-05")   # 기존 파일 보존


def test_telegram_summary_sent_once_per_asof(monkeypatch, tmp_path):
    docs = tmp_path / "docs"; docs.mkdir()
    x = _xref()
    (docs / "market_breadth.json").write_text(json.dumps({"stocks": list(x["breadth"].values())}), encoding="utf-8")
    (docs / "flow_streak_state.json").write_text(json.dumps({"as_of": "2026-12-04", "flows": x["flows"]}), encoding="utf-8")
    (docs / "stock_charts.json").write_text(json.dumps(x["charts"]), encoding="utf-8")
    sent = []
    import core
    monkeypatch.setattr(core, "send_message", lambda text: sent.append(text) or True)
    monkeypatch.setattr(core, "get_secret", lambda k: "token")
    out_file = docs / "short_pressure.json"
    assert SP.run(FakeStock(), NOW, docs=str(docs), output=str(out_file)) == 0
    assert len(sent) == 1 and sent[0].startswith("🩳 공매도 압력·숏커버 (거래 2026-12-04") and "한미반도체 4점" in sent[0] and "로보티즈" in sent[0]
    assert json.load(open(docs / "short_pressure_state.json", encoding="utf-8"))["telegram_asof"] == "2026-12-04"
    assert SP.run(FakeStock(), NOW, docs=str(docs), output=str(out_file)) == 0 and len(sent) == 1   # 같은 기준일 재실행 → 재발송 없음
    monkeypatch.setattr(core, "get_secret", lambda k: None)
    assert SP.telegram_text(json.load(open(out_file, encoding="utf-8"))).count("\n") > 5


def test_holiday_table_of_zeros_is_not_a_trading_day():
    """KRX는 휴장일에도 전 종목을 거래량 0으로 채워 돌려준다 (2027-01-01 실제 발생)."""
    import pandas as pd
    codes = [f"{i:06d}" for i in range(60)]
    zero = pd.DataFrame({"공매도": 0, "매수": 0, "비중": 0.0}, index=codes)
    real = pd.DataFrame({"공매도": 0, "매수": 100, "비중": 0.0}, index=codes)
    assert SP.parse_volume_table(zero, "KOSPI") == {}
    assert len(SP.parse_volume_table(real, "KOSPI")) == 60   # 거래는 있고 공매도만 0인 날은 유효


def test_history_drops_holiday_zero_dates_already_saved():
    state = {"vol": {"A": [["2026-12-11", 4.0], ["2026-12-12", 0.0]],
                     "B": [["2026-12-11", 0.0], ["2026-12-12", 0.0]]}}
    raw = {"asof_vol": "2026-12-14", "vol": {"A": {"ratio": 6.0}, "B": {"ratio": 0.0}}}
    vol = SP.update_history(state, raw)["vol"]
    assert vol["A"] == [["2026-12-11", 4.0], ["2026-12-14", 6.0]]
    assert vol["B"] == [["2026-12-11", 0.0], ["2026-12-14", 0.0]]


@pytest.mark.parametrize("method", ["get_shorting_volume_by_ticker", "get_shorting_balance_top50"])
@pytest.mark.parametrize("bad_market", ["KOSPI", "KOSDAQ"])
@pytest.mark.parametrize("mode", ["error", "empty", "older_day"])
def test_run_keeps_old_files_when_one_market_is_incomplete(tmp_path, method, bad_market, mode):
    """한 시장만 실패하거나 다른 날짜로 내려가면 반쪽·섞인 결과를 쓰지 않는다."""
    class Half(FakeStock):
        pass

    def broken(self, date, market="KOSPI"):
        real = getattr(FakeStock, method)
        if market != bad_market:
            return real(self, date, market)
        if mode == "error":
            raise RuntimeError("blocked")
        if mode == "empty":
            return pd.DataFrame()
        good = {"get_shorting_volume_by_ticker": "20261204", "get_shorting_balance_top50": "20261203"}[method]
        older = str(int(good) - 1)                       # 최신일은 실패하고 하루 전만 받아진 경우
        return real(self, good, market) if date == older else pd.DataFrame()
    setattr(Half, method, broken)

    out, state = tmp_path / "short_pressure.json", tmp_path / "short_pressure_state.json"
    out.write_text("{}", encoding="utf-8")
    state.write_text("{}", encoding="utf-8")
    assert SP.run(Half(), NOW, docs=str(tmp_path), output=str(out)) == 1
    assert out.read_text(encoding="utf-8") == "{}" and state.read_text(encoding="utf-8") == "{}"
