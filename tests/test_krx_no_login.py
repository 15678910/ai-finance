"""KRX 수집기는 로그인하지 않는다.

2026-12-25 KRX가 구매 이력 없는 회원 정보를 파기하고 통계를 로그인 없이 열었다. 그런데 수집기는
KRX_ID/KRX_PW가 없거나 로그인이 거부되면 스스로 멈춰 로컬 데이터가 12-24에서 멈췄다.
"""
import os
import re
import sys
import types

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
COLLECTORS = ["kospi_valuation_monitor", "short_interest_monitor", "short_pressure_screener",
              "personal_buy_dist", "stock_financials", "stock_screener"]


class Reached(BaseException):
    """수집 본문까지 도달했다는 표시 (수집기의 except Exception에 잡히지 않게 BaseException)."""


@pytest.fixture
def fake_pykrx(monkeypatch):
    """import 순간의 환경변수를 기록하는 가짜 pykrx. 조회하면 Reached, 로그인하면 실패."""
    seen = {}

    class Stock(types.ModuleType):
        def __getattr__(self, name):
            if name.startswith("get_"):
                def call(*a, **k):
                    raise Reached(name)
                return call
            raise AttributeError(name)

    class Finder:
        def find_spec(self, name, path=None, target=None):
            if name != "pykrx":
                return None
            from importlib.machinery import ModuleSpec
            return ModuleSpec(name, self)

        def create_module(self, spec):
            return types.ModuleType("pykrx")

        def exec_module(self, mod):
            seen["id"], seen["pw"] = os.environ.get("KRX_ID"), os.environ.get("KRX_PW")
            print("KRX 로그인 실패: 환경 변수가 설정되지 않았습니다.")
            mod.stock = Stock("pykrx.stock")
            sys.modules["pykrx.stock"] = mod.stock

    for m in [m for m in sys.modules if m == "pykrx" or m.startswith("pykrx.")]:
        monkeypatch.delitem(sys.modules, m)
    finder = Finder()
    monkeypatch.setattr(sys, "meta_path", [finder] + sys.meta_path)
    yield seen
    for m in ("pykrx", "pykrx.stock"):
        sys.modules.pop(m, None)


def test_load_stock_hides_saved_credentials_from_pykrx(fake_pykrx, monkeypatch, capsys):
    """pykrx는 import할 때 KRX_ID가 있으면 로그인하고 아이디를 출력한다 — 값을 먼저 비운다."""
    monkeypatch.setenv("KRX_ID", "someone")
    monkeypatch.setenv("KRX_PW", "secret")
    from core.krx import load_stock
    load_stock()
    assert fake_pykrx == {"id": None, "pw": None}
    assert "로그인" not in capsys.readouterr().out      # 로그인 실패로 오해할 안내문을 남기지 않는다


@pytest.mark.parametrize("with_creds", [False, True])
@pytest.mark.parametrize("name", COLLECTORS)
def test_collector_reaches_krx_without_login(name, with_creds, fake_pykrx, monkeypatch):
    for k in ("KRX_ID", "KRX_PW"):
        monkeypatch.setenv(k, "x") if with_creds else monkeypatch.delenv(k, raising=False)
    mod = __import__(name)
    entry = mod.from_krx if name == "kospi_valuation_monitor" else mod.main
    with pytest.raises(Reached):
        entry()
    assert fake_pykrx == {"id": None, "pw": None}


def test_no_login_left_in_collectors_or_batch():
    for f in [c + ".py" for c in COLLECTORS] + ["update_kospi_valuation.bat"]:
        with open(os.path.join(ROOT, f), encoding="utf-8") as fh:
            assert not re.search(r"login_krx|krx_login_check|KRX_PW", fh.read()), f


# ── KRX가 다시 접근을 막으면: 옛 파일을 지키고 0이 아닌 코드로 끝나 .bat이 알린다 ──
def test_screener_keeps_old_file_when_a_market_fails(monkeypatch, tmp_path):
    import core.krx
    import stock_screener as ss
    out = tmp_path / "s.json"
    out.write_text("old", encoding="utf-8")

    class Stock:
        def __getattr__(self, name):
            def call(*a, **k):
                raise ValueError("blocked")
            return call
    monkeypatch.setattr(core.krx, "load_stock", lambda: Stock())
    monkeypatch.setattr(ss, "pick_trading_day", lambda *a: ("20261230", None))
    monkeypatch.setattr(ss, "OUTPUT_FILE", str(out))
    assert ss.main() == 1
    assert out.read_text(encoding="utf-8") == "old"


def test_pressure_keeps_old_file_when_balance_is_empty(monkeypatch, tmp_path):
    import short_pressure_screener as sp
    out = tmp_path / "p.json"
    out.write_text("old", encoding="utf-8")
    monkeypatch.setattr(sp, "collect", lambda *a: {
        "asof_vol": "2026-12-30", "asof_bal": None, "vol": {"005930": {"ratio": 1.0}},
        "bal": {}, "vol_top": {}, "errors": [],
        "dates": {"KOSPI": {"vol": "2026-12-30"}, "KOSDAQ": {"vol": "2026-12-30"}}})
    assert sp.run(object(), docs=str(tmp_path), output=str(out)) == 1
    assert out.read_text(encoding="utf-8") == "old"


def test_short_interest_reports_pressure_failure(monkeypatch, tmp_path):
    import pandas as pd
    import core.krx
    import short_interest_monitor as si
    import short_pressure_screener as sp
    idx = pd.to_datetime(["2026-12-24", "2026-12-28"])
    df = pd.DataFrame({"공매도잔고": [1, 2], "상장주식수": [100, 100], "공매도금액": [1, 2],
                       "시가총액": [100, 100], "비중": [1.0, 2.0]}, index=idx)
    stock = types.SimpleNamespace(get_shorting_balance_by_date=lambda *a: df)
    monkeypatch.setattr(core.krx, "load_stock", lambda: stock)
    monkeypatch.setattr(si, "OUTPUT_FILE", str(tmp_path / "i.json"))
    monkeypatch.setattr(sp, "run", lambda *a, **k: 1)
    assert si.main() == 1
    assert (tmp_path / "i.json").exists()


def test_batch_alert_covers_loan_balance():
    """대차잔고 표가 확정됐다 — 수집이 멈추면 다른 수집기처럼 알림이 와야 한다."""
    with open(os.path.join(ROOT, "update_kospi_valuation.bat"), encoding="utf-8") as fh:
        text = fh.read()
    loop = re.search(r"for %%c in \(([^)]*)\)", text).group(1)
    assert "loan_balance_monitor" in loop.split()
    assert text.count("loan_balance_monitor.py") == 1      # 머리말 설명뿐 — 두 번 돌리지 않는다


def test_pykrx_is_imported_only_through_load_stock():
    for f in os.listdir(ROOT):
        if f.endswith(".py"):
            with open(os.path.join(ROOT, f), encoding="utf-8") as fh:
                assert not re.search(r"^\s*(from|import) pykrx", fh.read(), re.M), f
