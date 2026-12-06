"""loan_balance_monitor.py — 열 역할 추정·종목 파싱·이력·진단 흐름 (가짜 FreeSIS 응답). 협회 사이트는 샌드박스·GitHub 모두 막힘."""

import os
import sys
from datetime import datetime, timezone, timedelta

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import pytest

LB = pytest.importorskip("loan_balance_monitor")
KST = timezone(timedelta(hours=9))
NOW = datetime(2026, 12, 8, 18, 30, tzinfo=KST)


def _rows(n=60, with_korean_header=False):
    rows = []
    for i in range(n):
        code = f"{5930 + i:06d}"
        if with_korean_header:
            rows.append({"일자": "20261208", "종목코드": code, "종목명": f"종목{i}", "체결주수": f"{1000 + i:,}", "상환주수": f"{800 + i:,}", "잔고주수": f"{100000 + i * 10:,}", "잔고금액": f"{5000000 + i:,}"})
        else:
            rows.append({"TMPV1": "20261208", "TMPV2": code, "TMPV3": f"종목{i}", "TMPV4": str(1000 + i), "TMPV5": str(800 + i), "TMPV6": str(100000 + i * 10)})
    return rows


def test_detect_columns_with_and_without_korean_headers():
    m = LB.detect_columns(_rows(with_korean_header=True))
    assert m["code"] == "종목코드" and m["name"] == "종목명" and m["date"] == "일자" and m["balance"] == "잔고주수" and m["balance_confident"]
    m2 = LB.detect_columns(_rows())
    assert m2["code"] == "TMPV2" and m2["name"] == "TMPV3" and m2["date"] == "TMPV1" and m2["balance"] == "TMPV6" and not m2["balance_confident"]   # 가장 큰 숫자 열을 잔고로 추정
    st = LB.parse_stock_rows(_rows(), m2)
    assert len(st) == 60 and st["005930"]["balance"] == 100000 and st["005930"]["name"] == "종목0" and st["005930"]["date"] == "20261208"


def test_history_and_changes():
    state = {}
    for d, mult in (("20261201", 1.0), ("20261202", 1.0), ("20261203", 1.0), ("20261204", 1.0), ("20261205", 1.0), ("20261208", 1.2)):
        stocks = {"005930": {"name": "삼성전자", "balance": int(1000 * mult)}}
        LB.update_history(state, stocks, d)
    st = LB.enrich({"005930": {"name": "삼성전자", "balance": 1200}}, state)
    assert st["005930"]["chg5_pct"] == 20.0 and st["005930"]["chg20_pct"] is None and st["005930"]["series"][-1] == 1200


def test_probe_picks_the_candidate_with_stock_rows(tmp_path):
    def fetch(obj, frm, to):
        if obj == "STATSCU0100000080BO":
            return {"ds1": _rows(80)}
        if obj == "STATSCU0100000070BO":
            return {"ds1": [{"TMPV1": "20261208", "TMPV2": "123456789"}]}        # 시장 합계 — 종목 표 아님
        raise RuntimeError("HTTP Error 500")
    stocks, mapping, probe, used = LB.probe_and_collect(NOW, fetch=fetch, log=lambda *a: None)
    assert used == "STATSCU0100000080BO" and len(stocks) == 80 and mapping["balance"] == "TMPV6"
    recs = {r["obj"]: r for r in probe["candidates"]}
    assert recs["STATSCU0100000090BO"]["ok"] is False and "500" in recs["STATSCU0100000090BO"]["error"]
    assert recs["STATSCU0100000070BO"]["parsed_stocks"] == 0 and recs["STATSCU0100000080BO"]["sample"][0]["TMPV2"] == "005930"
    none, _, probe2, used2 = LB.probe_and_collect(NOW, fetch=lambda *a: {"ds1": []}, log=lambda *a: None)
    assert none == {} and used2 is None and all(r["n_rows"] == 0 for r in probe2["candidates"])
