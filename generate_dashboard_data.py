"""
generate_dashboard_data.py
일일 분석 결과를 읽어 웹 대시보드용 docs/data.json을 생성합니다.

Usage:
    python generate_dashboard_data.py
    python generate_dashboard_data.py --date 20260322
    python generate_dashboard_data.py --date 20260322 --daily-dir output/daily/20260322
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime
from glob import glob

from commentary_engine import generate_commentary

# ---------------------------------------------------------------------------
# 헤드라인 번역 (Google Translate API)
# ---------------------------------------------------------------------------

try:
    from geopolitical_analyzer import translate_headline
except ImportError:
    def translate_headline(title):
        return title  # fallback if import fails


# ---------------------------------------------------------------------------
# 상수 / 기본값
# ---------------------------------------------------------------------------

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))


def _mcap_trillion_usd(raw_mcap, is_krw: bool, fx):
    """yfinance marketCap(상장 통화 그대로) → '조 달러'.

    한국 종목은 USD/KRW 로 나눈다. 시총을 쓰는 곳이 두 군데(트리맵 수집·10.14 가격
    최신화)라 규칙을 한 함수로 모은다 — 2026-09-20 실측에서 트리맵이 환산한 값을
    최신화 단계가 원화로 다시 덮어써 삼성전자가 1713.87조$ 로 찍혔다.
    환율이 없으면 원화 값을 그대로 내보내는 대신 None 을 돌려 호출부가 덮어쓰기를
    건너뛰게 한다 — 단위가 섞이는 것보다 예전 값이 남는 쪽이 낫다.
    """
    try:
        m = float(raw_mcap)
    except (TypeError, ValueError):
        return None
    if m <= 0:
        return None
    if is_krw:
        try:
            fx = float(fx)
        except (TypeError, ValueError):
            return None
        if fx <= 0:
            return None
        m = m / fx
    return round(m / 1e12, 3)   # 3자리: 소형코인 0.0 방지

FALLBACK_NAME_TO_TICKER = {
    "삼성전자": "005930",
    "SK하이닉스": "000660",
    "네이버": "035420",
    "카카오": "035720",
    "한화에어로스페이스": "012450",
    "LIG넥스원": "079550",
    "현대로템": "064350",
    "LG에너지솔루션": "373220",
    "삼성SDI": "006400",
    "에코프로비엠": "247540",
    "비트코인": "BTC-USD",
    "이더리움": "ETH-USD",
    "리플": "XRP-USD",
}

# sectors.json의 섹터 키 → 실제 서브디렉터리 이름 매핑
SECTOR_DIR_MAP = {
    "IT/반도체": "IT_반도체",
    "에너지": "에너지",
    "방산": "방산",
    "배터리/2차전지": "배터리_2차전지",
    "바이오/헬스케어": "바이오_헬스케어",
    "미국 빅테크": "미국_빅테크",
    "암호화폐": "암호화폐",
}

# ---------------------------------------------------------------------------
# 헬퍼: sectors.json 로드 → name_to_ticker 딕셔너리 생성
# ---------------------------------------------------------------------------

def load_name_to_ticker(config_path: str) -> dict:
    """sectors.json을 읽어 {한국어이름: ticker} 딕셔너리를 반환합니다."""
    mapping = {}
    try:
        with open(config_path, encoding="utf-8") as f:
            data = json.load(f)

        sectors_data = data.get("sectors", data)

        for sector_key, sector_val in sectors_data.items():
            tickers = sector_val.get("tickers", {})
            for ticker, kor_name in tickers.items():
                mapping[kor_name] = ticker

        print(f"[INFO] sectors.json 로드 완료: {len(mapping)}개 종목 매핑")
    except FileNotFoundError:
        print(f"[WARN] sectors.json 없음: {config_path} → fallback 매핑 사용")
    except Exception as e:
        print(f"[WARN] sectors.json 로드 실패 ({e}) → fallback 매핑 사용")

    if not mapping:
        mapping = FALLBACK_NAME_TO_TICKER.copy()

    return mapping


# ---------------------------------------------------------------------------
# 헬퍼: 종합요약 텍스트 파싱
# ---------------------------------------------------------------------------

def parse_summary_txt(filepath: str) -> dict:
    """종합요약_{date}.txt를 파싱해 매크로 정보와 섹터별 종목 데이터를 반환합니다."""
    result = {
        "date": "",
        "generated_at": "",
        "macro": {},
        "sectors": [],
    }

    try:
        with open(filepath, encoding="utf-8") as f:
            text = f.read()
    except FileNotFoundError:
        print(f"[ERROR] 종합요약 파일 없음: {filepath}")
        return result
    except Exception as e:
        print(f"[ERROR] 종합요약 파일 읽기 실패: {e}")
        return result

    lines = text.splitlines()

    # --- 날짜 파싱 (첫 줄) ---
    date_match = re.search(r"\((\d{4}-\d{2}-\d{2})\)", lines[0] if lines else "")
    if date_match:
        result["date"] = date_match.group(1)

    # --- 생성 시각 파싱 ---
    gen_match = re.search(r"\[생성 시각\]\s*(.+)", text)
    if gen_match:
        result["generated_at"] = gen_match.group(1).strip()

    # --- 매크로 환경 파싱 ---
    macro = {}
    cycle_m = re.search(r"경기 사이클:\s*(.+)", text)
    rate_m = re.search(r"금리:\s*([^\s(]+)(?:\s*\(FFR\s*([\d.]+%)\))?", text)
    infl_m = re.search(r"인플레이션:\s*(.+?)\s*\(CPI\s*([\d.]+%)\)", text)
    if not infl_m:
        infl_m = re.search(r"인플레이션:\s*([^\n]+)", text)

    if cycle_m:
        macro["cycle"] = cycle_m.group(1).strip()
    if rate_m:
        macro["rate"] = rate_m.group(1).strip()
        macro["ffr"] = rate_m.group(2).strip() if rate_m.group(2) else "N/A"
    if infl_m:
        macro["inflation"] = infl_m.group(1).strip()
        try:
            macro["cpi"] = infl_m.group(2).strip() if (infl_m.lastindex or 0) >= 2 and infl_m.group(2) else "N/A"
        except (IndexError, AttributeError):
            macro["cpi"] = "N/A"

    result["macro"] = macro

    # --- 섹터별 요약 파싱 ---
    sectors = []
    current_sector = None

    in_sector_block = False
    for line in lines:
        stripped = line.strip()

        if stripped == "[섹터별 요약]":
            in_sector_block = True
            continue

        if not in_sector_block:
            continue

        if stripped.startswith("[생성 시각]"):
            break

        if not stripped:
            continue

        if re.match(r"^[^\s].+:$", stripped):
            sector_name = stripped.rstrip(":")
            current_sector = {"name": sector_name, "stocks": []}
            sectors.append(current_sector)
            continue

        # 1순위: 심리: 라벨(점수) 형식
        stock_m = re.match(
            r"^(.+?)\s*-\s*레짐:\s*(.+?)\s*/\s*심리:\s*(.+?)\(([+-]?[\d.]+)\)\s*$",
            stripped,
        )
        if stock_m and current_sector is not None:
            name = stock_m.group(1).strip()
            regime = stock_m.group(2).strip()
            sentiment_label = stock_m.group(3).strip()
            score_raw = stock_m.group(4).strip()
            score_str = score_raw if score_raw.startswith(("+", "-")) else f"+{score_raw}"
            current_sector["stocks"].append(
                {
                    "name": name,
                    "regime": regime,
                    "sentiment_label": sentiment_label,
                    "sentiment_score": score_str,
                }
            )
            continue

        # 2순위: 심리: N/A 또는 다른 형식 (점수 없음)
        stock_m_na = re.match(
            r"^(.+?)\s*-\s*레짐:\s*(.+?)\s*/\s*심리:\s*(.+?)\s*$",
            stripped,
        )
        if stock_m_na and current_sector is not None:
            name = stock_m_na.group(1).strip()
            regime = stock_m_na.group(2).strip()
            sentiment_label = stock_m_na.group(3).strip()
            current_sector["stocks"].append(
                {
                    "name": name,
                    "regime": regime,
                    "sentiment_label": sentiment_label,
                    "sentiment_score": "N/A",
                }
            )

    result["sectors"] = sectors
    return result


# ---------------------------------------------------------------------------
# 헬퍼: metrics.json 파싱
# ---------------------------------------------------------------------------

def load_metrics(metrics_path: str) -> dict:
    """티커_metrics.json 파일을 읽어 필요한 필드만 추출합니다."""
    defaults = {
        "price": None,
        "market_cap": None,
        "per": "N/A",
        "forward_per": None,
        "roe": None,
        "revenue_growth": None,
        "high_52w": None,
        "low_52w": None,
    }
    try:
        with open(metrics_path, encoding="utf-8") as f:
            data = json.load(f)
    except Exception as e:
        print(f"[WARN] metrics.json 읽기 실패 ({metrics_path}): {e}")
        return defaults

    def _val(key, fallback=None):
        v = data.get(key, fallback)
        return v if v not in (None, "", "N/A") else fallback

    # 시가총액: metrics.json은 억원 단위 → 조원으로 변환 (yfinance 경로와 단위 통일)
    _cap_eok = _val("시가총액(억)")
    _cap_jo = round(_cap_eok / 10_000, 1) if isinstance(_cap_eok, (int, float)) and _cap_eok > 0 else None

    return {
        "price": _val("현재주가"),
        "market_cap": _cap_jo,
        "per": data.get("PER", "N/A"),
        "forward_per": _val("Forward PER"),
        "roe": _val("ROE(%)"),
        "revenue_growth": _val("매출성장률(%)"),
        "high_52w": _val("52주최고"),
        "low_52w": _val("52주최저"),
    }


# ---------------------------------------------------------------------------
# 헬퍼: daily_dir에서 티커→metrics 경로 인덱스 빌드
# ---------------------------------------------------------------------------

def build_ticker_metrics_index(daily_dir: str) -> dict:
    """
    daily_dir 하위 모든 서브디렉터리를 스캔해 {ticker: metrics_path} 딕셔너리를 반환합니다.
    파일명 패턴: {ticker}_metrics.json
    """
    index = {}
    try:
        for entry in os.scandir(daily_dir):
            if not entry.is_dir():
                continue
            subdir = entry.path
            pattern = os.path.join(subdir, "*_metrics.json")
            for fpath in glob(pattern):
                fname = os.path.basename(fpath)
                ticker = fname.replace("_metrics.json", "")
                index[ticker] = fpath
    except Exception as e:
        print(f"[WARN] metrics 인덱스 빌드 실패: {e}")
    print(f"[INFO] metrics 인덱스: {len(index)}개 티커 발견")
    return index


# ---------------------------------------------------------------------------
# 헬퍼: Excel 셀에서 숫자 추출
# ---------------------------------------------------------------------------

def _to_float(val, default=None):
    """셀 값을 float으로 변환. 문자열에서 숫자 부분만 추출."""
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        # "3.64%", "+2.40", "-0.10%p", "31442.48십억$" 등에서 숫자 추출
        cleaned = val.replace(",", "").replace("%", "").replace("p", "").replace("십억$", "").replace("$", "")
        cleaned = cleaned.strip()
        try:
            return float(cleaned)
        except ValueError:
            return default
    return default


def _to_str(val, default="N/A"):
    """셀 값을 문자열로 변환."""
    if val is None:
        return default
    return str(val).strip()


def _find_cell_by_label(ws, label, search_col=2, value_col=3, max_row=50):
    """시트에서 특정 라벨을 찾아 인접 셀 값을 반환합니다."""
    for r in range(1, min(ws.max_row + 1, max_row + 1)):
        cell_val = ws.cell(r, search_col).value
        if cell_val and str(cell_val).strip() == label:
            return ws.cell(r, value_col).value
    return None


def _find_row_by_label(ws, label, search_col=2, max_row=50):
    """시트에서 특정 라벨이 있는 행 번호를 반환합니다."""
    for r in range(1, min(ws.max_row + 1, max_row + 1)):
        cell_val = ws.cell(r, search_col).value
        if cell_val and label in str(cell_val).strip():
            return r
    return None


# ---------------------------------------------------------------------------
# 매크로 상세 데이터 추출 (macro_detail)
# ---------------------------------------------------------------------------

def extract_macro_detail(daily_dir: str, date_str: str) -> dict:
    """매크로분석 Excel에서 상세 매크로 데이터를 추출합니다."""
    result = {
        "ffr": {"current": None, "3m_ago": None, "6m_ago": None, "1y_ago": None, "trend": "N/A"},
        "unemployment": {"current": None, "change_3m": None, "trend": "N/A"},
        "gdp": {"current": None, "change_3m": None, "trend": "N/A"},
        "vix": {"current": None, "change_3m": None, "trend": "N/A"},
        "yield_curve": {"spread_10y2y": None, "status": "N/A", "trend": "N/A"},
        "breakeven_inflation_10y": None,
        "cpi_yoy": None,
        "real_rate": None,
        "inflation_status": "N/A",
        "inflation_risk": "N/A",
        "rate_cycle": {"stage": "N/A", "description": "N/A"},
        "economic_cycle": {"stage": "N/A", "score": None, "description": "N/A"},
        "key_signals": [],
        "dollar_index": {"current": None, "trend": "N/A"},
        "treasury_10y": {"current": None, "trend": "N/A"},
        "treasury_2y": {"current": None, "trend": "N/A"},
        "asset_outlook": [],
        "fomc": {},
    }

    macro_path = os.path.join(daily_dir, "macro", f"매크로분석_{date_str}.xlsx")
    if not os.path.exists(macro_path):
        print(f"[WARN] 매크로분석 파일 없음: {macro_path}")
        return result

    try:
        import openpyxl
        wb = openpyxl.load_workbook(macro_path, data_only=True)
    except Exception as e:
        print(f"[WARN] 매크로분석 Excel 로드 실패: {e}")
        return result

    # --- Sheet 1: 매크로 대시보드 ---
    try:
        ws = wb["매크로 대시보드"]
        # Row 7~16: 지표 데이터 (B=지표명, C=현재값, D=3개월전, E=6개월전, F=1년전, G=3M변화, H=추세)
        indicators = {}
        for r in range(7, ws.max_row + 1):
            label = _to_str(ws.cell(r, 2).value, "")
            if not label:
                continue
            indicators[label] = {
                "current": ws.cell(r, 3).value,
                "3m": ws.cell(r, 4).value,
                "6m": ws.cell(r, 5).value,
                "1y": ws.cell(r, 6).value,
                "change": _to_str(ws.cell(r, 7).value, ""),
                "trend": _to_str(ws.cell(r, 8).value, "N/A"),
            }

        if "기준금리(FFR)" in indicators:
            d = indicators["기준금리(FFR)"]
            result["ffr"] = {
                "current": _to_float(d["current"]),
                "3m_ago": _to_float(d["3m"]),
                "6m_ago": _to_float(d["6m"]),
                "1y_ago": _to_float(d["1y"]),
                "trend": d["trend"],
            }

        if "실업률" in indicators:
            d = indicators["실업률"]
            result["unemployment"] = {
                "current": _to_float(d["current"]),
                "change_3m": _to_str(d["change"]),
                "trend": d["trend"],
            }

        if "실질GDP" in indicators:
            d = indicators["실질GDP"]
            result["gdp"] = {
                "current": _to_float(d["current"]),
                "change_3m": _to_str(d["change"]),
                "trend": d["trend"],
            }

        if "VIX지수" in indicators:
            d = indicators["VIX지수"]
            result["vix"] = {
                "current": _to_float(d["current"]),
                "change_3m": _to_str(d["change"]),
                "trend": d["trend"],
            }

        if "장단기금리차(10Y-2Y)" in indicators:
            d = indicators["장단기금리차(10Y-2Y)"]
            result["yield_curve"]["spread_10y2y"] = _to_float(d["current"])
            result["yield_curve"]["trend"] = d["trend"]

        if "기대인플레이션(10Y)" in indicators:
            d = indicators["기대인플레이션(10Y)"]
            result["breakeven_inflation_10y"] = _to_float(d["current"])

        if "10년국채금리" in indicators:
            d = indicators["10년국채금리"]
            result["treasury_10y"] = {
                "current": _to_float(d["current"]),
                "trend": d["trend"],
            }

        if "2년국채금리" in indicators:
            d = indicators["2년국채금리"]
            result["treasury_2y"] = {
                "current": _to_float(d["current"]),
                "trend": d["trend"],
            }

        if "달러인덱스(TWI)" in indicators:
            d = indicators["달러인덱스(TWI)"]
            result["dollar_index"] = {
                "current": _to_float(d["current"]),
                "trend": d["trend"],
            }
    except Exception as e:
        print(f"[WARN] 매크로 대시보드 시트 파싱 실패: {e}")

    # --- Sheet 2: 금리-인플레이션 ---
    try:
        ws2 = wb["금리-인플레이션"]
        rate_cycle_stage = _find_cell_by_label(ws2, "금리 사이클 단계")
        rate_cycle_desc = _find_cell_by_label(ws2, "사이클 설명")
        yield_status = _find_cell_by_label(ws2, "수익률 곡선 상태")
        cpi_yoy = _find_cell_by_label(ws2, "CPI 전년비 변화율 (YoY)")
        real_rate = _find_cell_by_label(ws2, "실질금리 (FFR - 기대인플레)")
        inflation_status = _find_cell_by_label(ws2, "인플레이션 상태")
        inflation_risk = _find_cell_by_label(ws2, "인플레이션 리스크")

        result["rate_cycle"] = {
            "stage": _to_str(rate_cycle_stage),
            "description": _to_str(rate_cycle_desc),
        }
        result["yield_curve"]["status"] = _to_str(yield_status)
        result["cpi_yoy"] = _to_str(cpi_yoy)
        result["real_rate"] = _to_str(real_rate)
        result["inflation_status"] = _to_str(inflation_status)
        result["inflation_risk"] = _to_str(inflation_risk)
    except Exception as e:
        print(f"[WARN] 금리-인플레이션 시트 파싱 실패: {e}")

    # --- Sheet 3: 경기 사이클 ---
    try:
        ws3 = wb["경기 사이클"]
        cycle_stage = _find_cell_by_label(ws3, "현재 경기 단계")
        cycle_score = _find_cell_by_label(ws3, "종합 점수")
        cycle_desc = _find_cell_by_label(ws3, "단계 설명")

        result["economic_cycle"] = {
            "stage": _to_str(cycle_stage),
            "score": _to_str(cycle_score),
            "description": _to_str(cycle_desc),
        }

        # 핵심 경기 신호 (rows after 신호/해석 header)
        signals = []
        # Find the exact header row where B="신호" and C="해석"
        signal_header_row = None
        for r in range(1, ws3.max_row + 1):
            b_val = ws3.cell(r, 2).value
            c_val = ws3.cell(r, 3).value
            if b_val and str(b_val).strip() == "신호" and c_val and "해석" in str(c_val):
                signal_header_row = r
                break
        if signal_header_row:
            for r in range(signal_header_row + 1, min(ws3.max_row + 1, signal_header_row + 20)):
                sig = ws3.cell(r, 2).value
                interp = ws3.cell(r, 3).value
                direction = ws3.cell(r, 4).value
                if not sig:
                    break
                signals.append({
                    "signal": _to_str(sig),
                    "interpretation": _to_str(interp),
                    "direction": _to_str(direction, "neutral"),
                })
        result["key_signals"] = signals
    except Exception as e:
        print(f"[WARN] 경기 사이클 시트 파싱 실패: {e}")

    # --- Sheet 4: 자산별 전망 ---
    try:
        ws4 = wb["자산별 전망"]
        outlooks = []
        # Find the exact header row where B="자산 클래스" (not "자산 클래스별 전망")
        header_row = None
        for r in range(1, ws4.max_row + 1):
            b_val = ws4.cell(r, 2).value
            if b_val and str(b_val).strip() == "자산 클래스":
                header_row = r
                break
        if header_row:
            for r in range(header_row + 1, ws4.max_row + 1):
                asset = ws4.cell(r, 2).value
                if not asset or str(asset).startswith("*"):
                    break
                outlooks.append({
                    "asset": _to_str(asset),
                    "outlook": _to_str(ws4.cell(r, 3).value),
                    "strategy": _to_str(ws4.cell(r, 4).value),
                    "risk": _to_str(ws4.cell(r, 5).value),
                })
        result["asset_outlook"] = outlooks
    except Exception as e:
        print(f"[WARN] 자산별 전망 시트 파싱 실패: {e}")

    # --- Sheet 5: FOMC 분석 ---
    try:
        ws5 = wb["FOMC 분석"]

        # 현재 금리 정보 (label-based lookup)
        target_upper_raw = _find_cell_by_label(ws5, "FF목표금리 상단 (DFEDTARU)", max_row=60)
        target_lower_raw = _find_cell_by_label(ws5, "FF목표금리 하단 (DFEDTARL)", max_row=60)
        effective_raw = _find_cell_by_label(ws5, "실효 연방기금금리 (FEDFUNDS)", max_row=60)
        market_exp_raw = _find_cell_by_label(ws5, "시장 금리 기대", max_row=60)

        # 다음 회의 정보
        next_meeting_raw = _find_cell_by_label(ws5, "다음 FOMC 결정일", max_row=60)
        dday_raw = _find_cell_by_label(ws5, "D-day (남은 일수)", max_row=60)

        # 시장 기대: "동결 (Hold)" → "hold", "인하 기대 (Cut Expected)" → "cut", "인상 기대 (Hike Expected)" → "hike"
        market_exp_str = _to_str(market_exp_raw, "")
        if "Cut" in market_exp_str or "인하" in market_exp_str:
            market_expectation = "cut"
        elif "Hike" in market_exp_str or "인상" in market_exp_str:
            market_expectation = "hike"
        else:
            market_expectation = "hold"

        # D-day 숫자 추출: "D-7" → 7
        days_until = None
        dday_str = _to_str(dday_raw, "")
        dday_match = re.search(r"D-(\d+)", dday_str)
        if dday_match:
            days_until = int(dday_match.group(1))

        # 최근 금리 결정 이력: 헤더 행("결정월") 찾아서 그 다음 행부터 파싱
        recent_decisions = []
        decision_header_row = None
        for r in range(1, ws5.max_row + 1):
            b_val = ws5.cell(r, 2).value
            if b_val and str(b_val).strip() == "결정월":
                decision_header_row = r
                break
        if decision_header_row:
            for r in range(decision_header_row + 1, min(ws5.max_row + 1, decision_header_row + 20)):
                date_val = ws5.cell(r, 2).value
                if not date_val:
                    break
                rate_val = ws5.cell(r, 3).value
                change_val = ws5.cell(r, 4).value
                action_val = ws5.cell(r, 5).value
                recent_decisions.append({
                    "date": _to_str(date_val),
                    "rate": _to_str(rate_val),
                    "change": _to_str(change_val),
                    "direction": _to_str(action_val),
                })

        result["fomc"] = {
            "next_meeting": _to_str(next_meeting_raw),
            "days_until": days_until,
            "target_upper": _to_float(target_upper_raw),
            "target_lower": _to_float(target_lower_raw),
            "effective_rate": _to_float(effective_raw),
            "market_expectation": market_expectation,
            "recent_decisions": recent_decisions,
        }
    except Exception as e:
        print(f"[WARN] FOMC 분석 시트 파싱 실패: {e}")

    wb.close()
    print(f"[INFO] 매크로 상세 데이터 추출 완료")
    return result


# ---------------------------------------------------------------------------
# 지정학 리스크 데이터 추출 (geopolitical)
# ---------------------------------------------------------------------------

def extract_geopolitical(daily_dir: str, date_str: str) -> dict:
    """지정학리스크 Excel에서 리스크 데이터를 추출합니다."""
    result = {
        "risk_score": None,
        "risk_level": "N/A",
        "summary": "",
        "categories": [],
        "safe_haven_assets": [],
        "top_news": [],
    }

    geo_path = os.path.join(daily_dir, "macro", f"지정학리스크_{date_str}.xlsx")
    if not os.path.exists(geo_path):
        print(f"[WARN] 지정학리스크 파일 없음: {geo_path}")
        return result

    try:
        import openpyxl
        wb = openpyxl.load_workbook(geo_path, data_only=True)
    except Exception as e:
        print(f"[WARN] 지정학리스크 Excel 로드 실패: {e}")
        return result

    # --- Sheet 1: 리스크 대시보드 ---
    try:
        ws = wb["리스크 대시보드"]

        # Row 6: [주의]  57.1/100 - parse score and level
        thermometer = _to_str(ws.cell(6, 2).value, "")
        level_m = re.match(r"\[(.+?)\]\s+([\d.]+)/100", thermometer)
        if level_m:
            result["risk_level"] = level_m.group(1)
            result["risk_score"] = _to_float(level_m.group(2))

        # Safe-Haven assets: rows 11-17 (B=자산, C=현재가, D=1주변화, E=1월변화, F=시그널)
        assets = []
        for r in range(11, ws.max_row + 1):
            asset_name = ws.cell(r, 2).value
            if not asset_name:
                break
            price = ws.cell(r, 3).value
            week_change = _to_str(ws.cell(r, 4).value, "")
            month_change = _to_str(ws.cell(r, 5).value, "")
            signal = _to_str(ws.cell(r, 6).value, "")
            assets.append({
                "name": _to_str(asset_name),
                "current_value": _to_float(price),
                "week_change": week_change,
                "month_change": month_change,
                "signal": signal,
            })
        result["safe_haven_assets"] = assets

        # Row 20: 종합 판단 text
        summary_text = _to_str(ws.cell(20, 2).value, "")
        result["summary"] = summary_text
    except Exception as e:
        print(f"[WARN] 리스크 대시보드 시트 파싱 실패: {e}")

    # --- Sheet 2: 리스크 카테고리 분석 ---
    try:
        ws2 = wb["리스크 카테고리 분석"]
        categories = []
        # Rows 6-11: B=카테고리, C=리스크점수, D=관련뉴스, E=핵심뉴스, F=영향섹터
        for r in range(6, ws2.max_row + 1):
            cat_name = ws2.cell(r, 2).value
            if not cat_name:
                break
            score = _to_float(ws2.cell(r, 3).value, 0)
            news_count = _to_str(ws2.cell(r, 4).value, "0건")
            key_news = _to_str(ws2.cell(r, 5).value, "")
            affected_sectors = _to_str(ws2.cell(r, 6).value, "")
            categories.append({
                "category": _to_str(cat_name),
                "score": score,
                "news_count": news_count,
                "key_news": key_news,
                "affected_sectors": affected_sectors,
            })
        result["categories"] = categories
    except Exception as e:
        print(f"[WARN] 리스크 카테고리 시트 파싱 실패: {e}")

    # --- Sheet 3: 주요 뉴스 (top 5) ---
    try:
        ws3 = wb["주요 뉴스"]
        news = []
        for r in range(6, min(ws3.max_row + 1, 11)):  # top 5
            date_val = ws3.cell(r, 2).value
            title = ws3.cell(r, 3).value
            if not title:
                break
            source = _to_str(ws3.cell(r, 4).value, "")
            category = _to_str(ws3.cell(r, 5).value, "")
            risk_score = _to_float(ws3.cell(r, 6).value, 0)
            # col 7: 한글제목, col 8: 링크 (신규 컬럼 - 구버전 파일 호환)
            title_kr_val = ws3.cell(r, 7).value
            link_val = ws3.cell(r, 8).value
            title_str = _to_str(title)
            title_kr = _to_str(title_kr_val, "") if title_kr_val else translate_headline(title_str)
            news.append({
                "date": _to_str(date_val),
                "title": title_str,
                "title_kr": title_kr,
                "link": _to_str(link_val, "") if link_val else "",
                "source": source,
                "category": category,
                "risk_score": risk_score,
            })
        result["top_news"] = news
    except Exception as e:
        print(f"[WARN] 주요 뉴스 시트 파싱 실패: {e}")

    wb.close()
    print(f"[INFO] 지정학 리스크 데이터 추출 완료")
    return result


# ---------------------------------------------------------------------------
# 포트폴리오 데이터 추출 (portfolios)
# ---------------------------------------------------------------------------

def extract_portfolios(daily_dir: str, date_str: str) -> dict:
    """포트폴리오 Excel 파일들에서 섹터별 포트폴리오 데이터를 추출합니다."""
    result = {
        "sectors": [],
        "best_sector": None,
        "worst_sector": None,
    }

    portfolio_dir = os.path.join(daily_dir, "포트폴리오")
    if not os.path.isdir(portfolio_dir):
        print(f"[WARN] 포트폴리오 디렉터리 없음: {portfolio_dir}")
        return result

    try:
        import openpyxl
    except ImportError:
        print(f"[WARN] openpyxl 미설치")
        return result

    portfolio_files = glob(os.path.join(portfolio_dir, f"*_포트폴리오_{date_str}.xlsx"))
    if not portfolio_files:
        print(f"[WARN] 포트폴리오 파일 없음: {portfolio_dir}")
        return result

    best_sharpe = -999
    worst_sharpe = 999
    best_name = None
    worst_name = None

    for pf_path in sorted(portfolio_files):
        fname = os.path.basename(pf_path)
        # Extract sector name: "IT_반도체_포트폴리오_20260323.xlsx" → "IT_반도체"
        sector_name = fname.replace(f"_포트폴리오_{date_str}.xlsx", "")

        try:
            wb = openpyxl.load_workbook(pf_path, data_only=True)
        except Exception as e:
            print(f"[WARN] 포트폴리오 Excel 로드 실패 ({fname}): {e}")
            continue

        sector_data = {
            "name": sector_name,
            "sharpe_ratio": None,
            "annual_return": None,
            "annual_volatility": None,
            "sortino_ratio": None,
            "max_drawdown": None,
            "cumulative_return": None,
            "beta": None,
            "var_95": None,
            "var_99": None,
            "cvar_95": None,
            "allocations": {
                "aggressive": {},
                "balanced": {},
                "stable": {},
            },
            "assets": [],
            "benchmarks": None,
        }

        # --- Sheet: 포트폴리오 요약 ---
        try:
            ws = wb["포트폴리오 요약"]

            # Portfolio performance metrics
            sector_data["annual_return"] = _to_str(_find_cell_by_label(ws, "연간 수익률"))
            sector_data["annual_volatility"] = _to_str(_find_cell_by_label(ws, "연간 변동성"))

            sharpe_val = _find_cell_by_label(ws, "Sharpe Ratio")
            sector_data["sharpe_ratio"] = _to_float(sharpe_val)

            sortino_val = _find_cell_by_label(ws, "Sortino Ratio")
            sector_data["sortino_ratio"] = _to_float(sortino_val)

            sector_data["cumulative_return"] = _to_str(_find_cell_by_label(ws, "누적 수익률"))
            sector_data["max_drawdown"] = _to_str(_find_cell_by_label(ws, "최대 낙폭(MDD)"))

            # Risk metrics
            sector_data["var_95"] = _to_str(_find_cell_by_label(ws, "VaR(95%)"))
            sector_data["var_99"] = _to_str(_find_cell_by_label(ws, "VaR(99%)"))
            sector_data["cvar_95"] = _to_str(_find_cell_by_label(ws, "CVaR(95%)"))
            sector_data["beta"] = _to_float(_find_cell_by_label(ws, "Beta"))

            # Asset list (rows 7+ until empty)
            assets = []
            for r in range(7, ws.max_row + 1):
                asset_name = ws.cell(r, 2).value
                if not asset_name or asset_name in ("포트폴리오 성과", "포트폴리오 비교", "핵심 리스크 지표"):
                    if asset_name and asset_name != ws.cell(7, 2).value:
                        break
                    if not asset_name:
                        break
                ticker = _to_str(ws.cell(r, 3).value, "")
                weight = _to_str(ws.cell(r, 4).value, "")
                if ticker and "." in ticker:  # looks like a ticker
                    assets.append({
                        "name": _to_str(asset_name),
                        "ticker": ticker,
                        "weight": weight,
                    })
            sector_data["assets"] = assets
        except Exception as e:
            print(f"[WARN] 포트폴리오 요약 시트 파싱 실패 ({sector_name}): {e}")

        # --- Sheet: 벤치마크 비교 ---
        try:
            ws_bm = wb["벤치마크 비교"]
            benchmarks = {}
            label_to_key = {
                "연간 수익률(%)": "annual_return",
                "Sharpe Ratio": "sharpe",
                "최대 낙폭(MDD%)": "max_drawdown",
            }
            # Columns: B=지표, C=현재 포트폴리오, D=Buy & Hold, E=SMA200 전략
            for r in range(1, ws_bm.max_row + 1):
                label = _to_str(ws_bm.cell(r, 2).value, "")
                if label in label_to_key:
                    key = label_to_key[label]
                    bh_val = _to_str(ws_bm.cell(r, 4).value, "")
                    sma_val = _to_str(ws_bm.cell(r, 5).value, "")
                    benchmarks.setdefault("buy_hold", {})[key] = bh_val
                    benchmarks.setdefault("sma200", {})[key] = sma_val
            if benchmarks:
                sector_data["benchmarks"] = benchmarks
        except Exception:
            pass  # 벤치마크 시트 없으면 조용히 무시

        # --- Sheet: 최적화 결과 ---
        try:
            ws_opt = wb["최적화 결과"]
            # Row 6: header with asset names in C6, D6, E6, ...
            # Row 7: 현재 weights
            # Row 8: 공격형 (aggressive)
            # Row 9: 균형형 (balanced)
            # Row 10: 안정형 (stable)

            # Get asset column headers
            asset_cols = {}
            for c in range(3, ws_opt.max_column + 1):
                header = ws_opt.cell(6, c).value
                if header and header not in ("수익률", "변동성", "Sharpe", "VaR(95%)"):
                    asset_cols[c] = _to_str(header)
                elif header in ("수익률", "변동성", "Sharpe", "VaR(95%)"):
                    break

            type_map = {
                8: "aggressive",
                9: "balanced",
                10: "stable",
            }

            for row_num, alloc_type in type_map.items():
                type_label = ws_opt.cell(row_num, 2).value
                if not type_label:
                    continue
                weights = {}
                for c, asset_name in asset_cols.items():
                    w = _to_str(ws_opt.cell(row_num, c).value, "0%")
                    weights[asset_name] = w

                # Find the return/vol/sharpe columns (after asset columns)
                # They are at fixed positions relative to asset count
                meta_start = max(asset_cols.keys()) + 1 if asset_cols else 6
                alloc_return = _to_str(ws_opt.cell(row_num, meta_start).value, "")
                alloc_vol = _to_str(ws_opt.cell(row_num, meta_start + 1).value, "")
                alloc_sharpe = _to_float(ws_opt.cell(row_num, meta_start + 2).value)
                alloc_var = _to_str(ws_opt.cell(row_num, meta_start + 3).value, "")

                sector_data["allocations"][alloc_type] = {
                    "weights": weights,
                    "return": alloc_return,
                    "volatility": alloc_vol,
                    "sharpe": alloc_sharpe,
                    "var_95": alloc_var,
                }
        except Exception as e:
            print(f"[WARN] 최적화 결과 시트 파싱 실패 ({sector_name}): {e}")

        wb.close()

        # Track best/worst Sharpe
        if sector_data["sharpe_ratio"] is not None:
            if sector_data["sharpe_ratio"] > best_sharpe:
                best_sharpe = sector_data["sharpe_ratio"]
                best_name = sector_name
            if sector_data["sharpe_ratio"] < worst_sharpe:
                worst_sharpe = sector_data["sharpe_ratio"]
                worst_name = sector_name

        result["sectors"].append(sector_data)
        print(f"[INFO]   포트폴리오 추출: {sector_name} (Sharpe: {sector_data['sharpe_ratio']})")

    result["best_sector"] = {
        "name": best_name,
        "sharpe_ratio": best_sharpe if best_name else None,
    }
    result["worst_sector"] = {
        "name": worst_name,
        "sharpe_ratio": worst_sharpe if worst_name else None,
    }

    print(f"[INFO] 포트폴리오 데이터 추출 완료: {len(result['sectors'])}개 섹터")
    return result


# ---------------------------------------------------------------------------
# 인사이트 생성 (insights)
# ---------------------------------------------------------------------------

def generate_insights(macro: dict, macro_detail: dict, geopolitical: dict, portfolios: dict, sectors: list) -> dict:
    """모든 데이터를 종합해 인사이트를 생성합니다."""
    result = {
        "market_assessment": "",
        "top_insights": [],
        "key_risks": [],
        "best_opportunities": [],
    }

    # --- Market Assessment ---
    cycle      = macro_detail.get("economic_cycle", {}).get("stage", "N/A")
    rate_stage = macro_detail.get("rate_cycle",     {}).get("stage", "N/A")

    # vix: dict {"current": 16.8} 또는 scalar 모두 허용
    _vix_raw = macro_detail.get("vix")
    if isinstance(_vix_raw, dict):
        vix_val = _vix_raw.get("current")
    elif isinstance(_vix_raw, (int, float)):
        vix_val = float(_vix_raw)
    else:
        vix_val = None

    # geo_score: risk_score / total_score 두 키 모두 시도
    geo_score = geopolitical.get("risk_score") or geopolitical.get("total_score")
    geo_level = geopolitical.get("risk_level", "N/A")

    vix_desc = ""
    if vix_val is not None:
        if vix_val < 15:
            vix_desc = "낮은 변동성"
        elif vix_val < 20:
            vix_desc = "안정적 시장"
        elif vix_val < 30:
            vix_desc = "경계 수준의 변동성"
        else:
            vix_desc = "높은 공포 수준"

    assessment_parts = []
    if cycle != "N/A":
        assessment_parts.append(f"경기 {cycle}")
    if rate_stage != "N/A":
        assessment_parts.append(f"금리 {rate_stage}")
    if vix_desc:
        assessment_parts.append(f"VIX {vix_val:.1f} ({vix_desc})")
    if geo_score is not None:
        assessment_parts.append(f"지정학 리스크 {geo_level}({geo_score:.1f}/100)")

    # 1차 소스 실패 시 안정적인 보조 지표로 대체 (FFR / 국채 / 달러)
    def _scalar(val):
        """dict({'current': x}) 또는 scalar → float, 없으면 None"""
        if isinstance(val, dict):
            v = val.get("current")
            return float(v) if v is not None else None
        if isinstance(val, (int, float)):
            return float(val)
        return None

    if not assessment_parts:
        ffr = _scalar(macro_detail.get("ffr"))
        t10 = _scalar(macro_detail.get("treasury_10y"))
        dxy = _scalar(macro_detail.get("dollar_index"))
        yc  = macro_detail.get("yield_curve", {}).get("spread_10y2y")
        if ffr is not None:
            assessment_parts.append(f"기준금리(FFR) {ffr:.2f}%")
        if t10 is not None:
            assessment_parts.append(f"미국 10Y 국채 {t10:.2f}%")
        if dxy is not None:
            assessment_parts.append(f"달러 인덱스 {dxy:.1f}")
        if yc is not None:
            assessment_parts.append(f"장단기 금리차 {yc:+.2f}%p")

    if assessment_parts:
        result["market_assessment"] = f"현재 시장: {', '.join(assessment_parts)}."
    else:
        # 모든 소스 실패 — 섹터 수 + 안내 메시지
        n = len(sectors) if sectors else 0
        result["market_assessment"] = (
            f"매크로 데이터 일시 수집 불가 (다음 갱신 시 복구). "
            f"섹터 {n}개 모니터링 중."
        )

    # --- Top Insights ---
    insights = []

    # Insight from rate cycle
    if rate_stage != "N/A":
        desc = macro_detail.get("rate_cycle", {}).get("description", "")
        if desc and desc != "N/A":
            insights.append(f"금리 {rate_stage}: {desc}")

    # Insight from yield curve
    yc_status = macro_detail.get("yield_curve", {}).get("status", "N/A")
    spread = macro_detail.get("yield_curve", {}).get("spread_10y2y")
    if spread is not None and yc_status != "N/A":
        insights.append(f"장단기 금리차 {spread:.2f}%p - {yc_status}")

    # Insight from best portfolio sector
    best = portfolios.get("best_sector", {})
    if best and best.get("name"):
        insights.append(f"최고 Sharpe 섹터: {best['name']} ({best['sharpe_ratio']:.2f})")

    # Insight from geopolitical
    if geo_score is not None and geo_score >= 50:
        top_cat = None
        top_score = 0
        for cat in geopolitical.get("categories", []):
            if cat.get("score", 0) > top_score:
                top_score = cat["score"]
                top_cat = cat.get("category", "")
        if top_cat:
            insights.append(f"지정학 주의: {top_cat} 리스크 점수 {top_score}")

    result["top_insights"] = insights[:3]

    # --- Key Risks ---
    risks = []

    if vix_val is not None and vix_val >= 20:
        risks.append(f"VIX {vix_val:.1f} - 시장 변동성 경계 수준")

    if geo_score is not None and geo_score >= 40:
        risks.append(f"지정학 리스크 {geo_level} ({geo_score:.1f}/100)")

    inflation_risk = macro_detail.get("inflation_risk", "N/A")
    if inflation_risk not in ("N/A", "낮음"):
        infl_status = macro_detail.get("inflation_status", "")
        risks.append(f"인플레이션 리스크: {inflation_risk} ({infl_status})")

    # Unemployment
    unemp = macro_detail.get("unemployment", {}).get("current")
    if unemp is not None and unemp >= 4.5:
        risks.append(f"실업률 {unemp}% - 고용 시장 약화 우려")

    result["key_risks"] = risks[:3]

    # --- Best Opportunities ---
    opportunities = []

    # From asset outlook
    for outlook in macro_detail.get("asset_outlook", []):
        if outlook.get("outlook") == "긍정":
            opportunities.append({
                "asset": outlook["asset"],
                "reason": outlook.get("strategy", ""),
            })

    # From portfolio best sectors (top 3 by Sharpe)
    pf_sectors = sorted(
        [s for s in portfolios.get("sectors", []) if s.get("sharpe_ratio") is not None],
        key=lambda x: x["sharpe_ratio"],
        reverse=True,
    )
    for s in pf_sectors[:3]:
        opportunities.append({
            "asset": s["name"],
            "reason": f"Sharpe {s['sharpe_ratio']:.2f}, 연간수익률 {s.get('annual_return', 'N/A')}",
        })

    result["best_opportunities"] = opportunities[:5]

    return result


# ---------------------------------------------------------------------------
# 메인 로직
# ---------------------------------------------------------------------------

# 일일 분석(output/daily/)은 gitignore라 시세만 갱신하는 워크플로 러너에는 없다.
# 그때 빈 값으로 덮어쓰지 않도록 기존 data.json의 분석 값을 이어받는다.
_ANALYSIS_STOCK_KEYS = ("regime", "sentiment_label", "sentiment_score")


def _load_json(path: str) -> dict:
    """JSON 객체를 읽는다. 없거나 읽지 못하면 빈 dict."""
    if not os.path.exists(path):
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception as e:
        print(f"[WARN] {os.path.basename(path)} 로드 실패: {e}")
        return {}


def _fill_empty(new, old):
    """new의 빈 값(None·N/A·빈 문자열/목록/dict)을 old로 채운다. dict는 안쪽까지 채운다."""
    if isinstance(new, dict) and isinstance(old, dict):
        return {**old, **{k: _fill_empty(v, old.get(k)) for k, v in new.items()}}
    is_empty = new is None or new == "N/A" or (isinstance(new, (str, list, dict)) and not new)
    return old if is_empty and old is not None else new


def _carry_over_stocks(sectors: list, old_sectors: list, analyzed: set) -> None:
    """분석 대상 종목의 레짐·심리와 비어 있는 52주 고저를 기존 값으로 되돌린다. 그 밖의 종목은 새 기술적 계산을 쓴다."""
    old_stocks = {st.get("ticker"): st for sec in old_sectors for st in sec.get("stocks", [])}
    for sec in sectors:
        for st in sec.get("stocks", []):
            old = old_stocks.get(st.get("ticker"))
            if st.get("ticker") not in analyzed or not old:
                continue
            if old.get("regime") not in (None, "", "N/A"):
                st.update({k: old[k] for k in _ANALYSIS_STOCK_KEYS if k in old})
            for k in ("high_52w", "low_52w"):
                if st.get(k) is None and old.get(k) is not None:
                    st[k] = old[k]


def generate(date_str: str, daily_dir: str, output_path: str) -> bool:
    """데이터를 수집해 output_path에 JSON을 저장합니다."""

    print(f"[INFO] 날짜: {date_str}")
    print(f"[INFO] 일일 디렉터리: {daily_dir}")
    print(f"[INFO] 출력 경로: {output_path}")

    # 1) name → ticker 매핑 로드
    config_path = os.path.join(SCRIPT_DIR, "config", "sectors.json")
    name_to_ticker = load_name_to_ticker(config_path)

    # 2) 종합요약 파싱
    summary_filename = f"종합요약_{date_str}.txt"
    summary_path = os.path.join(daily_dir, summary_filename)
    print(f"[INFO] 종합요약 파싱 중: {summary_path}")
    parsed = parse_summary_txt(summary_path)

    # 기존 data.json (분석 값·sectors·macro 보존용)
    old_data = _load_json(output_path)
    has_analysis = bool(parsed["sectors"])
    if not has_analysis and old_data.get("generated_at"):
        # 시세만 다시 모으는 실행 — 분석 기준 시각은 원래 분석의 것을 유지한다
        parsed["generated_at"] = old_data["generated_at"]
        parsed["date"] = old_data.get("date") or parsed["date"]
        print(f"[INFO] 새 분석 없음 → 기존 분석 값 유지 ({parsed['generated_at']})")

    if not parsed["date"]:
        parsed["date"] = f"{date_str[:4]}-{date_str[4:6]}-{date_str[6:]}"
    if not parsed["generated_at"]:
        parsed["generated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # 3) metrics 인덱스 빌드
    ticker_to_metrics_path = build_ticker_metrics_index(daily_dir)

    # 4) 종목별 metrics 병합
    for sector in parsed["sectors"]:
        enriched_stocks = []
        for stock in sector["stocks"]:
            kor_name = stock["name"]
            ticker = name_to_ticker.get(kor_name)

            stock_entry = {
                "name": kor_name,
                "ticker": ticker or "UNKNOWN",
                "regime": stock["regime"],
                "sentiment_label": stock["sentiment_label"],
                "sentiment_score": stock["sentiment_score"],
                "price": None,
                "market_cap": None,
                "per": "N/A",
                "forward_per": None,
                "roe": None,
                "revenue_growth": None,
                "high_52w": None,
                "low_52w": None,
            }

            if ticker and ticker in ticker_to_metrics_path:
                metrics = load_metrics(ticker_to_metrics_path[ticker])
                stock_entry.update(metrics)
                print(f"[INFO]   {kor_name} ({ticker}): metrics 로드 완료")
            else:
                if ticker:
                    print(f"[WARN]   {kor_name} ({ticker}): metrics.json 없음")
                else:
                    print(f"[WARN]   {kor_name}: ticker 매핑 없음")

            enriched_stocks.append(stock_entry)
        sector["stocks"] = enriched_stocks

    # 5) 매크로 상세 데이터 추출
    print(f"[INFO] 매크로 상세 데이터 추출 중...")
    macro_detail = extract_macro_detail(daily_dir, date_str)

    # 6) 지정학 리스크 데이터 추출
    print(f"[INFO] 지정학 리스크 데이터 추출 중...")
    geopolitical = extract_geopolitical(daily_dir, date_str)

    # 7) 포트폴리오 데이터 추출
    print(f"[INFO] 포트폴리오 데이터 추출 중...")
    portfolios = extract_portfolios(daily_dir, date_str)

    # 7.5) 매크로 캐시 — None 값 복원용 전용 캐시 파일 관리
    #   docs/macro_cache.json 은 non-None 값이 있을 때만 갱신.
    #   자동화 실행이 None을 덮어써도 마지막 유효 데이터가 보존됨.
    _cache_path = os.path.join(os.path.dirname(output_path), "macro_cache.json")

    def _has_valid_macro(md: dict) -> bool:
        """VIX·FFR 중 하나라도 실제 값이 있으면 True."""
        vix_ok = isinstance(md.get("vix"), dict) and md["vix"].get("current") is not None
        ffr_ok = isinstance(md.get("ffr"), dict) and md["ffr"].get("current") is not None
        dxy_ok = isinstance(md.get("dollar_index"), dict) and md["dollar_index"].get("current") is not None
        return vix_ok or ffr_ok or dxy_ok

    _EMPTY_SENTINELS = {None, "N/A", "N\\A", "", "NaN"}

    def _is_empty(v) -> bool:
        """빈 값 판정. dict/list는 unhashable이므로 set 멤버십 검사 전에 제외."""
        if isinstance(v, (dict, list)):
            return False
        return v in _EMPTY_SENTINELS

    def _patch_none(current: dict, cached: dict) -> dict:
        """current 딕셔너리의 None/'N/A'/빈 값을 cached 딕셔너리의 값으로 채웁니다.
        중첩 dict는 재귀적으로 처리하며, current에 없는 키는 추가하지 않습니다.
        (dict/list 값은 unhashable이라 set 멤버십 검사에서 TypeError 방지)
        """
        if not cached:
            return current
        result = dict(current)
        for key, cur_val in result.items():
            if _is_empty(cur_val):
                cached_val = cached.get(key)
                if cached_val is not None and not _is_empty(cached_val):
                    result[key] = cached_val
            elif isinstance(cur_val, dict) and isinstance(cached.get(key), dict):
                result[key] = _patch_none(cur_val, cached[key])
        return result

    # 현재 macro_detail에 유효 값이 있으면 캐시 갱신
    if _has_valid_macro(macro_detail):
        try:
            with open(_cache_path, "w", encoding="utf-8") as f:
                json.dump({"macro_detail": macro_detail, "geopolitical": geopolitical}, f,
                          ensure_ascii=False, indent=2)
            print(f"[INFO] macro_cache.json 갱신 완료")
        except Exception as e:
            print(f"[WARN] macro_cache.json 갱신 실패: {e}")
    else:
        # 현재 데이터가 빈 경우 — 캐시에서 복원
        cached_macro: dict = {}
        if os.path.exists(_cache_path):
            try:
                with open(_cache_path, encoding="utf-8") as f:
                    cached_macro = json.load(f)
                print(f"[INFO] macro_cache.json 에서 캐시 복원")
            except Exception as e:
                print(f"[WARN] macro_cache.json 로드 실패: {e}")

        if cached_macro.get("macro_detail"):
            macro_detail = _patch_none(macro_detail, cached_macro["macro_detail"])
            print(f"[INFO] macro_detail 캐시 복원 완료 (VIX={macro_detail.get('vix',{}).get('current')})")
        if cached_macro.get("geopolitical"):
            geopolitical = _patch_none(geopolitical, cached_macro["geopolitical"])
            print(f"[INFO] geopolitical 캐시 복원 완료 (risk_score={geopolitical.get('risk_score')}, level={geopolitical.get('risk_level')})")

    # 지정학 top_news 폴백 — 클라우드엔 일별 Excel(지정학리스크_*.xlsx)이 없어 목록이 비므로
    # 클라우드에서 도는 market_news.json(RSS)의 지정학·전쟁 키워드 기사로 채운다.
    if not geopolitical.get("top_news"):
        try:
            _mn_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "docs", "market_news.json")
            with open(_mn_path, encoding="utf-8") as f:
                _mn = json.load(f)
            _GEO_KW = ("iran", "israel", "gaza", "ukraine", "russia", "war", "sanction",
                       "blockade", "peace", "nato", "missile", "strike", "ceasefire",
                       "이란", "이스라엘", "전쟁", "우크라", "러시아", "휴전", "제재")

            def _is_geo(it):
                if it.get("category") == "지정학":
                    return True
                t = (it.get("title") or "").lower()
                return any(k in t for k in _GEO_KW)
            _geo_items = [it for it in _mn.get("items", []) if _is_geo(it)][:6]
            if _geo_items:
                geopolitical["top_news"] = [{
                    "date": (it.get("pub") or "")[:16],
                    "title": it.get("title", ""),
                    "title_kr": translate_headline(it.get("title", "")),
                    "link": it.get("link", ""),
                    "source": it.get("region", "RSS"),
                    "category": "지정학",
                    "risk_score": 0,
                } for it in _geo_items]
                geopolitical["news_source"] = "market_news RSS 폴백"
                print(f"[INFO] 지정학 top_news 폴백: market_news에서 {len(_geo_items)}건")
        except Exception as e:
            print(f"[WARN] 지정학 top_news 폴백 실패: {e}")

    # 분석 파일이 없으면 캐시·RSS로도 못 채운 값을 기존 분석에서 이어받는다
    if not has_analysis:
        macro_detail = _fill_empty(macro_detail, old_data.get("macro_detail"))
        geopolitical = _fill_empty(geopolitical, old_data.get("geopolitical"))
        if not portfolios["sectors"]:
            portfolios = old_data.get("portfolios") or portfolios

    # 8) 인사이트 생성
    print(f"[INFO] 인사이트 생성 중...")
    insights = generate_insights(
        parsed["macro"], macro_detail, geopolitical, portfolios, parsed["sectors"]
    )

    # 10.0) treemap_sectors.json 기반 확장 종목 수집
    _treemap_config = os.path.join(SCRIPT_DIR, "treemap_sectors.json")

    # 환율 조회 실패 시 폴백. 환산을 아예 안 하면 1,000배 틀리지만,
    # 몇 % 낡은 환율로 환산하면 트리맵 면적은 사실상 차이가 없다 —
    # 폴백을 두는 쪽이 항상 낫다. 값은 출력에 fx_source로 함께 남긴다.
    USD_KRW_FALLBACK = 1390.0

    def _fetch_usd_krw(_yf) -> tuple:
        """USD/KRW 환율. (rate, source) — 실패 시 폴백 상수."""
        for sym in ("KRW=X", "USDKRW=X"):
            try:
                t = _yf.Ticker(sym)
                for getter in (
                    lambda: float(getattr(t.fast_info, "last_price", 0) or 0),
                    lambda: float((t.info or {}).get("regularMarketPrice") or 0),
                    lambda: float(t.history(period="5d")["Close"].dropna().iloc[-1]),
                ):
                    try:
                        r = getter()
                    except Exception:
                        continue
                    # 원/달러가 500~3000 밖이면 잘못 받은 값 (역수·다른 통화 등)
                    if 500 < r < 3000:
                        print(f"  [treemap] USD/KRW {r:,.1f} ({sym})")
                        return r, sym
            except Exception:
                continue
        print(f"  [WARN] USD/KRW 조회 실패 — 폴백 {USD_KRW_FALLBACK:,.0f} 사용")
        return USD_KRW_FALLBACK, "fallback"

    def build_treemap_sectors(config_path: str, existing_sectors: list) -> list:
        """treemap_sectors.json에서 종목을 읽어 yfinance로 시가총액/등락률을 수집합니다.
        기존 sectors의 regime/sentiment 데이터는 유지합니다."""
        try:
            import yfinance as _yf  # 함수 로컬 임포트 (모듈 임포트 순서 독립적)
        except ImportError:
            print("[WARN] yfinance 미설치, treemap 확장 스킵")
            return existing_sectors
        try:
            with open(config_path, encoding="utf-8") as f:
                cfg = json.load(f)
        except Exception as e:
            print(f"[WARN] treemap_sectors.json 로드 실패: {e}")
            return existing_sectors

        # ── 환율 (시가총액 통화 통일) ────────────────────────────
        # yfinance의 marketCap은 상장 시장 통화로 온다 — 한국주는 원, 미국주·코인은 달러.
        # 이걸 구분 없이 /1e12 하면 삼성전자(1,641조원)가 엔비디아($5.5T)보다
        # 298배 큰 것으로 잡혀 트리맵 면적이 완전히 무너진다(국내 99.4% : 국외 0.6%).
        # 국내 종목만 USD로 환산해 같은 단위(조 달러)로 맞춘다.
        fx_rate, fx_source = _fetch_usd_krw(_yf)

        # 기존 데이터 인덱스: {ticker: stock_dict}
        existing_index: dict = {}
        for sec in existing_sectors:
            for st in sec.get("stocks", []):
                if st.get("ticker"):
                    existing_index[st["ticker"]] = st

        sectors_out = []
        for sector_name, sector_data in cfg.get("sectors", {}).items():
            tickers_map = sector_data.get("tickers", {})
            stocks = []
            for ticker, name in tickers_map.items():
                # yfinance 심볼 변환
                if ticker.isdigit() and len(ticker) == 6:
                    yt_list = [ticker + ".KS", ticker + ".KQ"]
                elif ticker.endswith("-USD"):
                    yt_list = [ticker]
                else:
                    yt_list = [ticker]

                # 기존 데이터 기반
                base = dict(existing_index.get(ticker, {})) or {
                    "name": name, "ticker": ticker,
                    "regime": "N/A", "sentiment_label": "N/A", "sentiment_score": "N/A",
                    "price": None, "market_cap": None, "change_pct": 0,
                    "per": None, "roe": None,
                }
                base["name"] = name
                base["ticker"] = ticker

                # yfinance에서 최신 데이터 수집 (fast_info 우선 → info → history 폴백)
                for yt in yt_list:
                    try:
                        t = _yf.Ticker(yt)
                        cp = None
                        prev_close = None
                        mc = None

                        # 1) fast_info (장 마감 후에도 작동)
                        try:
                            fi = t.fast_info
                            if fi.last_price and float(fi.last_price) > 0:
                                cp = float(fi.last_price)
                            if fi.previous_close and float(fi.previous_close) > 0:
                                prev_close = float(fi.previous_close)
                            if hasattr(fi, "market_cap") and fi.market_cap:
                                mc = float(fi.market_cap)   # 상장 통화 그대로 — 환산은 아래에서 한 번만
                        except Exception:
                            pass

                        # 2) info 폴백 — price 유무와 무관하게 market_cap 보완
                        try:
                            info = t.info or {}
                            if not cp:
                                cp = float(info.get("currentPrice") or info.get("regularMarketPrice") or 0) or None
                            if not prev_close:
                                prev_close = float(info.get("regularMarketPreviousClose") or info.get("previousClose") or 0) or None
                            if not mc and info.get("marketCap"):
                                mc = float(info["marketCap"])
                            # PER
                            pe = info.get("trailingPE") or info.get("forwardPE")
                            if pe and float(pe) > 0:
                                base["per"] = round(float(pe), 2)
                            # 애널리스트 / 기술적 데이터 (treemap용)
                            if not base.get("recommendation"):
                                rec = info.get("recommendationKey", "")
                                if rec: base["recommendation"] = rec
                            if not base.get("target_price_mean"):
                                tp = info.get("targetMeanPrice")
                                if tp: base["target_price_mean"] = round(float(tp), 2)
                            if not base.get("recommendation_mean"):
                                rm = info.get("recommendationMean")
                                if rm is not None: base["recommendation_mean"] = round(float(rm), 2)
                            if not base.get("analyst_count"):
                                na = info.get("numberOfAnalystOpinions")
                                if na: base["analyst_count"] = int(na)
                            if not base.get("profit_margin"):
                                pm = info.get("profitMargins")
                                if pm is not None: base["profit_margin"] = round(float(pm) * 100, 2)
                            if not base.get("beta"):
                                b = info.get("beta")
                                if b is not None: base["beta"] = round(float(b), 2)
                            try:
                                wh2 = info.get("fiftyTwoWeekHigh")
                                wl2 = info.get("fiftyTwoWeekLow")
                                if not wh2 or not wl2:
                                    fi2 = getattr(t, 'fast_info', None)
                                    if fi2:
                                        wh2 = wh2 or getattr(fi2, "year_high", None)
                                        wl2 = wl2 or getattr(fi2, "year_low",  None)
                                if wh2 and not base.get("week52_high"): base["week52_high"] = round(float(wh2), 2)
                                if wl2 and not base.get("week52_low"):  base["week52_low"]  = round(float(wl2), 2)
                            except Exception:
                                pass
                        except Exception:
                            pass

                        # 3) history 폴백 (최후 수단)
                        #    가격뿐 아니라 prev_close 도 보완한다. 예전에는 이 블록이
                        #    `if not cp:` 안에만 있어서, 가격은 잡히고 prev_close 만 없는
                        #    흔한 경우에 등락률이 통째로 비었다(화면에 전 종목 +0.0%).
                        if not cp or not prev_close:
                            try:
                                hist = t.history(period="5d")
                                closes = hist["Close"].dropna() if not hist.empty else None
                                if closes is not None and len(closes):
                                    if not cp:
                                        cp = float(closes.iloc[-1])
                                    if not prev_close and len(closes) >= 2:
                                        prev_close = float(closes.iloc[-2])
                            except Exception:
                                pass

                        if not cp:
                            continue  # 다음 티커 시도

                        _krw = ticker.isdigit() and len(ticker) == 6  # 한국 6자리=원(정수), 그 외=달러·코인(소수2)
                        base["price"] = round(cp, 0 if _krw else 2)
                        if mc:
                            # 국내 종목만 원 → 달러 환산 후 '조 달러' 단위로 통일 (10.14 와 같은 헬퍼)
                            _v = _mcap_trillion_usd(mc, _krw, fx_rate)
                            if _v is not None:
                                base["market_cap"] = _v
                        # 등락률 계산 — 진짜 보합(0.00%)과 '데이터 없음'을 구분해 기록한다
                        if prev_close and prev_close > 0:
                            base["change_pct"] = round((cp - prev_close) / prev_close * 100, 2)
                        # 기술적 레짐·센티멘트 계산 (레짐 미산출 종목 — 외국/SpaceX/공급망 등)
                        if base.get("regime") in (None, "", "N/A"):
                            try:
                                cl = t.history(period="3mo")["Close"].dropna()
                                if len(cl) >= 20:
                                    ma20 = float(cl.iloc[-20:].mean())
                                    ma60 = float(cl.iloc[-min(60, len(cl)):].mean())
                                    curp = float(cl.iloc[-1])
                                    chg5 = (curp - float(cl.iloc[-6])) / float(cl.iloc[-6]) * 100 if len(cl) >= 6 else 0
                                    if curp > ma20 * 1.03 and ma20 > ma60 and chg5 > 1:
                                        base["regime"] = "강한상승"
                                    elif curp > ma20 * 1.01 and ma20 >= ma60:
                                        base["regime"] = "상승"
                                    elif curp > ma20 * 0.99:
                                        base["regime"] = "약한상승"
                                    elif curp < ma20 * 0.97 and ma20 > ma60:
                                        base["regime"] = "약한하락"
                                    elif curp < ma20 and ma20 < ma60:
                                        base["regime"] = "하락"
                                    elif curp < ma20 * 0.95 and ma20 < ma60:
                                        base["regime"] = "강한하락"
                                    else:
                                        base["regime"] = "횡보"
                                    n21 = min(21, len(cl))
                                    ret20 = (curp - float(cl.iloc[-n21])) / float(cl.iloc[-n21]) * 100 if len(cl) >= 6 else 0
                                    base["sentiment_label"] = "긍정" if ret20 > 5 else ("약한긍정" if ret20 > 0 else "약세")
                                    base["sentiment_score"] = f"+{ret20:.1f}" if ret20 >= 0 else f"{ret20:.1f}"
                            except Exception:
                                pass
                        # 시총까지 확보되면 종료. 가격만 있고 시총 없으면(KOSDAQ가 .KS로 가격만 준 경우)
                        # 다음 거래소 접미사(.KQ)를 시도해 시총을 보완 (박스 크기 결정에 시총 필수)
                        if base.get("market_cap"):
                            break
                    except Exception:
                        continue

                if base.get("market_cap") or base.get("price"):
                    stocks.append(base)
                else:
                    print(f"  [SKIP] {name} ({ticker}): 데이터 없음")

            if stocks:
                sec_entry: dict = {"name": sector_name, "stocks": stocks}

                # 암호화폐 섹터: CoinGecko에서 전체 크립토 시가총액 수집 → 진짜 도미넌스 계산용
                if sector_name == "암호화폐":
                    try:
                        import urllib.request as _req
                        _url = "https://api.coingecko.com/api/v3/global"
                        _r = _req.Request(_url, headers={"accept": "application/json",
                                                         "User-Agent": "Mozilla/5.0"})
                        with _req.urlopen(_r, timeout=6) as resp:
                            _gc = json.loads(resp.read())
                            _total = _gc["data"]["total_market_cap"]["usd"]
                            sec_entry["crypto_global_cap"] = round(_total / 1e12, 3)
                            print(f"  [crypto] 전체 시가총액 {sec_entry['crypto_global_cap']:.3f}T$ (CoinGecko)")
                    except Exception as e:
                        print(f"  [WARN] CoinGecko 전체 시총 수집 실패: {e}")

                sectors_out.append(sec_entry)
                print(f"  [treemap] {sector_name}: {len(stocks)}개")

        # ── 부분 실패 가드 ───────────────────────────────────────
        # yfinance가 대량 실패(레이트리밋 등)하면 건진 몇 종목만으로 sectors_out이
        # 채워지는데, 예전 코드는 `sectors_out or existing_sectors` 로 전면 실패만
        # 막았다. 2026-09-03 23:49 실행에서 130종목 데이터가 23종목으로 통째
        # 교체돼 대시보드 대부분이 사라졌다 — 부분 실패가 더 위험하다.
        # 수집률이 기준 미만이면 직전 정상 데이터를 그대로 유지한다.
        expected = sum(len(sd.get("tickers", {})) for sd in cfg.get("sectors", {}).values())
        collected = sum(len(s.get("stocks", [])) for s in sectors_out)
        existing_count = sum(len(s.get("stocks", [])) for s in existing_sectors)
        MIN_COVERAGE = 0.70

        if not sectors_out:
            print("[WARN] treemap 수집 전면 실패 — 기존 데이터 유지")
            return existing_sectors

        if expected and collected < expected * MIN_COVERAGE and collected < existing_count:
            print(f"[WARN] treemap 수집률 {collected}/{expected} "
                  f"({collected / expected:.0%}) — 기준 {MIN_COVERAGE:.0%} 미달. "
                  f"기존 {existing_count}종목 데이터 유지 (부분 실패로 판단)")
            return existing_sectors

        print(f"  [treemap] 수집 {collected}/{expected}종목 ({collected / expected:.0%})"
              if expected else f"  [treemap] 수집 {collected}종목")

        # 어떤 환율로 환산했는지 남긴다 — 시총이 이상할 때 원인 추적용
        if sectors_out:
            sectors_out[0]["fx_usd_krw"] = round(fx_rate, 2)
            sectors_out[0]["fx_source"] = fx_source
        return sectors_out

    if os.path.exists(_treemap_config):
        print(f"[INFO] treemap_sectors.json 기반 종목 확장 중...")
        parsed["sectors"] = build_treemap_sectors(_treemap_config, parsed["sectors"])
        print(f"[INFO] 트리맵 종목 확장 완료: {sum(len(s['stocks']) for s in parsed['sectors'])}개")

    # 9) 최종 JSON 구조 조립
    # 새 sectors가 비어있으면 기존 data.json의 sectors/macro 보존 (덮어쓰기 방지)
    final_sectors = parsed["sectors"]
    final_macro = parsed["macro"]

    # 9.1) 매크로 환경 카드 복구
    #   종합요약 txt의 한글이 cp949→utf-8 서브프로세스 캡처로 깨질 수 있음(U+FFFD).
    #   깨졌거나 비었으면 xlsx 기반 macro_detail(완전 신뢰)에서 파생해 채운다.
    def _clean_str(s):
        if not isinstance(s, str):
            return None
        if "�" in s:  # 인코딩 깨짐(replacement char)
            return None
        s = s.strip()
        return s or None

    def _repair_macro(macro: dict, md: dict) -> dict:
        macro = dict(macro or {})
        ec_stage = (md.get("economic_cycle") or {}).get("stage")
        rc_stage = (md.get("rate_cycle") or {}).get("stage")
        infl     = md.get("inflation_status")
        cpi_yoy  = md.get("cpi_yoy")
        ffr_cur  = (md.get("ffr") or {}).get("current")
        if not _clean_str(macro.get("cycle")):
            macro["cycle"] = _clean_str(ec_stage) or "N/A"
        if not _clean_str(macro.get("rate")):
            macro["rate"] = _clean_str(rc_stage) or "N/A"
        if not _clean_str(macro.get("inflation")):
            macro["inflation"] = _clean_str(infl) or "N/A"
        if not _clean_str(macro.get("ffr")) and ffr_cur is not None:
            macro["ffr"] = f"{ffr_cur}%"
        if not _clean_str(macro.get("cpi")):
            macro["cpi"] = _clean_str(cpi_yoy) or "N/A"
        return macro

    final_macro = _repair_macro(final_macro, macro_detail)

    if not final_sectors:
        old_sectors = old_data.get("sectors", [])
        if old_sectors:
            final_sectors = old_sectors
            print(f"[INFO] 새 분석 데이터 없음 → 기존 sectors 보존 ({len(old_sectors)}개)")
        if not final_macro:
            final_macro = old_data.get("macro", {})

    if not has_analysis:
        _carry_over_stocks(final_sectors, old_data.get("sectors") or [], set(name_to_ticker.values()))

    output_data = {
        "date": parsed["date"],
        "generated_at": parsed["generated_at"],
        "macro": final_macro,
        "macro_detail": macro_detail,
        "geopolitical": geopolitical,
        "portfolios": portfolios,
        "insights": insights,
        "sectors": final_sectors,
    }

    # 10) AI 투자 코멘트 생성
    try:
        output_data["ai_commentary"] = generate_commentary(output_data)
        print("[INFO] AI 투자 코멘트 생성 완료")
    except Exception as e:
        print(f"[WARN] AI 코멘트 생성 실패: {e}")
        output_data["ai_commentary"] = {}

    # 10.5) 오토리서치 결과 병합 (있는 경우)
    auto_research_path = os.path.join(os.path.dirname(output_path), "auto_research_portfolio.json")
    if os.path.exists(auto_research_path):
        try:
            with open(auto_research_path, encoding="utf-8") as f:
                output_data["auto_research"] = json.load(f)
            print("[INFO] 오토리서치 결과 병합 완료")
        except Exception as e:
            print(f"[WARN] 오토리서치 데이터 로드 실패: {e}")

    # 10.6) 저평가 스크리너 결과 병합 (있는 경우)
    value_screener_path = os.path.join(os.path.dirname(output_path), "value_screener.json")
    if os.path.exists(value_screener_path):
        try:
            with open(value_screener_path, encoding="utf-8") as f:
                output_data["value_screener"] = json.load(f)
            print("[INFO] 저평가 스크리너 결과 병합 완료")
        except Exception as e:
            print(f"[WARN] 저평가 스크리너 데이터 로드 실패: {e}")

    # 10.6b) 가치 훼손 모니터 결과 병합 (있는 경우)
    value_erosion_path = os.path.join(os.path.dirname(output_path), "value_erosion.json")
    if os.path.exists(value_erosion_path):
        try:
            with open(value_erosion_path, encoding="utf-8") as f:
                output_data["value_erosion"] = json.load(f)
            print("[INFO] 가치 훼손 모니터 결과 병합 완료")
        except Exception as e:
            print(f"[WARN] 가치 훼손 데이터 로드 실패: {e}")

    # 10.7) 해외 시장 모니터링 결과 병합 (있는 경우)
    overseas_path = os.path.join(os.path.dirname(output_path), "overseas_market.json")
    if os.path.exists(overseas_path):
        try:
            with open(overseas_path, encoding="utf-8") as f:
                output_data["overseas_market"] = json.load(f)
            print("[INFO] 해외 시장 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 해외 시장 데이터 로드 실패: {e}")

    # 10.8) 일본 위기 모니터링 결과 병합 (있는 경우)
    japan_crisis_path = os.path.join(os.path.dirname(output_path), "japan_crisis.json")
    if os.path.exists(japan_crisis_path):
        try:
            with open(japan_crisis_path, encoding="utf-8") as f:
                output_data["japan_crisis"] = json.load(f)
            print("[INFO] 일본 위기 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 일본 위기 데이터 로드 실패: {e}")

    # 10.9) 오토리서치 가치 가중치 진화 결과
    arv_path = os.path.join(os.path.dirname(output_path), "auto_research_value.json")
    if os.path.exists(arv_path):
        try:
            with open(arv_path, encoding="utf-8") as f:
                output_data["auto_research_value"] = json.load(f)
            print("[INFO] 오토리서치 가치 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 오토리서치 가치 데이터 로드 실패: {e}")

    # 10.10) Forward Test 평가 결과
    fte_path = os.path.join(os.path.dirname(output_path), "forward_test_evaluation.json")
    if os.path.exists(fte_path):
        try:
            with open(fte_path, encoding="utf-8") as f:
                output_data["forward_test"] = json.load(f)
            print("[INFO] Forward Test 평가 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] Forward Test 데이터 로드 실패: {e}")

    # 10.11) 비트코인 본위제 모니터링 결과
    bts_path = os.path.join(os.path.dirname(output_path), "bitcoin_standard.json")
    if os.path.exists(bts_path):
        try:
            with open(bts_path, encoding="utf-8") as f:
                output_data["bitcoin_standard"] = json.load(f)
            print("[INFO] 비트코인 본위제 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 비트코인 본위제 데이터 로드 실패: {e}")

    # 10.12) 분기 실적 리뷰 결과
    er_path = os.path.join(os.path.dirname(output_path), "earnings_reviews.json")
    if os.path.exists(er_path):
        try:
            with open(er_path, encoding="utf-8") as f:
                output_data["earnings_reviews"] = json.load(f)
            print("[INFO] 분기 실적 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 분기 실적 데이터 로드 실패: {e}")

    # 10.13) DCF 평가 결과
    dcf_path = os.path.join(os.path.dirname(output_path), "dcf_valuations.json")
    if os.path.exists(dcf_path):
        try:
            with open(dcf_path, encoding="utf-8") as f:
                output_data["dcf_valuations"] = json.load(f)
            print("[INFO] DCF 평가 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] DCF 평가 데이터 로드 실패: {e}")

    # 10.13b) 반도체 민감도 분석 결과 (NQ/SOX → 한국 반도체 베타, v1 단변량)
    sens_path = os.path.join(os.path.dirname(output_path), "semi_sensitivity.json")
    if os.path.exists(sens_path):
        try:
            with open(sens_path, encoding="utf-8") as f:
                output_data["semi_sensitivity"] = json.load(f)
            print("[INFO] 반도체 민감도 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 반도체 민감도 데이터 로드 실패: {e}")

    # 10.13c) 반도체 민감도 v2 (다변량 회귀 + 이벤트 더미)
    sens_v2_path = os.path.join(os.path.dirname(output_path), "semi_sensitivity_v2.json")
    if os.path.exists(sens_v2_path):
        try:
            with open(sens_v2_path, encoding="utf-8") as f:
                output_data["semi_sensitivity_v2"] = json.load(f)
            print("[INFO] 반도체 민감도 v2 (다변량) 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 반도체 민감도 v2 데이터 로드 실패: {e}")

    # 10.13d) CLARITY Act 및 암호화폐 입법 모니터
    clarity_path = os.path.join(os.path.dirname(output_path), "clarity_act.json")
    if os.path.exists(clarity_path):
        try:
            with open(clarity_path, encoding="utf-8") as f:
                output_data["clarity_act"] = json.load(f)
            print("[INFO] CLARITY Act 모니터 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] CLARITY Act 데이터 로드 실패: {e}")

    # 10.13e) IRR 분석 (다중 방법 + 위험조정 + 섹터집계)
    irr_path = os.path.join(os.path.dirname(output_path), "irr_analysis.json")
    if os.path.exists(irr_path):
        try:
            with open(irr_path, encoding="utf-8") as f:
                output_data["irr_analysis"] = json.load(f)
            print("[INFO] IRR 분석 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] IRR 분석 데이터 로드 실패: {e}")

    # 10.13f) 통합 지식 그래프 (팔란티어 스타일 객체 중심 탐색)
    kg_path = os.path.join(os.path.dirname(output_path), "knowledge_graph.json")
    if os.path.exists(kg_path):
        try:
            with open(kg_path, encoding="utf-8") as f:
                output_data["knowledge_graph"] = json.load(f)
            print("[INFO] 지식 그래프 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 지식 그래프 데이터 로드 실패: {e}")

    # 10.13g) 반도체 챌린저 모니터 (신흥 위협 분석)
    chal_path = os.path.join(os.path.dirname(output_path), "semi_challengers.json")
    if os.path.exists(chal_path):
        try:
            with open(chal_path, encoding="utf-8") as f:
                output_data["semi_challengers"] = json.load(f)
            print("[INFO] 반도체 챌린저 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 반도체 챌린저 데이터 로드 실패: {e}")

    # 10.13h) 한국 시장 투자자 매매 동향 (외국인·기관 일별)
    inv_path = os.path.join(os.path.dirname(output_path), "investor_flow.json")
    if os.path.exists(inv_path):
        try:
            with open(inv_path, encoding="utf-8") as f:
                output_data["investor_flow"] = json.load(f)
            print("[INFO] 투자자 매매 동향 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 투자자 매매 동향 데이터 로드 실패: {e}")

    # 10.13i) 장중 투자자 매매 모멘텀 (Phase B — 시간별 스냅샷)
    intra_path = os.path.join(os.path.dirname(output_path), "investor_flow_intraday.json")
    if os.path.exists(intra_path):
        try:
            with open(intra_path, encoding="utf-8") as f:
                output_data["investor_flow_intraday"] = json.load(f)
            print("[INFO] 장중 투자자 매매 모멘텀 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 장중 투자자 매매 데이터 로드 실패: {e}")

    # 10.13j) 신용 스프레드 + 거시 금리 모니터 (FRED)
    cs_path = os.path.join(os.path.dirname(output_path), "credit_spread.json")
    if os.path.exists(cs_path):
        try:
            with open(cs_path, encoding="utf-8") as f:
                output_data["credit_spread"] = json.load(f)
            print("[INFO] 신용 스프레드 데이터 병합 완료")
        except Exception as e:
            print(f"[WARN] 신용 스프레드 데이터 로드 실패: {e}")

    # 10.13k) SAO 통합 시그널 (Multi-Asset Fusion Center)
    sao_path = os.path.join(os.path.dirname(output_path), "sao_signals.json")
    if os.path.exists(sao_path):
        try:
            with open(sao_path, encoding="utf-8") as f:
                output_data["sao_signals"] = json.load(f)
            print("[INFO] SAO 통합 시그널 병합 완료")
        except Exception as e:
            print(f"[WARN] SAO 통합 시그널 로드 실패: {e}")

    # 10.13l) 종목별 일별 투자자 매매 + 이벤트 분석
    sid_path = os.path.join(os.path.dirname(output_path), "stock_investor_details.json")
    if os.path.exists(sid_path):
        try:
            with open(sid_path, encoding="utf-8") as f:
                output_data["stock_investor_details"] = json.load(f)
            print("[INFO] 종목별 일별 투자자 매매 + 이벤트 분석 병합 완료")
        except Exception as e:
            print(f"[WARN] 종목별 일별 매매 데이터 로드 실패: {e}")

    # 13) 기업 기술 정보 (DART + KIPRIS)
    tech_path = os.path.join(os.path.dirname(output_path), "stock_tech_info.json")
    if os.path.exists(tech_path):
        try:
            with open(tech_path, encoding="utf-8") as f:
                output_data["stock_tech_info"] = json.load(f)
            print("[INFO] 기업 기술 정보 통합 완료")
        except Exception as e:
            print(f"[WARN] stock_tech_info.json 로드 실패: {e}")

    # 10.13m) 시장 전체 투자자별 8-class 매매동향 (금융투자/투신/연기금 등)
    mib_path = os.path.join(os.path.dirname(output_path), "market_investor_breakdown.json")
    if os.path.exists(mib_path):
        try:
            with open(mib_path, encoding="utf-8") as f:
                output_data["market_investor_breakdown"] = json.load(f)
            print("[INFO] 시장 투자자별 8-class 매매동향 병합 완료")
        except Exception as e:
            print(f"[WARN] 시장 투자자별 8-class 데이터 로드 실패: {e}")

    # 10.14) 섹터 종목 가격/PER/ROE를 info로 최신화 (history()보다 정확)
    try:
        import yfinance as yf
        refreshed = 0
        # 트리맵 단계가 기록한 USD/KRW — 여기서 시총을 다시 쓸 때 같은 환율로 환산해야 한다.
        # 없으면(트리맵 미실행) 한국 종목 시총은 건드리지 않는다(원화로 덮어쓰면 1,000배 오차).
        _fx = next((s.get("fx_usd_krw") for s in output_data.get("sectors", []) if s.get("fx_usd_krw")), None)
        if _fx is None:
            print("[WARN] 10.14: fx_usd_krw 없음 — 한국 종목 시총 최신화 생략")
        for sector in output_data.get("sectors", []):
            for stock in sector.get("stocks", []):
                ticker = stock.get("ticker", "")
                if not ticker:
                    continue
                if ticker.endswith("-USD"):
                    yt_list = [ticker]
                elif ticker.isdigit() and len(ticker) == 6:
                    yt_list = [ticker + ".KS", ticker + ".KQ"]
                else:
                    yt_list = [ticker]
                for yt in yt_list:
                    try:
                        t = yf.Ticker(yt)
                        info = t.info or {}
                        cp = info.get("currentPrice") or info.get("regularMarketPrice")
                        if cp:
                            # 가격
                            _krw = ticker.isdigit() and len(ticker) == 6  # 한국 6자리=원(정수), 그 외=달러/코인(소수2)
                            stock["price"] = round(float(cp), 0) if _krw else round(float(cp), 2)
                            # 당일 등락률 (트리맵 색상용)
                            chg_pct = info.get("regularMarketChangePercent")
                            if chg_pct is None:
                                prev_close = info.get("regularMarketPreviousClose") or info.get("previousClose")
                                if prev_close and float(prev_close) > 0:
                                    chg_pct = (float(cp) - float(prev_close)) / float(prev_close) * 100
                            if chg_pct is not None:
                                # regularMarketChangePercent·폴백 모두 이미 '퍼센트' 단위(-0.85 = -0.85%, 7.41 = 7.41%).
                                # 과거 'abs(v)<1이면 ×100' 휴리스틱은 ±1%미만 종목을 100배 부풀림(MSFT -0.85%→-85%) → 제거.
                                stock["change_pct"] = round(float(chg_pct), 2)
                            # 시총 — 트리맵과 같은 환산 규칙. 예전엔 여기서 원화 그대로 /1e12 해
                            # 트리맵이 환산해 둔 값을 덮어썼다(삼성전자 1713.87조$).
                            _v = _mcap_trillion_usd(info.get("marketCap"), _krw, _fx)
                            if _v is not None:
                                stock["market_cap"] = _v
                            # PER (trailing 우선, forward fallback)
                            trailing_pe = info.get("trailingPE")
                            forward_pe = info.get("forwardPE")
                            if trailing_pe and trailing_pe > 0:
                                stock["per"] = round(float(trailing_pe), 2)
                            elif forward_pe and forward_pe > 0:
                                stock["per"] = round(float(forward_pe), 2)
                            if forward_pe and forward_pe > 0:
                                stock["forward_per"] = round(float(forward_pe), 2)
                            # ROE (소수 → %)
                            roe = info.get("returnOnEquity")
                            if roe is not None:
                                stock["roe"] = round(float(roe) * 100, 2) if abs(roe) < 5 else round(float(roe), 2)
                            # 매출성장률
                            rev_growth = info.get("revenueGrowth")
                            if rev_growth is not None:
                                stock["revenue_growth"] = round(float(rev_growth) * 100, 2) if abs(rev_growth) < 5 else round(float(rev_growth), 2)
                            # 애널리스트 데이터
                            rec_key = info.get("recommendationKey", "")
                            if rec_key:
                                stock["recommendation"] = rec_key  # 'strong_buy', 'buy', 'hold', etc.
                            rec_mean = info.get("recommendationMean")
                            if rec_mean is not None:
                                stock["recommendation_mean"] = round(float(rec_mean), 2)
                            n_analysts = info.get("numberOfAnalystOpinions")
                            if n_analysts:
                                stock["analyst_count"] = int(n_analysts)
                            target_mean = info.get("targetMeanPrice")
                            if target_mean:
                                stock["target_price_mean"] = round(float(target_mean), 2)
                            target_high = info.get("targetHighPrice")
                            if target_high:
                                stock["target_price_high"] = round(float(target_high), 2)
                            target_low = info.get("targetLowPrice")
                            if target_low:
                                stock["target_price_low"] = round(float(target_low), 2)
                            # 재무 건전성 지표
                            profit_m = info.get("profitMargins")
                            if profit_m is not None:
                                stock["profit_margin"] = round(float(profit_m) * 100, 2)
                            d2e = info.get("debtToEquity")
                            if d2e is not None:
                                stock["debt_to_equity"] = round(float(d2e), 2)
                            beta = info.get("beta")
                            if beta is not None:
                                stock["beta"] = round(float(beta), 2)
                            # 52주 고저 (info dict 우선, fast_info year_high/year_low 폴백)
                            try:
                                wh = info.get("fiftyTwoWeekHigh")
                                wl = info.get("fiftyTwoWeekLow")
                                if not wh or not wl:
                                    fi2 = t.fast_info
                                    wh = wh or getattr(fi2, "year_high", None)
                                    wl = wl or getattr(fi2, "year_low",  None)
                                if wh: stock["week52_high"] = round(float(wh), 2)
                                if wl: stock["week52_low"]  = round(float(wl), 2)
                            except Exception:
                                pass
                            # 기술적 레짐 계산 (레짐 없는 종목에 한해)
                            if stock.get("regime") in (None, "", "N/A"):
                                try:
                                    hist = t.history(period="3mo")
                                    if len(hist) >= 20:
                                        closes = hist["Close"].dropna()
                                        ma20 = float(closes.iloc[-20:].mean())
                                        ma60 = float(closes.iloc[-min(60, len(closes)):].mean())
                                        cur  = float(closes.iloc[-1])
                                        chg5 = (cur - float(closes.iloc[-6])) / float(closes.iloc[-6]) * 100 if len(closes) >= 6 else 0
                                        # 레짐 결정
                                        if cur > ma20 * 1.03 and ma20 > ma60 and chg5 > 1:
                                            stock["regime"] = "강한상승"
                                        elif cur > ma20 * 1.01 and ma20 >= ma60:
                                            stock["regime"] = "상승"
                                        elif cur > ma20 * 0.99:
                                            stock["regime"] = "약한상승"
                                        elif cur > ma20 * 0.97 and abs(cur - ma20) / ma20 < 0.02:
                                            stock["regime"] = "횡보"
                                        elif cur < ma20 * 0.97 and ma20 > ma60:
                                            stock["regime"] = "약한하락"
                                        elif cur < ma20 and ma20 < ma60:
                                            stock["regime"] = "하락"
                                        elif cur < ma20 * 0.95 and ma20 < ma60:
                                            stock["regime"] = "강한하락"
                                        else:
                                            stock["regime"] = "횡보"
                                        # 센티멘트 (20일 수익률 기반)
                                        ret20 = (cur - float(closes.iloc[-min(21, len(closes))])) / float(closes.iloc[-min(21, len(closes))]) * 100 if len(closes) >= 21 else 0
                                        if ret20 > 5:
                                            stock["sentiment_label"] = "긍정"
                                            stock["sentiment_score"] = f"+{ret20:.1f}"
                                        elif ret20 > 0:
                                            stock["sentiment_label"] = "약한긍정"
                                            stock["sentiment_score"] = f"+{ret20:.1f}"
                                        elif ret20 > -5:
                                            stock["sentiment_label"] = "약세"
                                            stock["sentiment_score"] = f"{ret20:.1f}"
                                        else:
                                            stock["sentiment_label"] = "약세"
                                            stock["sentiment_score"] = f"{ret20:.1f}"
                                except Exception:
                                    pass
                            refreshed += 1
                            break
                    except Exception:
                        continue
        print(f"[INFO] 섹터 가격/PER/ROE 최신화 완료: {refreshed}개 (info 사용)")
    except Exception as e:
        print(f"[WARN] 섹터 데이터 최신화 실패: {e}")

    # 10.98) date 필드를 generated_at의 날짜로 동기화 (실시간 갱신 시 데이터 정합성)
    gen_at = output_data.get("generated_at", "")
    if gen_at and " " in gen_at:
        new_date = gen_at.split(" ")[0]
        if output_data.get("date") != new_date:
            output_data["date"] = new_date
            print(f"[INFO] date 동기화: {new_date}")

    # 10.99) NaN/Infinity → None 변환 (JavaScript JSON.parse 호환)
    def _clean_nan(obj):
        import math
        if isinstance(obj, float):
            if math.isnan(obj) or math.isinf(obj):
                return None
            return obj
        if isinstance(obj, dict):
            return {k: _clean_nan(v) for k, v in obj.items()}
        if isinstance(obj, list):
            return [_clean_nan(item) for item in obj]
        return obj

    # 데이터 재조립(실제 저장) 시각 — 헤더 "갱신" 표시용.
    # generated_at은 일일 분석(Excel) 기준 시각이라 analysis_basis_at에 별도 보관.
    from datetime import timezone as _tz, timedelta as _td
    _kst = _tz(_td(hours=9))
    output_data["analysis_basis_at"] = output_data.get("generated_at", "")
    output_data["data_refreshed_at"] = datetime.now(_kst).strftime("%Y-%m-%d %H:%M:%S")

    output_data = _clean_nan(output_data)

    # 11) docs/ 디렉터리 생성 및 파일 저장 (allow_nan=False로 강제 검증)
    try:
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        with open(output_path, "w", encoding="utf-8") as f:
            json.dump(output_data, f, ensure_ascii=False, indent=2, allow_nan=False)
        print(f"[OK] docs/data.json 생성 완료: {output_path}")
        return True
    except Exception as e:
        print(f"[ERROR] JSON 저장 실패: {e}")
        return False


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def parse_args():
    today = datetime.now().strftime("%Y%m%d")
    parser = argparse.ArgumentParser(
        description="일일 분석 결과를 읽어 웹 대시보드용 docs/data.json을 생성합니다."
    )
    parser.add_argument(
        "--date",
        default=today,
        help=f"분석 날짜 (YYYYMMDD, 기본값: {today})",
    )
    parser.add_argument(
        "--daily-dir",
        default=None,
        help="일일 출력 디렉터리 경로 (기본값: output/daily/{date})",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    date_str = args.date

    if args.daily_dir:
        daily_dir = args.daily_dir
    else:
        daily_dir = os.path.join(SCRIPT_DIR, "output", "daily", date_str)

    output_path = os.path.join(SCRIPT_DIR, "docs", "data.json")

    success = generate(date_str, daily_dir, output_path)
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
