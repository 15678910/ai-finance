"""
일일 섹터별 종합 분석 시스템 - 마스터 오케스트레이션 스크립트
===========================================================
사용법:
  python daily_sector_analysis.py                        # 전체 섹터 분석
  python daily_sector_analysis.py --sectors IT,DEFENSE   # 특정 섹터만
  python daily_sector_analysis.py --skip-macro           # 매크로 분석 건너뛰기
  python daily_sector_analysis.py --skip-portfolio       # 포트폴리오 건너뛰기
  python daily_sector_analysis.py --reset-config         # 섹터 설정 초기화
  python daily_sector_analysis.py --dry-run              # 실행 계획만 출력

생성 구조:
  output/daily/{날짜}/macro/
  output/daily/{날짜}/{섹터명}/
  output/daily/{날짜}/포트폴리오/
  output/daily/{날짜}/종합요약_{날짜}.txt
  output/daily/{날짜}/errors.log
"""

import os
import re
import sys
import json
import time
import glob
import shutil
import argparse
import logging
import subprocess
import urllib.request
import urllib.parse
import urllib.error
from datetime import datetime, timezone, timedelta
from pathlib import Path

import dashboard_push


# ====================================================================
# 0. 기본 상수
# ====================================================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_DIR = os.path.join(BASE_DIR, "config")
CONFIG_FILE = os.path.join(CONFIG_DIR, "sectors.json")
OUTPUT_BASE = os.path.join(BASE_DIR, "output")
SCRIPT_OUTPUT_DIR = os.path.join(BASE_DIR, "output")

DEFAULT_SECTORS = {
    "IT": {
        "name": "IT/반도체",
        "tickers": {
            "005930": "삼성전자",
            "000660": "SK하이닉스",
            "035420": "네이버",
            "035720": "카카오",
        }
    },
    "ENERGY": {
        "name": "에너지",
        "tickers": {
            "015760": "한국전력",
            "096770": "SK이노베이션",
            "010950": "S-Oil",
        }
    },
    "DEFENSE": {
        "name": "방산",
        "tickers": {
            "012450": "한화에어로스페이스",
            "079550": "LIG넥스원",
            "064350": "현대로템",
        }
    },
    "BATTERY": {
        "name": "배터리/2차전지",
        "tickers": {
            "373220": "LG에너지솔루션",
            "006400": "삼성SDI",
            "247540": "에코프로비엠",
        }
    },
    "BIO": {
        "name": "바이오/헬스케어",
        "tickers": {
            "207940": "삼성바이오로직스",
            "068270": "셀트리온",
            "128940": "한미약품",
        }
    },
    "US_TECH": {
        "name": "미국 빅테크",
        "tickers": {
            "AAPL": "애플",
            "NVDA": "엔비디아",
            "MSFT": "마이크로소프트",
            "GOOGL": "구글",
        }
    },
    "CRYPTO": {
        "name": "암호화폐",
        "tickers": {
            "BTC-USD": "비트코인",
            "ETH-USD": "이더리움",
        }
    },
}

# 스크립트 경로
SCRIPTS = {
    "financial":  os.path.join(BASE_DIR, "financial_analyzer.py"),
    "hmm":        os.path.join(BASE_DIR, "hmm_regime_detector.py"),
    "macro":      os.path.join(BASE_DIR, "fed_macro_analyzer.py"),
    "sentiment":  os.path.join(BASE_DIR, "news_sentiment_analyzer.py"),
    "portfolio":  os.path.join(BASE_DIR, "portfolio_analyzer.py"),
    "geopolitical": os.path.join(BASE_DIR, "geopolitical_analyzer.py"),
}

# 스크립트별 출력 파일 패턴 (output/ 기준 상대경로)
# {ticker} 와 {date} 는 런타임에 치환
FILE_PATTERNS = {
    "financial":  "{ticker}_금융분석_{date}.xlsx",
    "hmm":        "{ticker}_HMM레짐분석_{date}.xlsx",
    "sentiment":  "{ticker}_심리분석_{date}.xlsx",
    "macro":      "매크로분석_{date}.xlsx",
    "geopolitical": "지정학리스크_{date}.xlsx",
    "portfolio":  "포트폴리오분석_{date}.xlsx",
    # financial_analyzer 가 추가 생성하는 파일
    "metrics":    "{ticker}_metrics.json",
}


# ====================================================================
# 1. 설정 파일 관리
# ====================================================================
def ensure_config(reset=False):
    """섹터 설정 파일 로드. 없으면 생성, reset=True면 초기화."""
    Path(CONFIG_DIR).mkdir(parents=True, exist_ok=True)

    if reset or not os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(DEFAULT_SECTORS, f, ensure_ascii=False, indent=2)
        if reset:
            print(f"  [설정] 섹터 설정이 초기화되었습니다: {CONFIG_FILE}")
        else:
            print(f"  [설정] 기본 섹터 설정 파일 생성: {CONFIG_FILE}")
        return DEFAULT_SECTORS

    try:
        with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
            sectors = json.load(f)
        print(f"  [설정] 섹터 설정 로드 완료: {CONFIG_FILE}")
        return sectors
    except (json.JSONDecodeError, IOError) as e:
        print(f"  [경고] 설정 파일 읽기 실패 ({e}). 기본값으로 진행합니다.")
        return DEFAULT_SECTORS


# ====================================================================
# 2. 출력 디렉토리 생성
# ====================================================================
def create_output_dirs(date_str, sectors, skip_macro=False, skip_portfolio=False):
    """날짜별 출력 디렉토리 구조 생성."""
    daily_dir = os.path.join(OUTPUT_BASE, "daily", date_str)

    if not skip_macro:
        Path(os.path.join(daily_dir, "macro")).mkdir(parents=True, exist_ok=True)

    for sector_key, sector_info in sectors.items():
        sector_name = sector_info["name"]
        # 폴더명에서 / 를 _ 로 변환
        safe_name = sector_name.replace("/", "_")
        Path(os.path.join(daily_dir, safe_name)).mkdir(parents=True, exist_ok=True)

    if not skip_portfolio:
        Path(os.path.join(daily_dir, "포트폴리오")).mkdir(parents=True, exist_ok=True)

    return daily_dir


# ====================================================================
# 3. 서브프로세스 실행
# ====================================================================
def run_script(script_path, args_list, description=""):
    """스크립트를 서브프로세스로 실행. 결과를 반환."""
    cmd = [sys.executable, script_path] + args_list

    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"

    start = time.time()
    try:
        result = subprocess.run(
            cmd,
            cwd=BASE_DIR,
            capture_output=True,
            text=True,
            encoding='utf-8',
            errors='replace',
            env=env,
            timeout=600,  # 10분 타임아웃
        )
        elapsed = time.time() - start
        return {
            "success": result.returncode == 0,
            "returncode": result.returncode,
            "stdout": result.stdout,
            "stderr": result.stderr,
            "elapsed": elapsed,
            "description": description,
        }
    except subprocess.TimeoutExpired:
        elapsed = time.time() - start
        return {
            "success": False,
            "returncode": -1,
            "stdout": "",
            "stderr": "타임아웃 (10분 초과)",
            "elapsed": elapsed,
            "description": description,
        }
    except Exception as e:
        elapsed = time.time() - start
        return {
            "success": False,
            "returncode": -1,
            "stdout": "",
            "stderr": str(e),
            "elapsed": elapsed,
            "description": description,
        }


def run_ticker_script(script_path, args_list, description="", retry_wait=20):
    """종목 분석을 실행하고, 실패하면 한 번 더 시도한다 (Yahoo가 잠깐 빈 시세를 줄 때가 있다)."""
    result = run_script(script_path, args_list, description)
    if not result["success"]:
        time.sleep(retry_wait)
        result = run_script(script_path, args_list, description)
    return result


def failure_detail(result):
    """실패 이유. 스크립트가 이유를 stdout에만 쓰고 끝낸 경우 그 마지막 줄을 쓴다."""
    return result["stderr"].strip() or "\n".join(result["stdout"].strip().splitlines()[-3:])


def move_output_file(filename, dest_dir):
    """output/ 에서 생성된 파일을 대상 디렉토리로 이동."""
    src = os.path.join(SCRIPT_OUTPUT_DIR, filename)
    if os.path.exists(src):
        dst = os.path.join(dest_dir, filename)
        # 동일 파일명이 이미 있으면 덮어쓰기
        if os.path.exists(dst):
            os.remove(dst)
        shutil.move(src, dst)
        return dst
    return None


def find_and_move_output(pattern, dest_dir):
    """glob 패턴으로 output/ 에서 파일을 찾아 이동. 이동된 파일 경로 리스트 반환."""
    search_pattern = os.path.join(SCRIPT_OUTPUT_DIR, pattern)
    found = glob.glob(search_pattern)
    moved = []
    for src in found:
        filename = os.path.basename(src)
        dst = os.path.join(dest_dir, filename)
        if os.path.exists(dst):
            os.remove(dst)
        shutil.move(src, dst)
        moved.append(dst)
    return moved


def format_elapsed(seconds):
    """초를 읽기 좋은 형태로 변환."""
    if seconds < 60:
        return f"{seconds:.0f}초"
    minutes = int(seconds // 60)
    secs = int(seconds % 60)
    return f"{minutes}분 {secs}초"


# ====================================================================
# 4. 분석 결과 파싱 (stdout에서 핵심 정보 추출)
# ====================================================================
def parse_macro_stdout(stdout):
    """매크로 분석 stdout에서 요약 정보 추출."""
    info = {
        "cycle_stage": "N/A",
        "rate_cycle": "N/A",
        "inflation_status": "N/A",
        "ffr": "N/A",
        "cpi": "N/A",
    }
    for line in stdout.splitlines():
        stripped = line.strip()
        if "경기 사이클" in stripped or "현재 단계" in stripped:
            # [확장기] 형태 추출
            start = stripped.find('[')
            end = stripped.find(']')
            if start != -1 and end != -1:
                info["cycle_stage"] = stripped[start + 1:end]
        if "금리 사이클" in stripped:
            start = stripped.find('[')
            end = stripped.find(']')
            if start != -1 and end != -1:
                info["rate_cycle"] = stripped[start + 1:end]
        if "상태:" in stripped and ("인플" in stripped or "CPI" in stripped):
            # 상태: 적정 형태
            parts = stripped.split("상태:")
            if len(parts) > 1:
                info["inflation_status"] = parts[1].strip()
        if "기준금리" in stripped and "FFR" in stripped:
            # 값 추출 시도
            for part in stripped.split():
                try:
                    val = float(part.replace('%', ''))
                    info["ffr"] = f"{val:.2f}%"
                    break
                except ValueError:
                    continue
        if "CPI YoY" in stripped:
            for part in stripped.split():
                try:
                    val = float(part.replace('%', ''))
                    info["cpi"] = f"{val:.2f}%"
                    break
                except ValueError:
                    continue
    return info


def parse_regime_stdout(stdout):
    """HMM 레짐 분석 stdout에서 현재 레짐 추출."""
    regime = "N/A"
    for line in stdout.splitlines():
        stripped = line.strip()
        # 1순위: 안정성 필터 적용된 확정 레짐
        if "확정 레짐" in stripped:
            start = stripped.find('[')
            end = stripped.find(']')
            if start != -1 and end != -1:
                regime = stripped[start + 1:end]
            break
        # 2순위: 원시 레짐 (폴백)
        if "원시 레짐:" in stripped:
            start = stripped.find('[')
            end = stripped.find(']')
            if start != -1 and end != -1:
                regime = stripped[start + 1:end]
            # break하지 않음 — 확정 레짐이 뒤에 올 수 있음
        # 3순위: 이전 형식 호환
        if "현재 레짐:" in stripped:
            start = stripped.find('[')
            end = stripped.find(']')
            if start != -1 and end != -1:
                regime = stripped[start + 1:end]
            break
    return regime


def parse_sentiment_stdout(stdout):
    """심리 분석 stdout에서 종합 심리 추출."""
    label = "N/A"
    score = "N/A"
    for line in stdout.splitlines():
        stripped = line.strip()
        if "종합 심리:" in stripped:
            start = stripped.find('[')
            end = stripped.find(']')
            if start != -1 and end != -1:
                label = stripped[start + 1:end]
            # 점수 추출
            paren_start = stripped.find('(', end)
            paren_end = stripped.find('점', paren_start)
            if paren_start != -1 and paren_end != -1:
                score = stripped[paren_start + 1:paren_end].strip()
            break
    return label, score


def parse_portfolio_stdout(stdout):
    """포트폴리오 분석 stdout에서 Sharpe 비율 추출."""
    sharpe = "N/A"
    for line in stdout.splitlines():
        stripped = line.strip()
        if "Sharpe" in stripped or "샤프" in stripped:
            for part in stripped.split():
                try:
                    val = float(part)
                    sharpe = f"{val:.2f}"
                    break
                except ValueError:
                    continue
            if sharpe != "N/A":
                break
    return sharpe


# ====================================================================
# 5. 에러 로깅
# ====================================================================
class ErrorLogger:
    """분석 실행 중 발생한 에러를 수집하고 파일로 저장."""

    def __init__(self):
        self.errors = []

    def add(self, category, ticker, script, message, stderr=""):
        self.errors.append({
            "time": datetime.now().strftime("%H:%M:%S"),
            "category": category,
            "ticker": ticker,
            "script": script,
            "message": message,
            "stderr": stderr,
        })

    def save(self, filepath):
        if not self.errors:
            return
        with open(filepath, 'w', encoding='utf-8') as f:
            f.write(f"=== 분석 에러 로그 ({datetime.now().strftime('%Y-%m-%d %H:%M:%S')}) ===\n\n")
            for i, err in enumerate(self.errors, 1):
                f.write(f"[{i}] {err['time']} | {err['category']} | {err['ticker']} | {err['script']}\n")
                f.write(f"    오류: {err['message']}\n")
                if err['stderr']:
                    # stderr 첫 5줄만
                    stderr_lines = err['stderr'].strip().splitlines()[:5]
                    for line in stderr_lines:
                        f.write(f"    > {line}\n")
                f.write("\n")

    def print_summary(self):
        if not self.errors:
            print("\n  오류 없음 - 전체 분석 정상 완료")
            return
        print(f"\n  [경고] {len(self.errors)}건의 오류 발생:")
        for err in self.errors:
            ticker_str = f" ({err['ticker']})" if err['ticker'] else ""
            print(f"    - {err['category']}{ticker_str}: {err['message']}")


# ====================================================================
# 6. 드라이런 (실행 계획 출력)
# ====================================================================
def print_dry_run(sectors, skip_macro, skip_portfolio, date_str):
    """실행할 작업 목록만 출력하고 종료."""
    print("\n" + "=" * 60)
    print("  [DRY RUN] 실행 계획")
    print("=" * 60)
    print(f"  분석 날짜: {date_str}")
    print(f"  출력 경로: output/daily/{date_str}/")

    total_tasks = 0

    if not skip_macro:
        print(f"\n  [매크로 분석]")
        print(f"    -> fed_macro_analyzer.py")
        total_tasks += 1

    for sector_key, sector_info in sectors.items():
        sector_name = sector_info["name"]
        tickers = sector_info["tickers"]
        print(f"\n  [{sector_name}]")
        for ticker, name in tickers.items():
            print(f"    -> {name}({ticker}): 재무분석, 레짐분석, 심리분석")
            total_tasks += 3
        if not skip_portfolio:
            ticker_list = ",".join(tickers.keys())
            print(f"    -> 포트폴리오 분석: {ticker_list}")
            total_tasks += 1

    print(f"\n  총 실행 작업: {total_tasks}건")
    print(f"  예상 소요 시간: 약 {total_tasks * 20 // 60}분 ~ {total_tasks * 40 // 60}분")
    print("=" * 60)


# ====================================================================
# 7. GitHub Pages 자동 업데이트
# ====================================================================
def _console_safe(value):
    """cp949 콘솔에서 출력할 수 없는 글자를 바꿉니다 (git 오류 문구 출력용)."""
    enc = getattr(sys.stdout, "encoding", None) or "utf-8"
    return str(value).encode(enc, "replace").decode(enc)


def _sync_dashboard_repo():
    """대시보드 생성 전에 원격을 받아옵니다 (실패해도 분석은 계속)."""
    try:
        if dashboard_push.sync(BASE_DIR):
            print("  [GitHub Pages] 원격 최신 데이터 받아오기 완료")
    except Exception as e:
        print(f"  [GitHub Pages] 원격 받아오기 실패: {_console_safe(e)}")


def _send_push_failure_alert(error):
    """대시보드 push 실패를 텔레그램으로 알립니다. 알림이 실패해도 분석은 계속합니다."""
    try:
        env_vars = _parse_env_file(os.path.join(CONFIG_DIR, ".env"))
        bot_token = env_vars.get("TELEGRAM_FINANCE_BOT_TOKEN")
        chat_id = env_vars.get("TELEGRAM_FINANCE_CHAT_ID")
        if not bot_token or not chat_id:
            print("  [GitHub Pages] 실패 알림 생략 (텔레그램 설정 없음)")
            return
        # git 오류 문구의 원격 주소에 든 자격증명(https://user:token@...)은 가린다
        reason = re.sub(r"://[^/\s]+@", "://***@", str(error))[:500]
        _telegram_send_message(bot_token, chat_id, (
            "[경고] 대시보드 push 실패\n"
            f"시각: {datetime.now():%Y-%m-%d %H:%M}\n"
            f"원인: {reason}\n"
            "공개 대시보드에 이번 로컬 분석이 반영되지 않았습니다."))
        print("  [GitHub Pages] 실패 알림 전송 완료")
    except Exception as e:
        print(f"  [GitHub Pages] 실패 알림 전송 실패: {_console_safe(e)}")


def _auto_push_dashboard(date_str):
    """원격을 받아온 뒤 대시보드 데이터를 커밋하고 GitHub에 push합니다."""
    formatted = f"{date_str[:4]}-{date_str[4:6]}-{date_str[6:]}"
    try:
        print(f"  [GitHub Pages] {dashboard_push.publish(BASE_DIR, f'Update dashboard data ({formatted})')}")
    except Exception as e:
        print(f"  [GitHub Pages] push 실패: {_console_safe(e)}")
        _send_push_failure_alert(e)


# ====================================================================
# 8. 종합 요약 생성
# ====================================================================
def generate_summary(date_str, macro_info, sector_results, portfolio_results, daily_dir):
    """종합요약 텍스트 파일 생성."""
    filepath = os.path.join(daily_dir, f"종합요약_{date_str}.txt")

    lines = []
    lines.append(f"=== 일일 섹터 분석 요약 ({date_str[:4]}-{date_str[4:6]}-{date_str[6:]}) ===")
    lines.append("")

    # 매크로 환경
    lines.append("[매크로 환경]")
    if macro_info:
        lines.append(f"- 경기 사이클: {macro_info.get('cycle_stage', 'N/A')}")
        lines.append(f"- 금리: {macro_info.get('rate_cycle', 'N/A')} (FFR {macro_info.get('ffr', 'N/A')})")
        lines.append(f"- 인플레이션: {macro_info.get('inflation_status', 'N/A')} (CPI {macro_info.get('cpi', 'N/A')})")
    else:
        lines.append("- 매크로 분석 건너뜀 또는 실패")
    lines.append("")

    # 섹터별 요약
    lines.append("[섹터별 요약]")
    for sector_key, results in sector_results.items():
        sector_name = results.get("name", sector_key)
        lines.append(f"{sector_name}:")
        ticker_results = results.get("tickers", {})
        for ticker, info in ticker_results.items():
            name = info.get("name", ticker)
            regime = info.get("regime", "N/A")
            sentiment_label = info.get("sentiment_label", "N/A")
            sentiment_score = info.get("sentiment_score", "N/A")
            if sentiment_score != "N/A":
                lines.append(f"  {name} - 레짐: {regime} / 심리: {sentiment_label}({sentiment_score})")
            else:
                lines.append(f"  {name} - 레짐: {regime} / 심리: {sentiment_label}")
        lines.append("")

    # 포트폴리오 하이라이트
    if portfolio_results:
        lines.append("[포트폴리오 하이라이트]")
        best_sharpe = None
        best_sector = None
        worst_sharpe = None
        worst_sector = None

        for sector_key, info in portfolio_results.items():
            sharpe_str = info.get("sharpe", "N/A")
            if sharpe_str == "N/A":
                continue
            try:
                sharpe_val = float(sharpe_str)
            except (ValueError, TypeError):
                continue
            if best_sharpe is None or sharpe_val > best_sharpe:
                best_sharpe = sharpe_val
                best_sector = info.get("name", sector_key)
            if worst_sharpe is None or sharpe_val < worst_sharpe:
                worst_sharpe = sharpe_val
                worst_sector = info.get("name", sector_key)

        if best_sector:
            lines.append(f"- 최고 Sharpe 섹터: {best_sector} ({best_sharpe:.2f})")
        if worst_sector:
            lines.append(f"- 최저 Sharpe 섹터: {worst_sector} ({worst_sharpe:.2f})")
        if not best_sector:
            lines.append("- Sharpe 비율 데이터 없음")
        lines.append("")

    # 생성 시각
    lines.append(f"[생성 시각] {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    with open(filepath, 'w', encoding='utf-8') as f:
        f.write("\n".join(lines))

    return filepath


# ====================================================================
# 8. 메인 실행
# ====================================================================
def main():
    parser = argparse.ArgumentParser(
        description="일일 섹터별 종합 분석 시스템",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument('--sectors', default=None,
                        help='분석할 섹터 (쉼표 구분, 예: IT,DEFENSE). 생략시 전체')
    parser.add_argument('--skip-macro', action='store_true',
                        help='매크로 분석 건너뛰기')
    parser.add_argument('--skip-portfolio', action='store_true',
                        help='포트폴리오 분석 건너뛰기')
    parser.add_argument('--reset-config', action='store_true',
                        help='섹터 설정 파일 초기화')
    parser.add_argument('--dry-run', action='store_true',
                        help='실행 계획만 출력')
    args = parser.parse_args()

    # 실행 시각
    start_time = time.time()
    now = datetime.now()
    date_str = now.strftime('%Y%m%d')
    date_display = now.strftime('%Y-%m-%d %H:%M:%S')

    print("\n" + "=" * 60)
    print("  일일 섹터별 종합 분석 시스템")
    print(f"  실행 시각: {date_display}")
    print("=" * 60)

    # 설정 로드
    all_sectors = ensure_config(reset=args.reset_config)
    if args.reset_config:
        print("  설정 초기화 완료.")
        if not args.dry_run and not args.sectors:
            # reset-config만 요청한 경우 종료하지 않고 계속 진행
            pass

    # 섹터 필터링
    if args.sectors:
        requested = [s.strip().upper() for s in args.sectors.split(',')]
        sectors = {}
        for key in requested:
            if key in all_sectors:
                sectors[key] = all_sectors[key]
            else:
                print(f"  [경고] 알 수 없는 섹터: {key} (건너뜀)")
                print(f"         사용 가능: {', '.join(all_sectors.keys())}")
        if not sectors:
            print("  [오류] 유효한 섹터가 없습니다.")
            sys.exit(1)
    else:
        sectors = all_sectors

    # 드라이런
    if args.dry_run:
        print_dry_run(sectors, args.skip_macro, args.skip_portfolio, date_str)
        return

    # 출력 디렉토리 생성
    daily_dir = create_output_dirs(date_str, sectors, args.skip_macro, args.skip_portfolio)
    # output 폴더도 보장
    Path(SCRIPT_OUTPUT_DIR).mkdir(parents=True, exist_ok=True)

    # 에러 로거
    error_logger = ErrorLogger()

    # 전체 진행 카운트 (매크로 1 + 섹터 수)
    total_steps = len(sectors)
    if not args.skip_macro:
        total_steps += 1
    current_step = 0
    total_files = 0

    # 결과 저장
    macro_info = None
    prev_geo_score = None
    sector_results = {}
    portfolio_results = {}

    # ----------------------------------------------------------------
    # Step 1: 매크로 분석
    # ----------------------------------------------------------------
    if not args.skip_macro:
        current_step += 1
        print(f"\n[{current_step}/{total_steps}] 매크로 경제 분석...")

        result = run_script(SCRIPTS["macro"], [], "매크로 분석")

        if result["success"]:
            print(f"  완료 ({format_elapsed(result['elapsed'])})")
            macro_info = parse_macro_stdout(result["stdout"])

            # 파일 이동
            macro_file = FILE_PATTERNS["macro"].format(date=date_str)
            dest_dir = os.path.join(daily_dir, "macro")
            moved = move_output_file(macro_file, dest_dir)
            if moved:
                total_files += 1
        else:
            print(f"  실패 ({format_elapsed(result['elapsed'])})")
            error_logger.add("매크로", "", "fed_macro_analyzer.py",
                             "실행 실패", result["stderr"])

    # ----------------------------------------------------------------
    # Step 1.5: 지정학 리스크 분석
    # ----------------------------------------------------------------
    if not args.skip_macro:
        print(f"\n  |- 지정학 리스크 분석...")

        # Load previous geopolitical risk score for comparison
        prev_geo_score = _load_previous_geo_risk_score()

        result = run_script(SCRIPTS["geopolitical"], [], "지정학 리스크 분석")

        if result["success"]:
            print(f"     완료 ({format_elapsed(result['elapsed'])})")
            geo_file = FILE_PATTERNS["geopolitical"].format(date=date_str)
            dest_dir = os.path.join(daily_dir, "macro")
            moved = move_output_file(geo_file, dest_dir)
            if moved:
                total_files += 1

            # After successful geopolitical analysis, check for risk score change
            curr_geo_score = _get_current_geo_risk_score(daily_dir, date_str)
            if prev_geo_score is not None and curr_geo_score is not None:
                change = abs(curr_geo_score - prev_geo_score)
                if change >= 5:
                    _send_geo_alert(prev_geo_score, curr_geo_score, daily_dir, date_str)
                else:
                    print(f"  [지정학] 리스크 변동 {change:.1f}p (임계값 5p 미만, 알림 생략)")
            elif curr_geo_score is not None:
                print(f"  [지정학] 현재 리스크 점수: {curr_geo_score} (이전 데이터 없음)")
        else:
            print(f"     실패 ({format_elapsed(result['elapsed'])})")
            error_logger.add("지정학", "", "geopolitical_analyzer.py",
                             "실행 실패", result["stderr"])

    # ----------------------------------------------------------------
    # Step 2 & 3: 섹터별 분석 + 포트폴리오
    # ----------------------------------------------------------------
    for sector_key, sector_info in sectors.items():
        current_step += 1
        sector_name = sector_info["name"]
        safe_sector_name = sector_name.replace("/", "_")
        tickers = sector_info["tickers"]

        print(f"\n[{current_step}/{total_steps}] {sector_name} 섹터 분석...")
        sector_start = time.time()

        sector_results[sector_key] = {
            "name": sector_name,
            "tickers": {},
        }

        dest_dir = os.path.join(daily_dir, safe_sector_name)

        # 각 종목 분석
        for ticker, ticker_name in tickers.items():
            sector_results[sector_key]["tickers"][ticker] = {
                "name": ticker_name,
                "regime": "N/A",
                "sentiment_label": "N/A",
                "sentiment_score": "N/A",
            }

            # (a) 재무 분석
            print(f"  |- {ticker_name}({ticker}) 재무분석...", end=" ", flush=True)
            result = run_ticker_script(SCRIPTS["financial"], ["--ticker", ticker],
                                       f"{ticker_name} 재무분석")
            if result["success"]:
                print("완료")
                # 파일 이동 (금융분석 xlsx + metrics json)
                fname = FILE_PATTERNS["financial"].format(
                    ticker=ticker.upper() if not ticker[0].isdigit() else ticker,
                    date=date_str,
                )
                moved = move_output_file(fname, dest_dir)
                if moved:
                    total_files += 1
                # metrics json도 이동
                json_fname = FILE_PATTERNS["metrics"].format(
                    ticker=ticker.upper() if not ticker[0].isdigit() else ticker,
                )
                moved_json = move_output_file(json_fname, dest_dir)
                if moved_json:
                    total_files += 1
            else:
                print("실패")
                error_logger.add(sector_name, ticker, "financial_analyzer.py",
                                 f"{ticker_name}({ticker}) 재무분석 실패", failure_detail(result))

            # (b) HMM 레짐 분석
            print(f"  |- {ticker_name}({ticker}) 레짐분석...", end=" ", flush=True)
            result = run_ticker_script(SCRIPTS["hmm"], ["--ticker", ticker],
                                       f"{ticker_name} 레짐분석")
            if result["success"]:
                print("완료")
                regime = parse_regime_stdout(result["stdout"])
                sector_results[sector_key]["tickers"][ticker]["regime"] = regime
                # 파일 이동
                fname = FILE_PATTERNS["hmm"].format(
                    ticker=ticker.upper() if not ticker[0].isdigit() else ticker,
                    date=date_str,
                )
                moved = move_output_file(fname, dest_dir)
                if moved:
                    total_files += 1
            else:
                print("실패")
                error_logger.add(sector_name, ticker, "hmm_regime_detector.py",
                                 f"{ticker_name}({ticker}) 레짐분석 실패", failure_detail(result))

            # (c) 심리 분석
            print(f"  |- {ticker_name}({ticker}) 심리분석...", end=" ", flush=True)
            result = run_ticker_script(SCRIPTS["sentiment"], ["--ticker", ticker],
                                       f"{ticker_name} 심리분석")
            if result["success"]:
                print("완료")
                label, score = parse_sentiment_stdout(result["stdout"])
                sector_results[sector_key]["tickers"][ticker]["sentiment_label"] = label
                sector_results[sector_key]["tickers"][ticker]["sentiment_score"] = score
                # 파일 이동
                fname = FILE_PATTERNS["sentiment"].format(
                    ticker=ticker.upper() if not ticker[0].isdigit() else ticker,
                    date=date_str,
                )
                moved = move_output_file(fname, dest_dir)
                if moved:
                    total_files += 1
            else:
                print("실패")
                error_logger.add(sector_name, ticker, "news_sentiment_analyzer.py",
                                 f"{ticker_name}({ticker}) 심리분석 실패", failure_detail(result))

        # 섹터 포트폴리오 분석
        if not args.skip_portfolio and len(tickers) >= 2:
            ticker_list = ",".join(tickers.keys())
            print(f"  |- {sector_name} 포트폴리오 분석...", end=" ", flush=True)
            result = run_script(SCRIPTS["portfolio"], ["--tickers", ticker_list],
                                f"{sector_name} 포트폴리오")
            if result["success"]:
                print("완료")
                sharpe = parse_portfolio_stdout(result["stdout"])
                portfolio_results[sector_key] = {
                    "name": sector_name,
                    "sharpe": sharpe,
                }
                # 파일 이동
                port_fname = FILE_PATTERNS["portfolio"].format(date=date_str)
                port_dest_dir = os.path.join(daily_dir, "포트폴리오")
                # 포트폴리오 파일은 섹터별로 이름 변경
                src_path = os.path.join(SCRIPT_OUTPUT_DIR, port_fname)
                if os.path.exists(src_path):
                    dest_fname = f"{safe_sector_name}_포트폴리오_{date_str}.xlsx"
                    dst_path = os.path.join(port_dest_dir, dest_fname)
                    if os.path.exists(dst_path):
                        os.remove(dst_path)
                    shutil.move(src_path, dst_path)
                    total_files += 1
            else:
                print("실패")
                error_logger.add(sector_name, "", "portfolio_analyzer.py",
                                 f"{sector_name} 포트폴리오 분석 실패", result["stderr"])

        sector_elapsed = time.time() - sector_start
        print(f"  섹터 완료 ({format_elapsed(sector_elapsed)})")

    # ----------------------------------------------------------------
    # Step 4: 종합 요약 생성
    # ----------------------------------------------------------------
    print(f"\n종합 요약 생성 중...", end=" ", flush=True)
    summary_path = generate_summary(date_str, macro_info, sector_results,
                                    portfolio_results, daily_dir)
    total_files += 1
    print("완료")

    # Excel 종합보고서 생성
    summary_excel_script = os.path.join(BASE_DIR, "generate_summary_excel.py")
    if os.path.exists(summary_excel_script):
        print(f"\nExcel 종합보고서 생성 중...", end=" ", flush=True)
        excel_result = run_script(
            summary_excel_script,
            ["--date", date_str, "--daily-dir", daily_dir],
            "Excel 종합보고서",
        )
        if excel_result and excel_result["success"]:
            total_files += 1
            print("완료")
        else:
            print("실패 (Excel 보고서 생략)")
    else:
        print(f"\n[경고] generate_summary_excel.py 파일을 찾을 수 없습니다: {summary_excel_script}")

    # 대시보드 데이터 생성 (docs/data.json)
    dashboard_script = os.path.join(BASE_DIR, "generate_dashboard_data.py")
    if os.path.exists(dashboard_script):
        _sync_dashboard_repo()  # 대시보드는 docs/*.json을 모아 만들므로 먼저 받는다
        print(f"\n대시보드 데이터 생성 중...", end=" ", flush=True)
        dash_result = run_script(
            dashboard_script,
            ["--date", date_str, "--daily-dir", daily_dir],
            "대시보드 데이터",
        )
        if dash_result and dash_result["success"]:
            total_files += 1
            print("완료")
            # GitHub Pages 자동 업데이트 (push)
            _auto_push_dashboard(date_str)
        else:
            print("실패 (대시보드 데이터 생략)")
    else:
        print(f"\n[경고] generate_dashboard_data.py 파일을 찾을 수 없습니다.")

    # 에러 로그 저장
    error_log_path = os.path.join(daily_dir, "errors.log")
    error_logger.save(error_log_path)
    if error_logger.errors:
        total_files += 1

    # ----------------------------------------------------------------
    # 최종 보고
    # ----------------------------------------------------------------
    total_elapsed = time.time() - start_time

    print("\n" + "=" * 60)
    print("  분석 완료!")
    print(f"  총 소요 시간: {format_elapsed(total_elapsed)}")
    print(f"  생성 파일: {total_files}개")
    print(f"  저장 위치: output/daily/{date_str}/")
    if error_logger.errors:
        print(f"  오류: {len(error_logger.errors)}건 (errors.log 참조)")
    print("=" * 60)

    error_logger.print_summary()

    # ----------------------------------------------------------------
    # 회로 차단기 체크 (일일 손실률 임계값 초과 시 긴급 알림)
    # ----------------------------------------------------------------
    print(f"\n회로 차단기 체크 중...")
    _check_circuit_breakers(sectors, date_str)

    # ----------------------------------------------------------------
    # 텔레그램 전송
    # ----------------------------------------------------------------
    send_telegram_report(daily_dir, date_str, prev_geo_score)


# ====================================================================
# 텔레그램 전송 기능
# ====================================================================
def _parse_env_file(env_path: str) -> dict:
    """config/.env 파일을 파싱합니다 (따옴표, 주석 처리)."""
    env_vars = {}
    if not os.path.exists(env_path):
        return env_vars
    with open(env_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip()
            # 인라인 주석 제거 (따옴표 밖의 #만)
            if not value.startswith(("'", '"')) and "#" in value:
                value = value.split("#")[0].strip()
            # 따옴표 제거
            if len(value) >= 2 and value[0] == value[-1] and value[0] in ("'", '"'):
                value = value[1:-1]
            env_vars[key] = value
    return env_vars



def send_telegram_report(daily_dir: str, date_str: str, prev_geo=None):
    """분석 완료 후 텔레그램으로 요약 보고서를 전송합니다."""
    # .env에서 토큰/chat_id 로드
    env_path = os.path.join(CONFIG_DIR, ".env")
    env_vars = _parse_env_file(env_path)
    bot_token = env_vars.get("TELEGRAM_FINANCE_BOT_TOKEN")
    chat_id = env_vars.get("TELEGRAM_FINANCE_CHAT_ID")

    if not bot_token or not chat_id:
        print("\n  [텔레그램] 봇 토큰 또는 chat_id가 설정되지 않았습니다. 전송 건너뜀.")
        return

    # 종합요약 파일 읽기
    summary_path = os.path.join(daily_dir, f"종합요약_{date_str}.txt")
    if not os.path.exists(summary_path):
        print(f"\n  [텔레그램] 종합요약 파일이 없습니다: {summary_path}")
        return

    with open(summary_path, "r", encoding="utf-8") as f:
        summary_text = f.read()

    # 헤더 조립 후 전체 길이 기준으로 truncate (텔레그램 제한: 4096자)
    header = f"AI Finance Report ({date_str})\n{'='*35}\n\n"
    max_body = 4096 - len(header) - 50  # 여유 50자
    if len(summary_text) > max_body:
        summary_text = summary_text[:max_body] + "\n\n... (Excel 참조)"
    message = header + summary_text

    print(f"\n  텔레그램 전송 중...", end=" ", flush=True)

    try:
        _telegram_send_message(bot_token, chat_id, message)
        print("완료")
    except Exception as e:
        print(f"실패: {e}")

    # 상세 보고 (AI 코멘트 · 주가 · 지정학 · 포트폴리오)
    _send_telegram_detail(bot_token, chat_id, date_str, prev_geo)

    # Excel 파일도 전송
    excel_path = os.path.join(daily_dir, f"종합보고서_{date_str}.xlsx")
    if os.path.exists(excel_path):
        print(f"  Excel 보고서 전송 중...", end=" ", flush=True)
        try:
            _telegram_send_document(bot_token, chat_id, excel_path, f"종합보고서_{date_str}.xlsx")
            print("완료")
        except Exception as e:
            print(f"실패: {e}")


def _send_telegram_detail(bot_token: str, chat_id: str, date_str: str, prev_geo=None):
    """docs/data.json으로 만든 상세 보고를 전송합니다. 실패해도 나머지 전송은 계속합니다."""
    print("  상세 보고 전송 중...", end=" ", flush=True)
    try:
        import telegram_detail
        with open(os.path.join(BASE_DIR, "docs", "data.json"), "r", encoding="utf-8") as f:
            data = json.load(f)
        if not telegram_detail.is_current(data, date_str):
            print(f"건너뜀 (data.json이 {date_str} 것이 아님)")
            return
        for part in telegram_detail.build_messages(data, ensure_config(), prev_geo):
            _telegram_send_message(bot_token, chat_id, part)
        print("완료")
    except Exception as e:
        print(f"실패: {e}")


def _telegram_send_message(bot_token: str, chat_id: str, text: str):
    """텔레그램 Bot API로 메시지를 전송합니다 (plain text, HTML 없음)."""
    url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
    data = urllib.parse.urlencode({
        "chat_id": chat_id,
        "text": text,
    }).encode("utf-8")

    req = urllib.request.Request(url, data=data, method="POST")
    with urllib.request.urlopen(req, timeout=30) as resp:
        result = json.loads(resp.read().decode("utf-8"))
        if not result.get("ok"):
            raise RuntimeError(f"Telegram API error: {result}")


def _telegram_send_document(bot_token: str, chat_id: str, file_path: str, filename: str):
    """텔레그램 Bot API로 파일을 전송합니다 (multipart/form-data)."""
    url = f"https://api.telegram.org/bot{bot_token}/sendDocument"
    boundary = "----PythonFormBoundary"

    with open(file_path, "rb") as f:
        file_data = f.read()

    body = (
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="chat_id"\r\n\r\n'
        f"{chat_id}\r\n"
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="document"; filename="{filename}"\r\n'
        f"Content-Type: application/octet-stream\r\n\r\n"
    ).encode("utf-8") + file_data + f"\r\n--{boundary}--\r\n".encode("utf-8")

    req = urllib.request.Request(
        url,
        data=body,
        method="POST",
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        result = json.loads(resp.read().decode("utf-8"))
        if not result.get("ok"):
            raise RuntimeError(f"Telegram API error: {result}")


# ====================================================================
# 지정학 리스크 알림 기능
# ====================================================================
def _load_previous_geo_risk_score() -> float:
    """이전 실행의 지정학 리스크 점수를 로드합니다."""
    data_json = os.path.join(BASE_DIR, "docs", "data.json")
    try:
        with open(data_json, "r", encoding="utf-8") as f:
            data = json.load(f)
        score = data.get("geopolitical", {}).get("risk_score")
        return float(score) if score is not None else None
    except Exception:
        return None


def _get_current_geo_risk_score(daily_dir: str, date_str: str) -> float:
    """현재 실행에서 생성된 지정학 리스크 점수를 읽습니다."""
    import openpyxl
    import re
    geo_path = os.path.join(daily_dir, "macro", f"지정학리스크_{date_str}.xlsx")
    try:
        wb = openpyxl.load_workbook(geo_path, data_only=True)
        ws = wb["리스크 대시보드"]
        # Row 6 col B contains something like "[주의]  77.6/100"
        thermometer = str(ws.cell(6, 2).value or "")
        m = re.match(r"\[.+?\]\s+([\d.]+)/100", thermometer)
        wb.close()
        if m:
            return float(m.group(1))
    except Exception:
        pass
    return None


def _send_geo_alert(prev_score, curr_score, daily_dir, date_str):
    """지정학 리스크 급등 시 텔레그램 긴급 알림을 전송합니다."""
    env_path = os.path.join(CONFIG_DIR, ".env")
    env_vars = _parse_env_file(env_path)
    bot_token = env_vars.get("TELEGRAM_FINANCE_BOT_TOKEN")
    chat_id = env_vars.get("TELEGRAM_FINANCE_CHAT_ID")
    if not bot_token or not chat_id:
        return

    change = curr_score - (prev_score or 0)
    direction = "상승" if change > 0 else "하락"

    # Determine severity
    if abs(change) >= 15:
        severity = "🔴 긴급"
    elif abs(change) >= 10:
        severity = "🟠 경고"
    else:
        severity = "🟡 주의"

    message = (
        f"{severity} 지정학 리스크 변동 알림\n"
        f"{'='*30}\n\n"
        f"리스크 점수: {prev_score or 'N/A'} → {curr_score} ({direction} {abs(change):.1f}p)\n"
        f"분석 시각: {date_str}\n\n"
        f"대시보드에서 상세 내용을 확인하세요:\n"
        f"https://15678910.github.io/ai-finance/"
    )

    try:
        _telegram_send_message(bot_token, chat_id, message)
        print(f"  [지정학 알림] 전송 완료 ({severity})")
    except Exception as e:
        print(f"  [지정학 알림] 전송 실패: {e}")


# ====================================================================
# 회로 차단기 알림 기능
# ====================================================================
def _last_two_from_history(symbol: str, stock):
    """일봉의 마지막 두 종가. 하루치가 비었거나 이틀치 변동이면 None."""
    closes = stock.history(period="5d")["Close"]
    if len(closes) < 2:
        return None
    prev_close, curr_close = float(closes.iloc[-2]), float(closes.iloc[-1])
    if not (prev_close > 0 and curr_close > 0):  # NaN도 걸러진다
        return None
    # 암호화폐는 쉬는 날이 없다. 날짜가 하루 넘게 벌어지면 빠진 날이 있는 것이다.
    if symbol.endswith("-USD") and hasattr(closes.index, "date"):
        if (closes.index[-1].date() - closes.index[-2].date()).days != 1:
            return None
    return prev_close, curr_close


def _last_two_from_quote(stock):
    """현재 시세의 (전일 종가, 현재가). 상세 보고의 등락률과 같은 출처다."""
    info = stock.info or {}
    curr = info.get("regularMarketPrice")
    prev = info.get("regularMarketPreviousClose") or info.get("previousClose")
    if not curr or not prev:
        return None
    prev, curr = float(prev), float(curr)
    return (prev, curr) if prev > 0 and curr > 0 else None


def _fetch_last_two_closes(yf, ticker: str):
    """(전일 종가, 최근 가격)을 반환합니다. 조회하지 못하면 None.

    섹터 설정의 국내 종목은 6자리 코드뿐이라 코스피(.KS), 코스닥(.KQ) 순으로 조회합니다.
    Yahoo 일봉은 자정 무렵 국내 최근 종가가 비거나 암호화폐의 하루가 빠지곤 한다.
    그때는 건너뛰지 않고 현재 시세로 계산한다.
    """
    symbols = [ticker + ".KS", ticker + ".KQ"] if ticker.isdigit() else [ticker]
    for symbol in symbols:
        stock = yf.Ticker(symbol)
        for fetch in (lambda: _last_two_from_history(symbol, stock),
                      lambda: _last_two_from_quote(stock)):
            try:
                found = fetch()
            except Exception:
                continue
            if found:
                return found
    return None


def _check_circuit_breakers(sectors: dict, date_str: str):
    """종목별 일일 손실률을 체크하고 임계값 초과 시 텔레그램 알림을 전송합니다.

    yfinance를 사용해 각 종목의 당일 등락률을 조회합니다.
    -2% 이하: 🟡 주의, -3% 이하: 🟠 경고, -5% 이하: 🔴 긴급
    """
    try:
        import yfinance as yf
    except ImportError:
        print("  [회로차단기] yfinance 미설치 (pip install yfinance)")
        return

    env_path = os.path.join(CONFIG_DIR, ".env")
    env_vars = _parse_env_file(env_path)
    bot_token = env_vars.get("TELEGRAM_FINANCE_BOT_TOKEN")
    chat_id = env_vars.get("TELEGRAM_FINANCE_CHAT_ID")
    if not bot_token or not chat_id:
        return

    alerts = []  # (severity, name, ticker, daily_change, sector_name)
    missing = []  # 시세를 받지 못한 종목명

    for sector_key, sector_info in sectors.items():
        sector_name = sector_info["name"]
        tickers = sector_info.get("tickers", {})

        for ticker, ticker_name in tickers.items():
            closes = _fetch_last_two_closes(yf, ticker)
            if closes is None:
                missing.append(ticker_name)
                continue
            prev_close, curr_close = closes
            daily_change = (curr_close - prev_close) / prev_close * 100

            if daily_change <= -5:
                alerts.append(("🔴 긴급", ticker_name, ticker, daily_change, sector_name))
            elif daily_change <= -3:
                alerts.append(("🟠 경고", ticker_name, ticker, daily_change, sector_name))
            elif daily_change <= -2:
                alerts.append(("🟡 주의", ticker_name, ticker, daily_change, sector_name))

    if missing:
        print(f"  [회로차단기] 시세 조회 실패 {len(missing)}종목: {', '.join(missing)}")

    if not alerts:
        print("  [회로차단기] 임계값 초과 종목 없음")
        return

    # 심각도 순 정렬 (긴급 → 경고 → 주의)
    severity_order = {"🔴 긴급": 0, "🟠 경고": 1, "🟡 주의": 2}
    alerts.sort(key=lambda x: severity_order.get(x[0], 3))

    # 메시지 조립
    lines = ["⚡ 회로 차단기 알림 ⚡", "=" * 25, ""]
    for severity, name, ticker, change, sector in alerts:
        lines.append(f"{severity} {name} ({sector}): {change:+.1f}%")

    lines.append("")
    if missing:
        lines.append(f"시세를 받지 못해 점검하지 못한 종목: {', '.join(missing)}")
    lines.append(f"분석 시각: {date_str}")
    lines.append("대시보드: https://15678910.github.io/ai-finance/")

    message = "\n".join(lines)

    try:
        _telegram_send_message(bot_token, chat_id, message)
        print(f"  [회로차단기] 알림 전송 완료 ({len(alerts)}건)")
    except Exception as e:
        print(f"  [회로차단기] 알림 전송 실패: {e}")


if __name__ == "__main__":
    main()
