"""KRX 통계를 로그인 없이 읽기 위한 pykrx 불러오기.

Context: 2026-12-25 KRX가 데이터 상품 구매 이력이 없는 회원 정보를 파기하고 통계 화면을 로그인 없이
  열었다. 저장된 아이디로 로그인하면 CD005 '아이디 미존재'로 거부된다.
Problem: pykrx는 import하는 순간 KRX_ID/KRX_PW가 있으면 로그인을 시도하고 아이디를 화면에 출력한다.
Solution: 두 값을 이 프로세스에서만 비운 뒤 불러온다. Windows에 저장된 값은 건드리지 않는다.

GitHub 데이터센터 IP 차단은 그대로라 KRX 수집기는 계속 로컬 전용이다.
"""
import contextlib
import io
import os


def load_stock():
    """로그인 없는 pykrx.stock. 불러오지 못하면 예외를 그대로 올린다."""
    os.environ.pop("KRX_ID", None)
    os.environ.pop("KRX_PW", None)
    with contextlib.redirect_stdout(io.StringIO()):   # "로그인 실패" 안내문이 장애로 오해되지 않게
        from pykrx import stock
    return stock
