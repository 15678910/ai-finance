"""시험 중 실제 텔레그램 전송을 막는다.

수집기의 run()을 시험하면 config/.env의 진짜 토큰으로 가짜 데이터가 전송된다(2026-12-10).
전송 함수가 여러 파일에 흩어져 있어, 공통 길목인 주소 조회에서 텔레그램 호스트를 막는다.
"""
import socket

_real_getaddrinfo = socket.getaddrinfo


def _blocked_getaddrinfo(host, *args, **kwargs):
    name = host.decode("ascii", "ignore") if isinstance(host, bytes) else str(host or "")
    name = name.lower().rstrip(".")
    if name == "telegram.org" or name.endswith(".telegram.org"):
        raise OSError("시험 중 텔레그램 전송 차단 (tests/conftest.py)")
    return _real_getaddrinfo(host, *args, **kwargs)


socket.getaddrinfo = _blocked_getaddrinfo
