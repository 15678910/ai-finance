"""시험이 실제 텔레그램으로 전송하지 못하는지 확인한다 (토큰은 가짜)."""
import os
import socket
import sys
import urllib.request

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

URL = "https://api.telegram.org/botFAKE/getMe"


@pytest.mark.parametrize("host", ["api.telegram.org", "API.Telegram.org.", b"api.telegram.org"])
def test_lookup_blocked(host):
    with pytest.raises(OSError, match="차단"):
        socket.getaddrinfo(host, 443)


def test_urllib_blocked():
    with pytest.raises(OSError, match="차단"):
        urllib.request.urlopen(URL, timeout=5)


def test_requests_blocked():
    requests = pytest.importorskip("requests")
    with pytest.raises(requests.exceptions.ConnectionError):
        requests.get(URL, timeout=5)


def test_core_send_message_blocked():
    import core
    assert not core.send_message("시험", bot_token="FAKE", chat_id="1")


def test_other_hosts_still_resolve():
    assert socket.getaddrinfo("localhost", 80)
