"""core.telegram.send_message의 parse_mode 인자 (주요 인사 발언 카드는 HTML 모드)."""
import io
import json
import urllib.parse

from core import telegram


class _Resp(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def _capture(monkeypatch):
    seen = {}

    def fake_urlopen(req, timeout=10):
        seen["body"] = urllib.parse.parse_qs(req.data.decode("utf-8"))
        return _Resp(json.dumps({"ok": True}).encode())
    monkeypatch.setattr(telegram.urllib.request, "urlopen", fake_urlopen)
    return seen


def test_send_message_html_parse_mode(monkeypatch):
    seen = _capture(monkeypatch)
    assert telegram.send_message("<b>x</b>", bot_token="t", chat_id="c", parse_mode="HTML")
    assert seen["body"]["parse_mode"] == ["HTML"]


def test_send_message_default_has_no_parse_mode(monkeypatch):
    seen = _capture(monkeypatch)
    assert telegram.send_message("x", bot_token="t", chat_id="c")
    assert "parse_mode" not in seen["body"]
