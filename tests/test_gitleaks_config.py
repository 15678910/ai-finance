""".gitleaks.toml 예외가 사건 키 줄만 제외하고 다른 비밀값 줄은 통과시키지 않는지 확인."""

import os
import re

import pytest

tomllib = pytest.importorskip("tomllib")

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _config():
    with open(os.path.join(ROOT, ".gitleaks.toml"), "rb") as f:
        return tomllib.load(f)


def test_scope_is_line_regex_only():
    c = _config()
    assert c["extend"] == {"useDefault": True} and "rules" not in c
    assert set(c["allowlist"]) == {"description", "regexTarget", "regexes"}     # paths·commits·stopwords 로 넓히지 않는다
    assert c["allowlist"]["regexTarget"] == "line"


HEX12 = "0123" "4567" "89ab"      # 이 파일이 비밀값 검사에 걸리지 않도록 값은 조립해서 쓴다


def _line(name, value, tail=","):
    return f'      "{name}": "{value}"{tail}'


@pytest.mark.parametrize("line,allowed", [
    ("\n" + _line("key", HEX12), True),
    (_line("key", HEX12, ""), True),
    (_line("api_key", HEX12), False),
    (_line("key", HEX12 * 3), False),
    (_line("key", HEX12.upper()), False),
    (_line("key", HEX12[:-1] + "z"), False),
    (_line("key", HEX12) + _line("token", HEX12 * 2), False),
])
def test_only_event_key_line_is_allowed(line, allowed):
    assert any(re.search(r, line) for r in _config()["allowlist"]["regexes"]) is allowed
