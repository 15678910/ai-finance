import json
import os
import subprocess
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import dashboard_push as dp


def git(repo, *a):
    return subprocess.run(["git", *a], cwd=repo, check=True, capture_output=True, text=True, encoding="utf-8").stdout.strip()


def put(repo, name, value):
    path = os.path.join(str(repo), name)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(value, f, indent=2)


def get(repo, name=dp.DATA):
    with open(os.path.join(str(repo), name), encoding="utf-8") as f:
        return json.load(f)


def commit_push(repo, msg="actions"):
    git(repo, "add", "-A")
    git(repo, "commit", "-qm", msg)
    git(repo, "push", "-q")


@pytest.fixture
def repos(tmp_path):
    remote, pc, ci = tmp_path / "r.git", tmp_path / "pc", tmp_path / "ci"
    git(tmp_path, "init", "-q", "--bare", "-b", "master", str(remote))
    git(tmp_path, "clone", "-q", str(remote), str(pc))
    for k, v in (("user.name", "t"), ("user.email", "t@t")):
        git(pc, "config", k, v)
    git(pc, "checkout", "-qB", "master")
    put(pc, dp.DATA, {"generated_at": "2026-12-10 08:00:00", "sectors": "old", "sao": 1})
    put(pc, "docs/macro_cache.json", {"v": 1})
    put(pc, "docs/krx.json", {"v": 1})
    git(pc, "add", "-A")
    git(pc, "commit", "-qm", "init")
    git(pc, "push", "-qu", "origin", "master")
    git(tmp_path, "clone", "-q", str(remote), str(ci))
    for k, v in (("user.name", "ci"), ("user.email", "c@c")):
        git(ci, "config", k, v)
    return str(pc), str(ci)


def state(pc):
    git(pc, "fetch", "-q")
    return git(pc, "rev-list", "--left-right", "--count", "@{u}...HEAD").split()


def new_result(pc):
    put(pc, dp.DATA, {"generated_at": "2026-12-10 12:00:00", "sectors": "new", "sao": 1})
    put(pc, "docs/macro_cache.json", {"v": 2})


def test_plain_push(repos):
    pc, ci = repos
    new_result(pc)
    assert "완료" in dp.publish(pc, "m")
    assert state(pc) == ["0", "0"]


def test_remote_moved_keeps_both_sides(repos):
    pc, ci = repos
    put(ci, dp.DATA, {"generated_at": "2026-12-10 08:00:00", "sectors": "old", "sao": 2})
    put(ci, "docs/macro_cache.json", {"v": 9})
    commit_push(ci)
    new_result(pc)
    assert "완료" in dp.publish(pc, "m")
    assert state(pc) == ["0", "0"]
    assert get(pc) == {"generated_at": "2026-12-10 12:00:00", "sectors": "new", "sao": 2}
    assert get(pc, "docs/macro_cache.json") == {"v": 2}


def test_newer_remote_analysis_wins(repos):
    pc, ci = repos
    put(ci, dp.DATA, {"generated_at": "2026-12-10 13:00:00", "sectors": "ci"})
    commit_push(ci)
    new_result(pc)
    assert "생략" in dp.publish(pc, "m")
    assert get(pc)["sectors"] == "ci"
    assert state(pc) == ["0", "0"]


def test_race_between_fetch_and_push_is_retried(repos, monkeypatch):
    pc, ci = repos
    new_result(pc)
    real, fired = dp._git, []

    def racing(repo, *args, **kw):
        if args[0] == "push" and not fired:
            fired.append(1)
            put(ci, dp.DATA, {"generated_at": "2026-12-10 08:00:00", "sectors": "old", "sao": 3})
            commit_push(ci)
        return real(repo, *args, **kw)

    monkeypatch.setattr(dp, "_git", racing)
    assert "완료" in dp.publish(pc, "m")
    assert fired and state(pc) == ["0", "0"]
    assert get(pc)["sectors"] == "new" and get(pc)["sao"] == 3


def test_push_failure_leaves_no_commit(repos):
    pc, _ = repos
    new_result(pc)
    git(pc, "remote", "set-url", "--push", "origin", os.path.join(pc, "nowhere.git"))
    with pytest.raises(dp.PushError):
        dp.publish(pc, "m")
    assert state(pc) == ["0", "0"]
    assert get(pc)["sectors"] == "new"


def test_user_edits_survive_and_are_not_committed(repos):
    pc, ci = repos
    put(ci, dp.DATA, {"generated_at": "2026-12-10 08:00:00", "sao": 2})
    commit_push(ci)
    new_result(pc)
    put(pc, "docs/krx.json", {"v": "user"})
    git(pc, "add", "docs/krx.json")
    assert "완료" in dp.publish(pc, "m")
    assert get(pc, "docs/krx.json") == {"v": "user"}
    assert "docs/krx.json" in git(pc, "diff", "--cached", "--name-only")


def test_conflicting_user_edit_blocks_safely(repos):
    pc, ci = repos
    put(ci, "docs/krx.json", {"v": "ci"})
    commit_push(ci)
    new_result(pc)
    put(pc, "docs/krx.json", {"v": "user"})
    with pytest.raises(dp.PushError):
        dp.publish(pc, "m")
    assert get(pc)["sectors"] == "new" and get(pc, "docs/krx.json") == {"v": "user"}
    assert state(pc) == ["1", "0"]


def test_conflicting_rebase_is_aborted(repos):
    pc, ci = repos
    put(pc, "docs/krx.json", {"v": "dev"})
    git(pc, "commit", "-qam", "dev")
    head = git(pc, "rev-parse", "HEAD")
    put(ci, "docs/krx.json", {"v": "ci"})
    commit_push(ci)
    new_result(pc)
    with pytest.raises(dp.PushError):
        dp.publish(pc, "m")
    assert git(pc, "rev-parse", "HEAD") == head
    assert not dp._rebasing(pc)
    assert get(pc)["sectors"] == "new"


def test_same_analysis_refreshed_later_on_remote_wins():
    ours = {"generated_at": "2026-12-10 12:00:00", "data_refreshed_at": "2026-12-10 12:03:00"}
    assert dp._version({**ours, "data_refreshed_at": "2026-12-10 12:30:00"}) > dp._version(ours)
    assert dp._version({"generated_at": "2026-12-10 08:00:00", "data_refreshed_at": "2026-12-10 12:30:00"}) < dp._version(ours)


def test_new_local_key_is_kept():
    assert dp.merge_data({"sao": 2}, {"sao": 1, "brand_new": 5}) == {"sao": 2, "brand_new": 5}


def test_unpushed_commit_with_dirty_tree_is_reported(repos):
    pc, ci = repos
    put(pc, "docs/dev.json", {"v": 1})
    git(pc, "add", "-A")
    git(pc, "commit", "-qm", "dev")
    put(ci, "docs/ci.json", {"v": 1})
    commit_push(ci)
    new_result(pc)
    put(pc, "docs/krx.json", {"v": "user"})
    with pytest.raises(dp.PushError, match="수동 확인"):
        dp.publish(pc, "m")
    assert get(pc, "docs/krx.json") == {"v": "user"} and get(pc)["sectors"] == "new"


def test_failed_commit_leaves_nothing_staged(repos):
    pc, _ = repos
    hook = os.path.join(pc, ".git", "hooks", "pre-commit")
    os.makedirs(os.path.dirname(hook), exist_ok=True)
    with open(hook, "w", newline="\n") as f:
        f.write("#!/bin/sh\nexit 1\n")
    os.chmod(hook, 0o755)
    new_result(pc)
    with pytest.raises(dp.PushError):
        dp.publish(pc, "m")
    assert git(pc, "diff", "--cached", "--name-only") == ""


def test_detached_head_refused(repos):
    pc, _ = repos
    git(pc, "checkout", "-q", "--detach")
    with pytest.raises(dp.PushError):
        dp.sync(pc)


def test_sync_replaces_stale_generated_files(repos):
    pc, ci = repos
    put(ci, "docs/macro_cache.json", {"v": 9})
    commit_push(ci)
    put(pc, "docs/macro_cache.json", {"v": "stale"})
    assert dp.sync(pc) is True
    assert get(pc, "docs/macro_cache.json") == {"v": 9}


def _alerts(monkeypatch, publish, send=None):
    import daily_sector_analysis as dsa
    sent = []
    monkeypatch.setattr(dsa, "_parse_env_file", lambda _: {"TELEGRAM_FINANCE_BOT_TOKEN": "t", "TELEGRAM_FINANCE_CHAT_ID": "1"})
    monkeypatch.setattr(dsa, "_telegram_send_message", send or (lambda tok, chat, text: sent.append(text)))
    monkeypatch.setattr(dsa.dashboard_push, "publish", publish)
    dsa._auto_push_dashboard("20261210")
    return sent


def _fail(*_):
    raise dp.PushError("fatal: https://user:SECRET@github.com/x 접근 실패")


def test_push_failure_sends_alert_without_credentials(monkeypatch):
    sent = _alerts(monkeypatch, _fail)
    assert len(sent) == 1 and "push 실패" in sent[0] and "github.com/x" in sent[0]
    assert "SECRET" not in sent[0]


def test_push_success_sends_no_alert(monkeypatch):
    assert _alerts(monkeypatch, lambda *_: "변경 없음") == []


def test_alert_failure_does_not_stop_analysis(monkeypatch):
    def broken(*_):
        raise OSError("401")
    _alerts(monkeypatch, _fail, send=broken)
