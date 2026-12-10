"""대시보드 데이터를 원격과 맞춘 뒤 push한다 (daily_sector_analysis.py에서 사용).

Context: GitHub Actions가 같은 docs/data.json을 하루 수십 번 push한다.
Problem: 받아오지 않고 push하면 거부되고, 로컬 커밋이 쌓여 master가 갈라진다.
Solution:
  - sync(): 빨리감기(ff-only)로만 받는다. 실패하면 작업 폴더를 원래대로 둔다.
  - publish(): 받기 → 커밋 → push. 거부되면 방금 만든 커밋을 풀고 다시 시도한다.
    그래서 push에 실패해도 로컬 커밋이 쌓이지 않는다.
텍스트 병합(rebase -X theirs)은 JSON을 섞어 깨뜨릴 수 있어 data.json에는 쓰지 않는다.
"""
import json
import os
import subprocess

DATA = "docs/data.json"
FILES = (DATA, "docs/macro_cache.json")  # 이 실행이 새로 만드는 파일
ATTEMPTS = 3

# 이 PC의 분석이 만든 키. 나머지는 docs/*.json을 모은 값이라 원격 것이 더 최신이다.
LOCAL_KEYS = ("date", "generated_at", "macro", "macro_detail", "geopolitical", "portfolios",
              "insights", "sectors", "ai_commentary", "analysis_basis_at", "data_refreshed_at")


class PushError(Exception):
    pass


def _git(repo, *args, check=True, timeout=120):
    env = dict(os.environ, GIT_TERMINAL_PROMPT="0")
    r = subprocess.run(["git", *args], cwd=repo, capture_output=True, text=True,
                       encoding="utf-8", errors="replace", timeout=timeout, env=env)
    if check and r.returncode != 0:
        raise PushError(f"git {args[0]} 실패: {(r.stderr or r.stdout).strip()[:300]}")
    return r


def _out(repo, *args):
    return _git(repo, *args).stdout.strip()


def _rebasing(repo):
    return any(os.path.exists(os.path.join(repo, ".git", d)) for d in ("rebase-merge", "rebase-apply"))


def _read(repo):
    saved = {}
    for f in FILES:
        path = os.path.join(repo, f)
        if os.path.exists(path):
            with open(path, "rb") as fh:
                saved[f] = fh.read()
    return saved


def _write(repo, saved):
    for f, content in saved.items():
        with open(os.path.join(repo, f), "wb") as fh:
            fh.write(content)


def sync(repo):
    """원격을 받아온다. 받은 것이 있으면 True. 실패하면 파일을 되돌리고 PushError."""
    if _rebasing(repo):
        raise PushError("중단된 rebase가 있음 - 수동 확인 필요")
    if _git(repo, "symbolic-ref", "-q", "HEAD", check=False).returncode != 0:
        raise PushError("브랜치 위가 아님(detached HEAD) - 수동 확인 필요")
    _git(repo, "fetch", "-q")
    behind, ahead = map(int, _out(repo, "rev-list", "--left-right", "--count", "@{u}...HEAD").split())
    if not behind:
        return False

    saved = _read(repo)
    try:
        # 생성 파일의 로컬 변경이 빨리감기를 막지 않게 잠시 되돌린다
        tracked = _out(repo, "ls-files", "--", *FILES).split()
        if tracked:
            _git(repo, "checkout", "-q", "HEAD", "--", *tracked)
        if ahead:
            try:
                _git(repo, "rebase", "-q", "@{u}")
            except PushError as e:
                raise PushError(f"push 안 된 로컬 커밋 {ahead}개를 원격 위로 옮기지 못함 - 수동 확인 필요 ({e})")
        else:
            _git(repo, "merge", "-q", "--ff-only", "@{u}")
    except Exception:
        if _rebasing(repo):  # 위에서 없음을 확인했으므로 이번에 시작한 rebase다
            _git(repo, "rebase", "--abort", check=False)
        _write(repo, saved)
        raise
    return True


def merge_data(remote, ours):
    """원격 data.json에 이 PC의 분석 결과만 얹는다."""
    return {**ours, **remote, **{k: ours[k] for k in LOCAL_KEYS if k in ours}}


def _version(data):
    return str(data.get("generated_at") or ""), str(data.get("data_refreshed_at") or "")


def _apply(repo, ours, base):
    """받아온 뒤 우리 결과를 다시 쓴다. 원격이 더 새 분석이면 False."""
    files = dict(ours)
    if _git(repo, "diff", "--quiet", base, "HEAD", "--", DATA, check=False).returncode != 0:
        with open(os.path.join(repo, DATA), encoding="utf-8") as fh:
            remote = json.load(fh)
        local = json.loads(ours[DATA].decode("utf-8"))
        if _version(remote) > _version(local):
            return False
        files[DATA] = json.dumps(merge_data(remote, local), ensure_ascii=False,
                                 indent=2, allow_nan=False).encode("utf-8")
    _write(repo, files)
    return True


def publish(repo, message):
    """생성 파일을 커밋하고 push한다. 결과 문구를 돌려주고, 실패하면 PushError."""
    ours = _read(repo)
    if DATA not in ours:
        raise PushError(f"{DATA} 없음")
    base = _out(repo, "rev-parse", "HEAD")
    error = ""
    for _ in range(ATTEMPTS):
        if sync(repo):
            try:
                newer = _apply(repo, ours, base)
            except Exception:
                _write(repo, ours)
                raise
            if not newer:
                return "원격 분석이 더 최신이라 push 생략"

        _git(repo, "add", "--", *ours)
        if _git(repo, "diff", "--cached", "--quiet", "--", *ours, check=False).returncode == 0:
            return "변경 없음"
        try:
            _git(repo, "commit", "-q", "-m", message, "--", *ours)
        except Exception:
            _git(repo, "reset", "-q", "--", *ours, check=False)
            raise
        try:
            _git(repo, "push", "-q")
            return "대시보드 업데이트 push 완료"
        except (PushError, subprocess.TimeoutExpired) as e:
            error = str(e)
            # 방금 만든 커밋만 푼다. 파일 내용과 다른 스테이징은 그대로 둔다.
            _git(repo, "reset", "-q", "--soft", "HEAD~1")
            _git(repo, "reset", "-q", "--", *ours)
            if "rejected" not in error and "cannot lock ref" not in error:
                raise PushError(error)  # 경합이 아닌 실패(네트워크·인증)는 다시 해도 같다
    raise PushError(f"{ATTEMPTS}회 시도 후 push 실패: {error}")
