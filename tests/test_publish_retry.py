"""로컬 게시(.bat)가 다른 git 작업과 겹쳐도 다시 시도해 올리는지 — 실제 cmd.exe와 임시 저장소로 확인한다.

2027-01-01 18:32: 배경 `git fetch`가 같은 순간 origin/master를 갱신해 pull이
`cannot lock ref`로 실패했고, 한 번에 포기해 그날 저녁 데이터가 게시되지 않았다.
"""
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
REAL = r'C:\Users\lacoi\Desktop\ai-finance'
GIT = r'C:\Program Files\Git\mingw64\bin\git.exe'
BATS = {
    'update_kospi_valuation': ('kospi_valuation_monitor.py', 'docs/kospi_valuation.json'),
    'speech_monitor': ('speech_monitor.py', 'docs/speech_digest.json'),
}
pytestmark = pytest.mark.skipif(sys.platform != 'win32' or not Path(GIT).exists(), reason='Windows + Git 전용')


def git(cwd, *args):
    return subprocess.run([GIT, '-c', 'user.name=t', '-c', 'user.email=t@example.com', *args],
                          cwd=cwd, check=True, capture_output=True, text=True, encoding='utf-8').stdout.strip()


@pytest.fixture(params=BATS)
def repo(request, tmp_path):
    name = request.param
    script, data = BATS[name]
    remote, work, other = tmp_path / 'remote.git', tmp_path / 'work', tmp_path / 'other'
    git(tmp_path, 'init', '-q', '--bare', '-b', 'master', str(remote))
    git(tmp_path, 'clone', '-q', str(remote), str(work))
    for k, v in (('user.name', 't'), ('user.email', 't@example.com')):
        git(work, 'config', k, v)
    (work / 'docs').mkdir()
    (work / data).write_text('{"v":0}')
    (work / 'note.txt').write_text('a')
    (work / '.gitignore').write_text('*.log\n*.bat\nalerts.txt\n__pycache__/\n')
    # 수집기와 텔레그램은 가짜로 바꾼다
    (work / 'core.py').write_text('def send_message(t):\n    open("alerts.txt", "a").write(t + "\\n")\n')
    (work / script).write_text(
        'import sys\n'
        'if "--alert" in sys.argv:\n    open("alerts.txt", "a").write(sys.argv[-1] + "\\n")\n'
        f'else:\n    open({data!r}, "w").write(\'{{"v":1}}\')\n')
    git(work, 'add', '-A')
    git(work, 'commit', '-qm', 'init')
    git(work, 'push', '-q', '-u', 'origin', 'master')
    # 원격이 앞서 있어야 pull이 origin/master를 갱신한다
    git(tmp_path, 'clone', '-q', str(remote), str(other))
    (other / 'else.txt').write_text('x')
    git(other, 'add', '-A')
    git(other, 'commit', '-qm', 'other work')
    git(other, 'push', '-q')

    text = (ROOT / f'{name}.bat').read_bytes().decode('utf-8')
    assert text.count(f'cd /d "{REAL}"') == 1
    text = text.replace(REAL, str(work)).replace(r'C:\Python313\python.exe', sys.executable)
    text = text.replace('set "WAIT=10"', 'set "WAIT=1"')
    assert REAL not in text                      # 시험이 진짜 저장소를 건드리면 안 된다
    (work / 'run.bat').write_bytes(text.encode('utf-8'))
    return work, remote, work / f'{name}.log', data


def run(work):
    env = {k: v for k, v in os.environ.items() if not k.startswith('GIT_')}
    subprocess.run(['cmd', '/c', 'run.bat'], cwd=work, env=env, stdin=subprocess.DEVNULL, timeout=120)


def alerts(work):
    f = work / 'alerts.txt'
    return [l for l in (f.read_text().splitlines() if f.exists() else []) if 'NOT updated by' not in l]


def test_retries_when_another_git_holds_the_ref(repo):
    work, remote, log, data = repo
    (work / 'note.txt').write_text('my edit')    # 커밋하지 않은 작업은 그대로 남아야 한다
    lock = work / '.git/refs/remotes/origin/master.lock'
    lock.write_text('')

    def release():
        for _ in range(400):
            if log.exists() and b'cannot lock ref' in log.read_bytes():
                break
            time.sleep(0.05)
        time.sleep(0.2)
        lock.unlink()
    t = threading.Thread(target=release)
    t.start()
    run(work)
    t.join()
    out = log.read_bytes().decode('utf-8', 'replace')
    assert 'cannot lock ref' in out              # 겹침이 실제로 일어났다
    assert 'PUSHED on master' in out
    assert git(remote, 'show', f'master:{data}') == '{"v":1}'
    assert (work / 'note.txt').read_text() == 'my edit'
    assert git(work, 'stash', 'list') == ''
    assert alerts(work) == []


def test_gives_up_with_one_alert_and_keeps_local_work(repo):
    work, remote, log, data = repo
    (work / 'note.txt').write_text('my edit')
    (work / '.git/refs/remotes/origin/master.lock').write_text('')
    run(work)
    out = log.read_bytes().decode('utf-8', 'replace')
    assert out.count('cannot lock ref') == 4
    assert 'PUSHED' not in out
    assert len(alerts(work)) == 1 and 'NOT published' in alerts(work)[0]
    assert (work / 'note.txt').read_text() == 'my edit'
    assert git(work, 'stash', 'list') == ''
    assert not (work / '.git/rebase-merge').exists()
    assert git(work, 'rev-list', '--count', '@{u}..HEAD') == '1'   # 커밋은 남아 다음 실행이 올린다


def test_publishes_first_time_without_waiting(repo):
    work, remote, log, data = repo
    run(work)
    out = log.read_bytes().decode('utf-8', 'replace')
    assert 'PUSHED on master' in out and 'retry' not in out
    assert alerts(work) == []
