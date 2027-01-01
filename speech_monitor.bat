@echo off
REM ============================================================
REM  Speech monitor (주요 인사 발언 요약) — every 15 minutes, local PC only.
REM  speech_monitor.py summarizes with the Claude Code subscription (claude -p),
REM  so it cannot run on GitHub Actions (cost ban: no Claude API billing).
REM    speech_monitor.py -> docs/speech_digest.json + docs/speech_monitor_state.json
REM  Digests (KST 08:00 / 21:30) are sent by the first run after each slot.
REM  Registered as Windows Scheduled Task "Speech Monitor" (MultipleInstances IgnoreNew).
REM  Git guards copied from update_kospi_valuation.bat — keep them in sync.
REM ============================================================
setlocal EnableDelayedExpansion
cd /d "C:\Users\lacoi\Desktop\ai-finance"
set "PY=C:\Python313\python.exe"
set "GIT=C:\Program Files\Git\mingw64\bin\git.exe"
set "LOG=speech_monitor.log"
set "PATHS=docs/speech_digest.json docs/speech_monitor_state.json"
set "PYTHONIOENCODING=utf-8"
set "PYTHONUTF8=1"

echo [%date% %time%] START >> "%LOG%"

REM 1) collect + summarize + send FIRST: Telegram alerts must not depend on git health.
REM    (lock file inside prevents overlapping runs)
"%PY%" speech_monitor.py >> "%LOG%" 2>&1
if errorlevel 1 (
  echo [%date% %time%] ERROR: speech_monitor.py failed - see above >> "%LOG%"
)

REM 2a) GIT SAFETY — before any commit. Only the dashboard push stops here.
REM    An interrupted "pull --rebase" left HEAD detached on 2026-10-08. Every later
REM    run committed there, every push failed, yet this script logged "PUSHED", so
REM    the public dashboard froze for 5.5 weeks. Do NOT auto-abort a stale rebase:
REM    "rebase --abort" resets the branch to its pre-rebase point and can discard
REM    commits made since. Stop, log, alert, and leave the repair to a human.
set "STUCK="
if exist ".git\rebase-merge" set "STUCK=1"
if exist ".git\rebase-apply" set "STUCK=1"
if defined STUCK (
  echo [%date% %time%] ERROR: interrupted rebase in .git - commit/push SKIPPED. Inspect, then "git rebase --quit" or --continue >> "%LOG%"
  call :alert "Speech monitor: dashboard push SKIPPED, interrupted git rebase in ai-finance. See speech_monitor.log"
  goto end
)
set "BR="
for /f "delims=" %%b in ('"%GIT%" symbolic-ref --short -q HEAD') do set "BR=%%b"
if not defined BR (
  REM Don't just "git checkout master": commits made on the detached HEAD would be stranded.
  echo [%date% %time%] ERROR: detached HEAD - commit/push SKIPPED. First "git branch rescue-detached HEAD", then compare with master before switching >> "%LOG%"
  call :alert "Speech monitor: dashboard push SKIPPED, ai-finance is on a detached HEAD. See speech_monitor.log"
  goto end
)

REM 2b) Keep only files that exist. One missing pathspec makes "git add" and "git commit"
REM      fail as a whole: 2026-12-07..09 published nothing because loan_balance.json was absent.
set "HAVE="
for %%p in (%PATHS%) do if exist "%%p" set "HAVE=!HAVE! %%p"
if not defined HAVE (
  echo [%date% %time%] no data files, skip >> "%LOG%"
  goto end
)
set "PATHS=!HAVE!"

REM 2c) commit only when the dashboard file changed. The state file changes on almost every
REM    run (seen URLs); committing it alone would push ~96 commits a day. speech_monitor.py
REM    rewrites speech_digest.json only on new content or a 60-minute heartbeat.
set "CHANGED="
for /f %%i in ('"%GIT%" status --porcelain -- docs/speech_digest.json') do set "CHANGED=1"
if not defined CHANGED (
  echo [%date% %time%] no change, skip >> "%LOG%"
  goto end
)

REM 2d) Publish only from master, and only when nothing else is waiting to be pushed:
REM     "git push" sends every unpushed local commit to the PUBLIC repo, not just ours
REM     (2026-12-18 security-review MEDIUM). A human pushes their own work first.
if not "!BR!"=="master" (
  echo [%date% %time%] SKIP publish: branch !BR! is not master >> "%LOG%"
  call :alert "Speech monitor: dashboard push SKIPPED, ai-finance is on branch !BR! (not master)."
  goto end
)
set "PRE="
REM     Earlier "[automated]" data commits (e.g. a push that failed last time) may go out.
REM     No quotes inside: a second quoted pair breaks cmd /c parsing in for /f (tested).
for /f "delims=" %%a in ('"%GIT%" rev-list --count --invert-grep --fixed-strings --grep=[automated] @{u}..HEAD 2^>nul') do set "PRE=%%a"
if not "!PRE!"=="0" (
  echo [%date% %time%] SKIP publish: !PRE! local commit^(s^) not pushed yet - not publishing them automatically >> "%LOG%"
  call :alert "Speech monitor: dashboard push SKIPPED, master has unpushed local commits. Push or reset them first."
  goto end
)

REM 3) commit ONLY our files ("-- paths" ignores anything else already staged),
REM    stash the rest of the worktree, rebase onto the remote, push, restore the stash.
"%GIT%" add -- %PATHS%
"%GIT%" commit -m "Update speech digest [automated]" -- %PATHS% >> "%LOG%" 2>&1
if errorlevel 1 (
  REM Without this check, rev-list below still reads 0 and the log says PUSHED with nothing committed.
  echo [%date% %time%] ERROR: commit FAILED - data NOT published >> "%LOG%"
  call :alert "Speech monitor: git commit FAILED, data NOT published. See speech_monitor.log"
  goto end
)

REM Retry: any other git in this repo (a background fetch, the other .bat) can update
REM origin/master at the same moment, and fetch then fails with "cannot lock ref"
REM (2027-01-01 18:32: one try, gave up, data published 28 minutes late). Push is rejected
REM the same way when GitHub Actions pushes in between.
REM Everything slow (fetch, push, waiting) runs with the worktree untouched. The stash is held
REM only for the local rebase: a file the other job rewrites meanwhile must not be lost.
REM Waits with ping: "timeout" needs a console.
set "WAIT=10"
set /a PINGS=WAIT+1
set "TRY=0"
call :mine
set "MINE0=!MINE!"
:sync
set /a TRY+=1
set "STEP=fetch"
"%GIT%" fetch >> "%LOG%" 2>&1
if errorlevel 1 goto again
REM Someone may have switched branch or committed while we waited. Pushing would publish
REM their unfinished work to the PUBLIC repo, so check again on every try and stop.
set "NOWBR="
for /f "delims=" %%b in ('"%GIT%" symbolic-ref --short -q HEAD') do set "NOWBR=%%b"
if not "!NOWBR!"=="!BR!" goto moved
call :mine
if not defined MINE goto moved
if !MINE! GTR !MINE0! goto moved
set "STEP=rebase"
call :rebase
if errorlevel 1 goto again
set "STEP=push"
"%GIT%" push >> "%LOG%" 2>&1
if not errorlevel 1 goto synced
:again
if !TRY! LSS 4 (
  echo [%date% %time%] WARN: git !STEP! failed, retry !TRY! of 3 in %WAIT%s >> "%LOG%"
  ping -n !PINGS! 127.0.0.1 >nul
  goto sync
)
echo [%date% %time%] ERROR: git !STEP! failed 4 times - data NOT published >> "%LOG%"
call :alert "Speech monitor: git !STEP! failed 4 times, data NOT published. See speech_monitor.log"
goto end

:moved
echo [%date% %time%] STOP: branch or commits changed while publishing - data NOT published >> "%LOG%"
call :alert "Speech monitor: someone committed or switched branch in ai-finance while publishing, data NOT published. See speech_monitor.log"
goto end

:synced
REM Trust the ref, not the exit code: confirm nothing is left unpushed.
set "AHEAD="
for /f "delims=" %%a in ('"%GIT%" rev-list --count @{u}..HEAD 2^>nul') do set "AHEAD=%%a"
if not defined AHEAD (
  echo [%date% %time%] ERROR: no upstream for !BR! - cannot confirm push >> "%LOG%"
  call :alert "Speech monitor: branch has no upstream, push NOT confirmed. See speech_monitor.log"
) else if "!AHEAD!"=="0" (
  echo [%date% %time%] PUSHED on !BR! >> "%LOG%"
) else (
  echo [%date% %time%] ERROR: !AHEAD! commit^(s^) still unpushed on !BR! >> "%LOG%"
  call :alert "Speech monitor: commits still unpushed after git push. See speech_monitor.log"
)
goto end

:mine
REM Unpushed commits that are not our own "[automated]" data commits.
REM One quoted pair only: a second one breaks cmd /c parsing in for /f.
set "MINE="
for /f "delims=" %%a in ('"%GIT%" rev-list --count --invert-grep --fixed-strings --grep=[automated] @{u}..HEAD 2^>nul') do set "MINE=%%a"
goto :eof

:rebase
REM Never touch a rebase someone else started after check 2a.
if exist ".git\rebase-merge" exit /b 1
if exist ".git\rebase-apply" exit /b 1
REM Pop only a stash this run created - never someone else's older stash.
set "STASH0="
set "STASH1="
for /f "delims=" %%s in ('"%GIT%" rev-parse -q --verify refs/stash 2^>nul') do set "STASH0=%%s"
"%GIT%" stash push -u -m wip-speech >nul 2>&1
for /f "delims=" %%s in ('"%GIT%" rev-parse -q --verify refs/stash 2^>nul') do set "STASH1=%%s"
set "MYSTASH="
if defined STASH1 if not "!STASH1!"=="!STASH0!" set "MYSTASH=1"
set "RC=0"
"%GIT%" rebase -X theirs @{u} >> "%LOG%" 2>&1
if errorlevel 1 (
  set "RC=1"
  "%GIT%" rebase --abort >> "%LOG%" 2>&1
)
call :popstash
exit /b !RC!

:popstash
if not defined MYSTASH goto :eof
set "MYSTASH="
REM "stash pop" takes the newest entry: make sure it is still ours.
set "STASH2="
for /f "delims=" %%s in ('"%GIT%" rev-parse -q --verify refs/stash 2^>nul') do set "STASH2=%%s"
if not "!STASH2!"=="!STASH1!" goto popkept
"%GIT%" stash pop >> "%LOG%" 2>&1
if not errorlevel 1 goto :eof
REM A failed pop keeps the stash entry. Conflict markers left in the tree would break every
REM later run, so reset to HEAD - but ONLY for a real conflict (unmerged files). When pop
REM refuses because a file was rewritten meanwhile, that newer content is in no stash: keep it.
set "UNMERGED="
for /f "delims=" %%s in ('"%GIT%" ls-files -u 2^>nul') do set "UNMERGED=1"
if defined UNMERGED "%GIT%" reset -q --hard HEAD >> "%LOG%" 2>&1
:popkept
echo [%date% %time%] WARN: local changes not restored - kept in git stash [wip-speech] >> "%LOG%"
call :alert "Speech monitor: some local edits in ai-finance could not be restored. They are saved in git stash (wip-speech). See speech_monitor.log"
goto :eof

:alert
REM Best effort: a log line nobody reads is how the 5.5-week freeze went unnoticed.
REM Deduplicated: the same message at most once per 6 hours (runs every 15 minutes).
"%PY%" speech_monitor.py --alert "%~1" >> "%LOG%" 2>&1
goto :eof

:end
echo [%date% %time%] END >> "%LOG%"
endlocal
