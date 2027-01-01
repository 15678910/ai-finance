@echo off
REM ============================================================
REM  Local auto-updater (Korean IP only) — daily 18:30 task
REM  KRX / INDEXerGO block GitHub datacenter IPs, so this runs
REM  on the local PC and pushes the collected JSON files.
REM   1) kospi_valuation_monitor.py -> docs/kospi_valuation.json
REM   2) short_interest_monitor.py  -> docs/short_interest.json
REM      + short_pressure_screener.run() -> docs/short_pressure.json (+ _state.json)
REM   2b) loan_balance_monitor.py    -> docs/loan_balance.json (KOFIA 대차잔고, 로그인 불필요)
REM      No KRX login: statistics are open since 2026-12-25 (see core/krx.py).
REM  Registered as Windows Scheduled Task "KOSPI Valuation Update".
REM ============================================================
REM EnableDelayedExpansion: %VAR% inside an if(...) block expands at parse time,
REM before the for-loop in the same block has set it. !VAR! reads the live value.
setlocal EnableDelayedExpansion
cd /d "C:\Users\lacoi\Desktop\ai-finance"
set "PY=C:\Python313\python.exe"
set "GIT=C:\Program Files\Git\mingw64\bin\git.exe"
set "LOG=update_kospi_valuation.log"
set "PATHS=docs/kospi_valuation.json docs/short_interest.json docs/short_pressure.json docs/short_pressure_state.json docs/loan_balance.json docs/loan_balance_state.json docs/personal_buy_dist.json docs/stock_financials.json docs/stock_screener.json docs/volume_picks.json docs/volume_picks_state.json docs/sector_map.json"

echo [%date% %time%] START >> "%LOG%"

REM 0) SAFETY — checked first, every day, even when nothing changed.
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
  call :alert "KRX local update SKIPPED: interrupted git rebase in ai-finance. See update_kospi_valuation.log"
  goto end
)
set "BR="
for /f "delims=" %%b in ('"%GIT%" symbolic-ref --short -q HEAD') do set "BR=%%b"
if not defined BR (
  REM Don't just "git checkout master": commits made on the detached HEAD would be stranded.
  echo [%date% %time%] ERROR: detached HEAD - commit/push SKIPPED. First "git branch rescue-detached HEAD", then compare with master before switching >> "%LOG%"
  call :alert "KRX local update SKIPPED: ai-finance is on a detached HEAD. See update_kospi_valuation.log"
  goto end
)

REM 1) collect. A collector exits non-zero when it got no data and kept the old file.
REM    Alert once with the names: KRX closing access again must not go unnoticed.
set "FAILED="
for %%c in (kospi_valuation_monitor short_interest_monitor loan_balance_monitor personal_buy_dist volume_picks stock_financials stock_screener) do (
  "%PY%" %%c.py >> "%LOG%" 2>&1
  if errorlevel 1 set "FAILED=!FAILED! %%c"
)
if defined FAILED (
  echo [%date% %time%] WARN: collectors failed:!FAILED! >> "%LOG%"
  call :alert "KRX local update: some data NOT updated by!FAILED! (old data kept). See update_kospi_valuation.log"
)

REM 1.5) Keep only files that exist. One missing pathspec makes "git add" and "git commit"
REM      fail as a whole: 2026-12-07..09 published nothing because loan_balance.json was absent.
set "HAVE="
for %%p in (%PATHS%) do if exist "%%p" set "HAVE=!HAVE! %%p"
if not defined HAVE (
  echo [%date% %time%] no data files, skip >> "%LOG%"
  goto end
)
set "PATHS=!HAVE!"

REM 2) skip if nothing changed (porcelain covers modified + untracked)
set "CHANGED="
for /f %%i in ('"%GIT%" status --porcelain -- %PATHS%') do set "CHANGED=1"
if not defined CHANGED (
  echo [%date% %time%] no change, skip >> "%LOG%"
  goto end
)

REM 3) commit ONLY our five files ("-- paths" ignores anything else already staged),
REM    stash the rest of the worktree, rebase onto the remote, push, restore the stash.
"%GIT%" add -- %PATHS%
"%GIT%" commit -m "Update local KRX data (valuation/short/personal/financials) [automated]" -- %PATHS% >> "%LOG%" 2>&1
if errorlevel 1 (
  REM Without this check, rev-list below still reads 0 and the log says PUSHED with nothing committed.
  echo [%date% %time%] ERROR: commit FAILED - data NOT published >> "%LOG%"
  call :alert "KRX local update: git commit FAILED, data NOT published. See update_kospi_valuation.log"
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
call :alert "KRX local update: git !STEP! failed 4 times, data NOT published. See update_kospi_valuation.log"
goto end

:moved
echo [%date% %time%] STOP: branch or commits changed while publishing - data NOT published >> "%LOG%"
call :alert "KRX local update: someone committed or switched branch in ai-finance while publishing, data NOT published. See update_kospi_valuation.log"
goto end

:synced
REM Trust the ref, not the exit code: confirm nothing is left unpushed.
set "AHEAD="
for /f "delims=" %%a in ('"%GIT%" rev-list --count @{u}..HEAD 2^>nul') do set "AHEAD=%%a"
if not defined AHEAD (
  echo [%date% %time%] ERROR: no upstream for !BR! - cannot confirm push >> "%LOG%"
  call :alert "KRX local update: branch has no upstream, push NOT confirmed. See update_kospi_valuation.log"
) else if "!AHEAD!"=="0" (
  echo [%date% %time%] PUSHED on !BR! >> "%LOG%"
) else (
  echo [%date% %time%] ERROR: !AHEAD! commit^(s^) still unpushed on !BR! >> "%LOG%"
  call :alert "KRX local update: commits still unpushed after git push. See update_kospi_valuation.log"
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
"%GIT%" stash push -u -m wip-kv >nul 2>&1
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
echo [%date% %time%] WARN: local changes not restored - kept in git stash [wip-kv] >> "%LOG%"
call :alert "KRX local update: some local edits in ai-finance could not be restored. They are saved in git stash (wip-kv). See update_kospi_valuation.log"
goto :eof

:alert
REM Best effort: a log line nobody reads is how the 5.5-week freeze went unnoticed.
"%PY%" -c "import sys; from core import send_message; send_message(sys.argv[1])" "%~1" >> "%LOG%" 2>&1
goto :eof

:end
echo [%date% %time%] END >> "%LOG%"
endlocal
