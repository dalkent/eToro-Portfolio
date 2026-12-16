@echo off
REM ============================================================================
REM website.bat
REM
REM Rebuild + deploy daleyvaluations.com.
REM
REM Default behaviour:
REM   1. python scripts\build_site_guarded.py: inside the eToro Sync run guard
REM      (lock, copy down incl. public_signal_log.csv), build_site.py
REM      --refresh-prices, check_signals.py, then upload the signal log to Drive
REM   2. git add . / commit / push
REM   3. Cloudflare auto-deploys within ~60 seconds
REM
REM Flags:
REM   --revalue   Re-run valuation.py + sync_xlsx_to_vault.py first, via
REM               run_daily.py (eToro Sync lock + Drive copy down/upload).
REM               Use when the eToro workbook has changed and the JSON cache
REM               needs to be rebuilt before the site reads it.
REM
REM   --tracker   Also lock the FTSE Tracker .md to vault Drafts and render
REM               the 7 PNG images (hero + 6 tables). Use this on Tuesday
REM               mornings before drafting the Substack article.
REM
REM   --no-deploy Build site locally only - don't commit or push.
REM               (The signal log is still synced through Drive.)
REM
REM   --force-lock / --allow-dirty   Passed to the run guard (see run_guard.py).
REM
REM Every build is followed by scripts\check_signals.py (inside step B). If any site
REM signal disagrees with scripts\signals.py or the JSON, the deploy is blocked.
REM
REM Examples:
REM   website.bat                       - site refresh + deploy
REM   website.bat --revalue             - full pipeline (replaces full-refresh.bat)
REM   website.bat --tracker             - Tuesday Substack publish flow
REM   website.bat --revalue --tracker   - fresh data + site + tracker (full Tuesday)
REM ============================================================================

setlocal enabledelayedexpansion

set "ETORO_DIR=C:\Users\Neil\ClaudeCode\eToro"
set "SITE_DIR=C:\Users\Neil\ClaudeCode\daleyvaluations-site"

REM ---- Pull latest code first (warn and continue on failure) ----
set GIT_TERMINAL_PROMPT=0
pushd "%ETORO_DIR%"
echo [pre] git pull --ff-only (eToro) ...
git pull --ff-only
if errorlevel 1 echo WARNING: git pull failed - running local code
popd

set REVALUE=0
set TRACKER=0
set NO_DEPLOY=0
set GUARD_FLAGS=
:argloop
if "%~1"=="" goto argdone
if /I "%~1"=="--revalue"   set REVALUE=1
if /I "%~1"=="--tracker"   set TRACKER=1
if /I "%~1"=="--no-deploy" set NO_DEPLOY=1
if /I "%~1"=="--force-lock"  set "GUARD_FLAGS=!GUARD_FLAGS! --force-lock"
if /I "%~1"=="--allow-dirty" set "GUARD_FLAGS=!GUARD_FLAGS! --allow-dirty"
shift
goto argloop
:argdone

set PYTHON=
if exist "D:\Anaconda\python.exe"               set PYTHON=D:\Anaconda\python.exe
if exist "C:\Anaconda3\python.exe"              set PYTHON=C:\Anaconda3\python.exe
if exist "C:\ProgramData\Anaconda3\python.exe"  set PYTHON=C:\ProgramData\Anaconda3\python.exe
if not "%PYTHON%"=="" goto python_found
where python >nul 2>&1
if not errorlevel 1 set PYTHON=python
if not "%PYTHON%"=="" goto python_found
echo ERROR: Python not found.
exit /b 1
:python_found

echo.
echo ============================================================
echo   website.bat - rebuild + deploy daleyvaluations.com
echo   revalue=%REVALUE%  tracker=%TRACKER%  no-deploy=%NO_DEPLOY%
echo ============================================================

REM ---- Step A: optional revalue ----
if not %REVALUE%==1 goto stepb

echo.
echo [A] Revalue via run_daily.py (lock, copy down from Drive, backup,
echo     valuation.py, sync_xlsx_to_vault.py, upload to Drive eToro Sync)...
pushd "%ETORO_DIR%"
"%PYTHON%" run_daily.py %GUARD_FLAGS%
if errorlevel 1 goto revalue_fail
popd
goto stepb

:revalue_fail
popd
echo ERROR: revalue failed (run_daily.py) - see above. Site not rebuilt.
exit /b 1

REM ---- Step B: rebuild site + check signals, inside the run guard ----
REM build_site_guarded.py takes the eToro Sync lock, copies down from Drive
REM (incl. public_signal_log.csv), runs build_site.py --refresh-prices and
REM check_signals.py, then uploads the updated signal log. Exit codes:
REM 1 build, 2 signal check, 3 Drive upload, 4 guard refused.
:stepb
if not exist "%SITE_DIR%" goto site_missing
echo.
echo [pre] git pull --ff-only (daleyvaluations-site) ...
git -C "%SITE_DIR%" pull --ff-only
if errorlevel 1 goto site_pull_fail
echo.
echo [B] Site build inside the run guard (lock, copy down, build, check, upload)...
pushd "%ETORO_DIR%"
"%PYTHON%" scripts\build_site_guarded.py %GUARD_FLAGS%
set BUILD_RC=%ERRORLEVEL%
popd
if %BUILD_RC%==0 goto build_ok
if %BUILD_RC%==1 goto build_fail
if %BUILD_RC%==2 goto check_fail
if %BUILD_RC%==3 goto upload_fail
goto guard_fail

:build_ok
pushd "%SITE_DIR%"
goto stepc

:check_fail
echo ERROR: signal check failed. Site was built locally but NOT deployed.
echo        See the FAIL lines above.
exit /b 1

:upload_fail
echo ERROR: Drive upload refused or failed. Site was built locally but NOT deployed.
exit /b 1

:guard_fail
echo ERROR: run guard refused to start (see above). Site not rebuilt.
exit /b 1

:site_missing
echo ERROR: Site directory not found: %SITE_DIR%
exit /b 1

:site_pull_fail
echo ERROR: could not update the site folder from GitHub (git pull --ff-only failed).
echo        The site was NOT rebuilt. Check for uncommitted edits in %SITE_DIR%.
exit /b 1

:build_fail
echo ERROR: build_site.py failed.
exit /b 1

REM ---- Step C: optional deploy ----
:stepc
if %NO_DEPLOY%==1 goto stepc_skip

echo.
echo [C] Committing + pushing (Cloudflare auto-deploys)...
git add .
git diff --cached --quiet
if errorlevel 1 goto stepc_commit
echo   No site changes to commit.
popd
goto stepd

:stepc_commit
for /f %%t in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd"') do set DATESTAMP=%%t
git commit -m "Refresh: %DATESTAMP%"
if errorlevel 1 goto commit_fail
git push
if errorlevel 1 goto push_fail
popd
goto stepd

:stepc_skip
echo.
echo [C] Skipping deploy (--no-deploy). Site built locally only.
popd
goto stepd

:commit_fail
popd
echo ERROR: git commit failed.
exit /b 1

:push_fail
popd
echo ERROR: git push failed.
exit /b 1

REM ---- Step D: optional tracker (Tuesday Substack flow) ----
:stepd
if not %TRACKER%==1 goto done

echo.
echo [D1] Locking FTSE Tracker .md to vault Drafts...
pushd "%ETORO_DIR%"
"%PYTHON%" scripts\generate_tracker.py
if errorlevel 1 echo WARNING: generate_tracker.py failed. Site is still live.
echo.
echo [D2] Rendering 6 tracker-table PNGs...
"%PYTHON%" scripts\generate_tracker_images.py
if errorlevel 1 echo WARNING: generate_tracker_images.py failed.
echo.
echo [D3] Rendering hero cover image...
"%PYTHON%" scripts\generate_tracker_hero.py
if errorlevel 1 echo WARNING: generate_tracker_hero.py failed.
popd

:done
echo.
echo ============================================================
echo   website.bat - DONE
if %NO_DEPLOY%==1 echo   Built locally; not pushed.
if not %NO_DEPLOY%==1 echo   Live: https://daleyvaluations.com
if %TRACKER%==1 echo   Tracker: ...\Daley's Brain\Projects\eToro ^& Investing\Drafts\
echo ============================================================
echo.

endlocal
exit /b 0
