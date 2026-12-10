@echo off
REM ============================================================================
REM website.bat
REM
REM Rebuild + deploy daleyvaluations.com.
REM
REM Default behaviour:
REM   1. python scripts\build_site.py --refresh-prices
REM   2. git add . / commit / push
REM   3. Cloudflare auto-deploys within ~60 seconds
REM
REM Flags:
REM   --revalue   Re-run valuation.py + sync_xlsx_to_vault.py first.
REM               Use when the eToro workbook has changed and the JSON cache
REM               needs to be rebuilt before the site reads it.
REM
REM   --tracker   Also lock the FTSE Tracker .md to vault Drafts and render
REM               the 7 PNG images (hero + 6 tables). Use this on Tuesday
REM               mornings before drafting the Substack article.
REM
REM   --no-deploy Build site locally only - don't commit or push.
REM
REM Every build is followed by scripts\check_signals.py (step B2). If any site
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

set REVALUE=0
set TRACKER=0
set NO_DEPLOY=0
:argloop
if "%~1"=="" goto argdone
if /I "%~1"=="--revalue"   set REVALUE=1
if /I "%~1"=="--tracker"   set TRACKER=1
if /I "%~1"=="--no-deploy" set NO_DEPLOY=1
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
echo [A0] Backing up xlsx + json (rolling 14-day)...
pushd "%ETORO_DIR%"
"%PYTHON%" scripts\backup_xlsx.py
echo.
echo [A1] Re-running valuations...
"%PYTHON%" scripts\valuation.py
if errorlevel 1 goto revalue_fail
echo.
echo [A2] Exporting xlsx to JSON cache (atomic write)...
"%PYTHON%" scripts\sync_xlsx_to_vault.py
if errorlevel 1 goto sync_fail
echo.
echo [A3] Mirroring fresh files to Google Drive eToro Sync...
"%PYTHON%" scripts\mirror_to_drive.py
if errorlevel 1 echo WARNING: mirror_to_drive.py failed - Drive may be stale until next run.
popd
goto stepb

:revalue_fail
popd
echo ERROR: valuation.py failed.
exit /b 1

:sync_fail
popd
echo ERROR: sync_xlsx_to_vault.py failed.
exit /b 1

REM ---- Step B: rebuild site ----
:stepb
echo.
echo [B] Rebuilding daleyvaluations.com from JSON + fresh prices...
if not exist "%SITE_DIR%" goto site_missing
pushd "%SITE_DIR%"
"%PYTHON%" scripts\build_site.py --refresh-prices
if errorlevel 1 goto build_fail
echo.
echo [B2] Checking site signals against signals.py + JSON...
"%PYTHON%" "%ETORO_DIR%\scripts\check_signals.py" --site "%SITE_DIR%"
if errorlevel 1 goto check_fail
goto stepc

:check_fail
popd
echo ERROR: signal check failed. Site was built locally but NOT deployed.
echo        See the FAIL lines above.
exit /b 1

:site_missing
echo ERROR: Site directory not found: %SITE_DIR%
exit /b 1

:build_fail
popd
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
