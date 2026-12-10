@echo off
title eToro Hourly Refresh
setlocal

cd /d "%~dp0.."

:: ── Find Python ───────────────────────────────────────────────────────────────
set PYTHON=
if exist "D:\Anaconda\python.exe"         set PYTHON=D:\Anaconda\python.exe
if exist "C:\Anaconda3\python.exe"        set PYTHON=C:\Anaconda3\python.exe
if exist "C:\ProgramData\Anaconda3\python.exe" set PYTHON=C:\ProgramData\Anaconda3\python.exe
if "%PYTHON%"=="" (
    where python >nul 2>&1
    if not errorlevel 1 (set PYTHON=python) else (
        echo ERROR: Python not found. & exit /b 1
    )
)

:: ── Load .env ─────────────────────────────────────────────────────────────────
if exist etoro.env (
    for /f "usebackq eol=# tokens=1,* delims==" %%A in ("etoro.env") do (
        if not "%%A"=="" if not "%%A"==" " set "%%A=%%B"
    )
)

:: ── Redirect all output to log ────────────────────────────────────────────────
set LOG=logs\hourly_refresh_run.log
echo. >> %LOG%
echo ============================================================ >> %LOG%
echo  eToro Hourly Refresh  [%date% %time%] >> %LOG%
echo ============================================================ >> %LOG%

:: ── 0. Pull latest code (never stops the job; no prompts when hidden) ───────
set GIT_TERMINAL_PROMPT=0
set GCM_INTERACTIVE=never
git pull --ff-only >> %LOG% 2>&1
if errorlevel 1 echo WARNING: git pull failed - running local code >> %LOG%

:: ── 1. Valuations + portfolio sync (run_daily.py) ─────────────────────────────
:: run_daily.py holds the eToro Sync lock, copies data down from Drive, runs
:: valuation + JSON export + sync_portfolio.py (--with-portfolio, only if the
:: API keys are set) and uploads. sync_portfolio.py used to run here as a
:: separate step after the upload, so its changes reached Drive an hour late
:: and could be overwritten by a copy-down; it now runs inside the lock.
echo Running run_daily.py --with-portfolio ... >> %LOG%
"%PYTHON%" run_daily.py --with-portfolio >> %LOG% 2>&1
set RC1=%ERRORLEVEL%
if %RC1%==0 (
    echo run_daily.py OK >> %LOG%
) else (
    echo WARNING: run_daily.py exited %RC1% >> %LOG%
)

echo Hourly refresh complete [%date% %time%] >> %LOG%
endlocal
