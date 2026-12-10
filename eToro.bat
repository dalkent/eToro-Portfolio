@echo off
REM ============================================================================
REM eToro.bat
REM
REM Refresh eToro portfolio data + recompute valuations.
REM Updates eToro_Master.xlsx + data\etoro_master.json + eToro_dashboard.html.
REM
REM Steps (delegated to run_all.py):
REM   1. sync_portfolio.py        — pull positions from eToro API
REM   2. valuation.py             — recompute DCF/DDM/EPV across all tickers
REM   3. generate_dashboard.py    — regenerate eToro_dashboard.html
REM   4. sync_xlsx_to_vault.py    — export xlsx -> data\etoro_master.json
REM
REM Use:
REM   eToro.bat                 — full run (~3-4 min)
REM   eToro.bat --no-sync       — skip eToro API, just revalue + regen dashboard
REM   eToro.bat --dash          — skip sync + valuations, just regen dashboard
REM
REM run_all.py takes a lock in Drive eToro Sync (so the PC and Mac never run at
REM once), copies the data down from Drive first and uploads it at the end.
REM Extra flags: --force-lock (replace a stale lock), --allow-dirty.
REM ============================================================================

setlocal
cd /d "%~dp0"

REM Code travels by GitHub: pull first so both machines run the same code.
REM A failed pull only warns; the run carries on with the local code.
set GIT_TERMINAL_PROMPT=0
echo [pre] git pull --ff-only ...
git pull --ff-only
if errorlevel 1 echo WARNING: git pull failed - running local code

set PYTHON=
if exist "D:\Anaconda\python.exe"               set PYTHON=D:\Anaconda\python.exe
if exist "C:\Anaconda3\python.exe"              set PYTHON=C:\Anaconda3\python.exe
if exist "C:\ProgramData\Anaconda3\python.exe"  set PYTHON=C:\ProgramData\Anaconda3\python.exe
if "%PYTHON%"=="" (
    where python >nul 2>&1
    if not errorlevel 1 (set PYTHON=python) else (
        echo ERROR: Python not found. & exit /b 1
    )
)

echo.
echo ============================================================
echo   eToro.bat - data refresh + valuations
echo   %DATE% %TIME%
echo ============================================================
echo.

"%PYTHON%" run_all.py %*
exit /b %errorlevel%
