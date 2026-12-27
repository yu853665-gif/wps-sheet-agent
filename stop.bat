@echo off
REM ============================================================
REM  WPS Sheet Agent - Stop Service (watchdog + server + orphans)
REM
REM  Writes the stop flag first, terminates all service processes on
REM  port 8787, waits for port release, and keeps the service stopped.
REM
REM  NOTE: ASCII-only text on purpose (cmd.exe uses GBK on Chinese Windows).
REM ============================================================

setlocal
chcp 65001 >nul 2>nul
cd /d "%~dp0"

set "PORT=8787"
set "NO_PAUSE=0"
if /i "%~1"=="--no-pause" set "NO_PAUSE=1"

echo ============================================================
echo   WPS Sheet Agent - Stop
echo ============================================================
echo.

where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found.
    if "%NO_PAUSE%"=="0" pause
    exit /b 1
)

call node server\daemon.js stop --port %PORT%
set "RC=%errorlevel%"
echo.
if "%RC%"=="0" (
    echo   The service is stopped and will NOT auto-restart.
) else (
    echo   [WARN] Stop exited with code %RC%.
)
echo   - Start again anytime : double-click start.bat
echo   - Disable logon start : setup-task.bat --remove
echo.
if "%NO_PAUSE%"=="0" pause
exit /b %RC%
