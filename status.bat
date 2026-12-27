@echo off
REM ============================================================
REM  WPS Sheet Agent - Service Status Overview
REM
REM  NOTE: ASCII-only text on purpose (cmd.exe uses GBK on Chinese Windows).
REM ============================================================

setlocal
chcp 65001 >nul 2>nul
cd /d "%~dp0"

set "PORT=8787"
set "NO_PAUSE=0"
if /i "%~1"=="--no-pause" set "NO_PAUSE=1"

where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found.
    if "%NO_PAUSE%"=="0" pause
    exit /b 1
)

echo ============================================================
echo   Service Status
echo ============================================================
call node server\daemon.js status --port %PORT%
set "RC=%errorlevel%"
echo.
echo ------------------------------------------------------------
echo   Autostart
echo ------------------------------------------------------------
call node server\install-task.js --status
echo.
echo ------------------------------------------------------------
echo   Health API ^(http://127.0.0.1:%PORT%/health^)
echo ------------------------------------------------------------
curl -s http://127.0.0.1:%PORT%/health
if errorlevel 1 echo ^(offline^)
echo.
echo.
if "%NO_PAUSE%"=="0" pause
exit /b %RC%
