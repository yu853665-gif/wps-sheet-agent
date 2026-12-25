@echo off
REM ============================================================
REM  WPS Sheet Agent - Clean Restart (single-instance)
REM
REM  Usage:
REM    restart.bat            stop all old instances -> start 1 fresh service
REM    restart.bat --rebuild  rebuild dist/ first, then restart
REM
REM  NOTE: ASCII-only text on purpose (cmd.exe uses GBK on Chinese Windows).
REM ============================================================

setlocal
chcp 65001 >nul 2>nul
cd /d "%~dp0"

set "PORT=8787"
set "REBUILD=0"
set "NO_PAUSE=0"

if /i "%~1"=="--rebuild"  set "REBUILD=1"
if /i "%~2"=="--rebuild"  set "REBUILD=1"
if /i "%~1"=="--no-pause" set "NO_PAUSE=1"
if /i "%~2"=="--no-pause" set "NO_PAUSE=1"

echo ============================================================
echo   WPS Sheet Agent - Restart
echo ============================================================
echo.

where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found. Please install Node.js first.
    if "%NO_PAUSE%"=="0" pause
    exit /b 1
)

if "%REBUILD%"=="1" (
    echo [1/3] Rebuilding addon bundle ...
    call npm run build
    if errorlevel 1 (
        echo [ERROR] npm run build failed.
        if "%NO_PAUSE%"=="0" pause
        exit /b 1
    )
) else if not exist "dist\index.html" (
    echo [1/3] dist\index.html missing -- building addon bundle ...
    call npm run build
    if errorlevel 1 (
        echo [ERROR] npm run build failed.
        if "%NO_PAUSE%"=="0" pause
        exit /b 1
    )
) else (
    echo [1/3] dist\index.html present ^(pass --rebuild to rebuild^).
)

echo.
echo [2/3] Stopping old instances and starting fresh service on port %PORT% ...
call node server\daemon.js restart --port %PORT%
if errorlevel 1 (
    echo [ERROR] Restart failed. Last log lines:
    call node server\tail.js --lines 15
    if "%NO_PAUSE%"=="0" pause
    exit /b 1
)

echo.
echo [3/3] Refreshing WPS registration ...
call node server\register.js --port %PORT% >nul 2>nul

echo.
echo ============================================================
echo   Restart complete
echo ============================================================
echo.
echo   Web Console : http://127.0.0.1:%PORT%/admin
echo   Note        : Open WPS task panes will reconnect automatically.
echo.
if "%NO_PAUSE%"=="0" pause
exit /b 0
