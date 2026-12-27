@echo off
REM ============================================================
REM  WPS Sheet Agent - install the service as a Scheduled Task
REM
REM  Why a scheduled task:
REM    The addon page is served by this local service, so the
REM    service MUST keep running. A scheduled task is managed by
REM    Windows itself: it starts at every logon, restarts when
REM    it dies, and is not affected by closing any terminal.
REM
REM  Usage:
REM    setup-task.bat            install and start the task
REM    setup-task.bat --remove   uninstall the task
REM    setup-task.bat --status   show status
REM
REM  NOTE: ASCII-only text on purpose. cmd.exe decodes .bat files
REM        with the system ANSI codepage (GBK on Chinese Windows),
REM        so UTF-8 Chinese comments would be garbled and executed
REM        as commands. Keep this file ASCII-only.
REM ============================================================

setlocal
REM Switch the console to UTF-8 so Node's Chinese output is readable.
REM Without this the console (GBK) shows mojibake for any non-ASCII text.
chcp 65001 >nul 2>nul
cd /d "%~dp0"

set "PORT=8787"

if /i "%~1"=="--remove" (
    node server\install-task.js --remove
    set "RC=%errorlevel%"
    pause
    exit /b %RC%
)

if /i "%~1"=="--status" (
    node server\install-task.js --status
    set "RC=%errorlevel%"
    echo.
    echo Health check:
    curl -s http://127.0.0.1:%PORT%/health
    echo.
    pause
    exit /b %RC%
)

where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found. Please install Node.js first.
    pause
    exit /b 1
)

echo ============================================================
echo   Keep the local service alive (start + self-heal)
echo ============================================================
echo.
echo   Best case : a Windows Scheduled Task (starts at logon,
echo               restarts itself every minute if it dies).
echo   Fallback  : a hidden Startup entry (no admin needed).
echo               Self-healing still works: the watchdog and the
echo               server restart each other within seconds.
echo.
echo   If this step is denied, simply right-click this file and
echo   choose "Run as administrator" to get the full version.
echo.

node server\install-task.js --port %PORT%
if errorlevel 1 (
    echo [ERROR] Could not install any auto-start method.
    echo         You can still start it manually: start.bat
    pause
    exit /b 1
)

echo.
echo [wait] checking health ...
node server\wait.js --port %PORT%
if errorlevel 1 (
    echo [ERROR] Service did not answer. See:
    echo         %%APPDATA%%\kingsoft\wps\jsaddons\agent-server.log
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   Done
echo ============================================================
echo.
echo   The service now survives terminal close and reboots.
echo   Manage it with:
echo     setup-task.bat --status
echo     setup-task.bat --remove
echo.
pause
exit /b 0
