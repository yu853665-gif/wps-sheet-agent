@echo off
REM ============================================================
REM  WPS Sheet Agent - One-click launcher / control panel
REM
REM  Usage:
REM    start.bat              start (rebuild if dist is missing)
REM    start.bat --rebuild    force rebuild, then start
REM    start.bat --stop       stop the local service (stays stopped)
REM    start.bat --restart    stop + start (fresh code)
REM    start.bat --status     show service / bridge / autostart state
REM    start.bat --doctor     run the 9-item self check
REM
REM  What "start" does:
REM    1. make sure the addon bundle exists (build once if missing)
REM    2. stop any old service, then start a fresh one (watchdog chain)
REM    3. wait until /health really answers
REM    4. refresh the WPS addon registration
REM    5. open WPS Spreadsheet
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
set "LOG=%APPDATA%\kingsoft\wps\jsaddons\agent-server.log"
set "VBS=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\wps-sheet-agent.vbs"
set "REBUILD=0"

if /i "%~1"=="--rebuild" set "REBUILD=1"
if /i "%~1"=="--stop"    goto do_stop
if /i "%~1"=="--restart" goto do_start
if /i "%~1"=="--status"  goto do_status
if /i "%~1"=="--doctor"  goto do_doctor

goto do_start


REM ============================================================
REM  --stop : stop and KEEP it stopped
REM  daemon stop writes a "stopped" flag first, otherwise the
REM  watchdog would bring the service back within 3 seconds.
REM ============================================================
:do_stop
where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found.
    pause
    exit /b 1
)
echo [stop] stopping local service ...
call node server\daemon.js stop
echo.
echo   Stopped. It will stay stopped (including after a reboot only
echo   if you also remove the startup entry: setup-task.bat --remove).
echo   Start again with: start.bat
echo.
pause
exit /b 0


REM ============================================================
REM  --status : one screen of truth
REM ============================================================
:do_status
where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found.
    pause
    exit /b 1
)
echo ============================================================
echo   Service status
echo ============================================================
call node server\daemon.js status
echo.
echo ------------------------------------------------------------
echo   Autostart
echo ------------------------------------------------------------
call node server\install-task.js --status
echo.
echo ------------------------------------------------------------
echo   Health
echo ------------------------------------------------------------
curl -s http://127.0.0.1:%PORT%/health
echo.
echo.
pause
exit /b 0


REM ============================================================
REM  --doctor : the 9-item self check
REM ============================================================
:do_doctor
where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found.
    pause
    exit /b 1
)
call node doctor.js
echo.
pause
exit /b 0


REM ============================================================
REM  start / restart
REM ============================================================
:do_start

echo ============================================================
echo   WPS Sheet Agent
echo ============================================================
echo.

where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found. Please install Node.js first.
    pause
    exit /b 1
)

REM ---------- 1. bundle ----------
REM The panel is served from this folder. Server code (server\server.js)
REM and addon modules (src\**) are read live, so editing them needs no
REM rebuild -- but the Vite entry (dist\index.html + dist\assets) must
REM exist once, otherwise WPS has nothing to load.
echo [1/5] Checking addon bundle ...
if "%REBUILD%"=="0" if exist "dist\index.html" (
    echo       dist\index.html found, skip build.  ^(--rebuild to force^)
    goto bundle_ok
)
if not exist "node_modules" (
    echo       installing dependencies ...
    call npm install
    if errorlevel 1 (
        echo [ERROR] npm install failed.
        pause
        exit /b 1
    )
)
echo       building ...
call npm run build
if errorlevel 1 (
    echo [ERROR] npm run build failed.
    pause
    exit /b 1
)
:bundle_ok

REM ---------- 2. service ----------
REM Always stop first: an old process may still hold the previous code
REM and the port, and "already running" would silently keep it alive.
echo.
echo [2/5] Starting local service on port %PORT% ...
call node server\daemon.js stop >nul 2>nul
call node server\daemon.js start --port %PORT%
if errorlevel 1 (
    echo [ERROR] Failed to start service.
    echo         Last log lines:
    call node server\tail.js --lines 15
    pause
    exit /b 1
)

REM Confirm it actually answers, not just "process spawned"
echo       waiting for http://127.0.0.1:%PORT%/health ...
call node server\wait.js --port %PORT%
if errorlevel 1 (
    echo [ERROR] Service did not answer in time.
    echo         Last log lines:
    call node server\tail.js --lines 15
    pause
    exit /b 1
)

REM ---------- 3. autostart hint ----------
echo.
echo [3/5] Checking autostart entry ...
if exist "%VBS%" (
    echo       startup entry present, service will return after reboot.
) else (
    echo       NOT installed: after a reboot / crash nothing restarts it
    echo       automatically. Run setup-task.bat once to install it
    echo       ^(no admin needed; right-click - Run as administrator^)
    echo       to also upgrade it to a Windows Scheduled Task.
)

REM ---------- 4. register ----------
echo.
echo [4/5] Updating WPS registration ...
call node server\register.js --port %PORT%

REM ---------- 5. open WPS ----------
echo.
echo [5/5] Opening WPS Spreadsheet ...
call node server\open-wps.js

echo.
echo ============================================================
echo   All set
echo ============================================================
echo.
echo   Next: click the "Sheet Agent" ribbon tab, then the Agent
echo   button to open the task pane. The pane connects to the
echo   local service automatically.
echo.
echo   Handy commands:
echo     start.bat --status    service / autostart / health
echo     start.bat --doctor    full self check
echo     start.bat --stop      stop (and keep stopped)
echo     setup-task.bat        install autostart once
echo.
echo   If the ribbon tab is missing:
echo     - Fully exit WPS (including the tray icon), then reopen
echo     - Check the service log:
echo         type "%LOG%"
echo.
pause
exit /b 0
