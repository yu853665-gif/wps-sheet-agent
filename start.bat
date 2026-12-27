@echo off
REM ============================================================
REM  WPS Sheet Agent - One-click launcher (idempotent & single-instance)
REM
REM  Entry points (double-click any of these):
REM    start.bat              start service (safe to run repeatedly; never
REM                           spawns duplicates or kills running tasks)
REM    restart.bat            cleanly restart service (use after code updates)
REM    stop.bat               stop service + watchdog (stays stopped)
REM    status.bat             inspect running status, PIDs, and health
REM    setup-task.bat         install / remove auto-start at logon
REM
REM  Optional CLI flags on start.bat:
REM    start.bat --rebuild    force rebuild dist/, then restart
REM    start.bat --restart    same as restart.bat
REM    start.bat --stop       same as stop.bat
REM    start.bat --status     same as status.bat
REM    start.bat --doctor     run full self check
REM    start.bat --open-wps   always launch WPS Spreadsheet
REM
REM  NOTE: ASCII-only text on purpose. cmd.exe decodes .bat files
REM        with the system ANSI codepage (GBK on Chinese Windows).
REM ============================================================

setlocal
chcp 65001 >nul 2>nul
cd /d "%~dp0"

set "PORT=8787"
set "LOG=%APPDATA%\kingsoft\wps\jsaddons\agent-server.log"
set "VBS=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\wps-sheet-agent.vbs"
set "REBUILD=0"
set "FORCE_OPEN_WPS=0"

if /i "%~1"=="--rebuild"  set "REBUILD=1"
if /i "%~1"=="--open-wps" set "FORCE_OPEN_WPS=1"
if /i "%~1"=="--stop"     goto do_stop
if /i "%~1"=="--restart"  goto do_restart
if /i "%~1"=="--status"   goto do_status
if /i "%~1"=="--doctor"   goto do_doctor

goto do_start


:do_stop
call "%~dp0stop.bat" --no-pause
set "RC=%errorlevel%"
pause
exit /b %RC%


:do_restart
call "%~dp0restart.bat" --no-pause
set "RC=%errorlevel%"
pause
exit /b %RC%


:do_status
call "%~dp0status.bat" --no-pause
set "RC=%errorlevel%"
pause
exit /b %RC%


:do_doctor
where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found.
    pause
    exit /b 1
)
call node scripts\doctor.js
set "RC=%errorlevel%"
echo.
pause
exit /b %RC%


REM ============================================================
REM  start (idempotent: reuses healthy running service)
REM ============================================================
:do_start

echo ============================================================
echo   WPS Sheet Agent - Start
echo ============================================================
echo.

where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found. Please install Node.js first.
    pause
    exit /b 1
)

REM ---------- 1. bundle ----------
echo [1/5] Checking addon bundle ...
if "%REBUILD%"=="0" if exist "dist\index.html" (
    echo       dist\index.html found, skip build.  ^(--rebuild to force^)
    goto bundle_ok
)
if not exist "node_modules" (
    echo       installing dependencies ...
    if exist "package-lock.json" (
        call npm ci
    ) else (
        call npm install
    )
    if errorlevel 1 (
        echo [ERROR] Dependency installation failed.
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

REM ---------- 2. service (single-instance safe) ----------
echo.
if "%REBUILD%"=="1" (
    echo [2/5] Rebuilt bundle -- restarting local service on port %PORT% ...
    call node server\daemon.js restart --port %PORT%
) else (
    echo [2/5] Ensuring local service is running on port %PORT% ...
    call node server\daemon.js start --port %PORT%
)
if errorlevel 1 (
    echo [ERROR] Failed to start service.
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
    schtasks /Query /TN "WpsSheetAgentServer" >nul 2>nul
    if not errorlevel 1 (
        echo       scheduled task present, service will return after reboot.
    ) else (
        echo       NOT installed ^(manual mode^). Run setup-task.bat once if you
        echo       want auto-start at Windows logon.
    )
)

REM ---------- 4. register ----------
echo.
echo [4/5] Updating WPS registration ...
call node server\register.js --port %PORT%
if errorlevel 1 (
    echo [WARN] WPS registration returned non-zero status.
)

REM ---------- 5. open WPS (skip if already running unless --open-wps) ----------
echo.
echo [5/5] Checking WPS Office ...
if "%FORCE_OPEN_WPS%"=="1" goto open_wps_now
tasklist /FI "IMAGENAME eq et.exe" 2>nul | find /I "et.exe" >nul
if not errorlevel 1 (
    echo       WPS Spreadsheet is already running ^(skip opening another window^).
    goto all_done
)
tasklist /FI "IMAGENAME eq wps.exe" 2>nul | find /I "wps.exe" >nul
if not errorlevel 1 (
    echo       WPS Office is already running ^(skip opening another window^).
    goto all_done
)
:open_wps_now
call node server\open-wps.js

:all_done
echo.
echo ============================================================
echo   Ready
echo ============================================================
echo.
echo   Web Console : http://127.0.0.1:%PORT%/admin
echo   Service Log : %LOG%
echo.
echo   Daily entry points ^(double-click^):
echo     start.bat       Start ^(safe to click again, never duplicates^)
echo     restart.bat     Clean restart ^(use after updating code^)
echo     stop.bat        Stop service completely ^(will not auto-revive^)
echo     status.bat      Check running PIDs, health, and autostart
echo.
if /i not "%~1"=="--no-pause" if /i not "%~2"=="--no-pause" pause
exit /b 0
