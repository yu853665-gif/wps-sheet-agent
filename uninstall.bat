@echo off
REM ============================================================
REM  WPS Sheet Agent - One-click uninstaller (ASCII-only)
REM ============================================================

setlocal
cd /d "%~dp0"

echo ============================================================
echo   WPS Sheet Agent - Uninstaller
echo ============================================================
echo.

where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found.
    pause
    exit /b 1
)

set "RC=0"
echo [1/4] Stopping local daemon service ...
call node server\daemon.js stop
if errorlevel 1 set "RC=1"

echo [2/4] Removing Windows auto-start entry ...
call node server\install-task.js --remove
if errorlevel 1 set "RC=1"

echo [3/4] Unregistering addon from WPS ...
call node server\register.js --uninstall
if errorlevel 1 set "RC=1"

echo [4/4] Cleaning WPS addon cache ...
if exist "%APPDATA%\kingsoft\wps\jsaddons\cache" (
    rmdir /s /q "%APPDATA%\kingsoft\wps\jsaddons\cache" >nul 2>nul
)

if /i "%~1"=="--purge-data" (
    echo [purge] Removing saved config, token, sessions, checkpoints, and logs ...
    del /f /q "%APPDATA%\kingsoft\wps\jsaddons\agent-config.json" >nul 2>nul
    del /f /q "%APPDATA%\kingsoft\wps\jsaddons\agent-token" >nul 2>nul
    del /f /q "%APPDATA%\kingsoft\wps\jsaddons\agent-blocks.json" >nul 2>nul
    del /f /q "%APPDATA%\kingsoft\wps\jsaddons\agent-server.log" >nul 2>nul
    if exist "%APPDATA%\kingsoft\wps\jsaddons\sessions" rmdir /s /q "%APPDATA%\kingsoft\wps\jsaddons\sessions" >nul 2>nul
    if exist "%APPDATA%\kingsoft\wps\jsaddons\checkpoints" rmdir /s /q "%APPDATA%\kingsoft\wps\jsaddons\checkpoints" >nul 2>nul
) else (
    echo.
    echo [INFO] User data was preserved at:
    echo   %APPDATA%\kingsoft\wps\jsaddons\agent-config.json  ^(contains API Key^)
    echo   %APPDATA%\kingsoft\wps\jsaddons\agent-token        ^(local Bearer token^)
    echo   Run "uninstall.bat --purge-data" to delete saved keys and sessions.
)

echo.
echo ============================================================
echo   Uninstall complete
echo ============================================================
echo.
pause
exit /b %RC%
