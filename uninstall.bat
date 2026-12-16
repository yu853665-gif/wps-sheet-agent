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

echo [1/4] Stopping local daemon service ...
call node server\daemon.js stop

echo [2/4] Removing Windows auto-start entry ...
call node server\install-task.js --remove

echo [3/4] Unregistering addon from WPS ...
call node server\register.js --uninstall

echo [4/4] Cleaning WPS addon cache ...
if exist "%APPDATA%\kingsoft\wps\jsaddons\cache" (
    rmdir /s /q "%APPDATA%\kingsoft\wps\jsaddons\cache" >nul 2>nul
)

echo.
echo ============================================================
echo   Uninstall complete
echo ============================================================
echo.
pause
