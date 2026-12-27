@echo off
REM ============================================================
REM  WPS Sheet Agent - One-click installer
REM
REM  1. Install dependencies
REM  2. Build the addon bundle
REM  3. Register the addon into WPS (write jsaddons\publish.xml)
REM
REM  NOTE: ASCII-only text on purpose. cmd.exe decodes .bat files
REM        with the system ANSI codepage (GBK on Chinese Windows),
REM        so UTF-8 Chinese comments would be garbled and executed
REM        as commands. Keep this file ASCII-only.
REM ============================================================

setlocal
cd /d "%~dp0"

set "PORT=8787"

echo ============================================================
echo   WPS Sheet Agent - Installer
echo ============================================================
echo.

REM ---------- 1. check Node.js & WPS running state ----------
where node >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Node.js not found. Please install Node.js 18+.
    echo         Download: https://nodejs.org/
    pause
    exit /b 1
)

tasklist /FI "IMAGENAME eq et.exe" 2>nul | find /I "et.exe" >nul
if not errorlevel 1 (
    echo [WARN] WPS Spreadsheet ^(et.exe^) is currently running.
    echo        After install finishes, please fully exit WPS ^(including tray icon^) and reopen it.
    echo.
)

REM ---------- 2. install deps ----------
if not exist "node_modules\" (
    echo [1/4] Installing dependencies ...
    if exist "package-lock.json" (
        call npm ci --registry=https://registry.npmmirror.com
    ) else (
        call npm install --registry=https://registry.npmmirror.com
    )
    if errorlevel 1 (
        echo [ERROR] Dependency installation failed. Check your network.
        pause
        exit /b 1
    )
) else (
    echo [1/4] Dependencies already installed, skipping.
)

REM ---------- 3. clean WPS addon cache ----------
echo [2/4] Cleaning old WPS addon cache ...
if exist "%APPDATA%\kingsoft\wps\jsaddons\cache" (
    rmdir /s /q "%APPDATA%\kingsoft\wps\jsaddons\cache" >nul 2>nul
)

REM ---------- 4. build ----------
echo [3/4] Building addon ...
call npm run build
if errorlevel 1 (
    echo [ERROR] Build failed.
    pause
    exit /b 1
)

REM ---------- 5. register ----------
echo [4/4] Registering addon into WPS ...
call node server/register.js --port %PORT%
if errorlevel 1 (
    echo [ERROR] Registration failed.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   Installation complete
echo ============================================================
echo.
echo   Next steps:
echo     1. Start the local service (keep the window open):
echo          start.bat
echo     2. Fully exit WPS Office (including the system tray icon)
echo     3. Reopen WPS Spreadsheet
echo     4. Find the "Sheet Agent" tab in the ribbon
echo.
echo   To uninstall: node server/register.js --uninstall
echo.
pause
exit /b 0
