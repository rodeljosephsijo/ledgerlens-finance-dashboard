@echo off
setlocal
title LedgerLens Finance Dashboard
cd /d "%~dp0"

set "APP_PORT=4000"
if exist ".env" (
    for /f "usebackq tokens=1,* delims==" %%A in (".env") do (
        if /i "%%A"=="PORT" if not "%%B"=="" set "APP_PORT=%%B"
    )
)
set "APP_URL=http://localhost:%APP_PORT%"

where node >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Node.js was not found on PATH. Please install Node.js and try again.
    pause
    exit /b 1
)

rem If the server is already running, just open the browser.
powershell -NoProfile -Command "try { Invoke-WebRequest -UseBasicParsing -Uri '%APP_URL%/api/health' -TimeoutSec 2 | Out-Null; exit 0 } catch { exit 1 }"
if not errorlevel 1 (
    echo LedgerLens is already running at %APP_URL%. Opening browser...
    start "" "%APP_URL%"
    exit /b 0
)

if not exist "server\node_modules" (
    echo Installing server dependencies...
    call npm --prefix server install
    if errorlevel 1 (
        echo [ERROR] Failed to install server dependencies.
        pause
        exit /b 1
    )
)

if not exist "client\node_modules" (
    echo Installing client dependencies...
    call npm --prefix client install
    if errorlevel 1 (
        echo [ERROR] Failed to install client dependencies.
        pause
        exit /b 1
    )
)

if not exist "client\dist\index.html" (
    echo Building frontend ^(first launch only^)...
    call npm run build
    if errorlevel 1 (
        echo [ERROR] Frontend build failed.
        pause
        exit /b 1
    )
)

echo.
echo ==================================================
echo   Starting LedgerLens Finance Dashboard
echo   URL: %APP_URL%
echo   Close this window ^(or press Ctrl+C^) to stop.
echo ==================================================
echo.

rem Open browser automatically once /api/health responds (up to ~90 seconds).
start "" /b powershell -NoProfile -WindowStyle Hidden -Command "for ($i = 0; $i -lt 90; $i++) { try { $r = Invoke-WebRequest -UseBasicParsing -Uri '%APP_URL%/api/health' -TimeoutSec 2; if ($r.StatusCode -eq 200) { Start-Process '%APP_URL%'; break } } catch {} Start-Sleep -Seconds 1 }"

call npm start
if errorlevel 1 (
    echo.
    echo [ERROR] Server stopped unexpectedly.
    pause
    exit /b 1
)
