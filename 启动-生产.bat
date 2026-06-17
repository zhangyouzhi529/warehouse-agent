@echo off
chcp 65001 >nul 2>&1
title 仓管智能体 - 生产模式
cd /d "%~dp0"

set HOST=0.0.0.0
set PORT=5000
set FLASK_DEBUG=0

echo ============================================================
echo   仓管智能体 - 生产模式 (waitress)
echo   http://%HOST%:%PORT%
echo ============================================================
echo.

start "" cmd /c "timeout /t 2 /nobreak >nul && start http://localhost:%PORT%"

python server.py

echo.
echo Server stopped. Press any key to close...
pause >nul
