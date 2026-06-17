@echo off
title Warehouse Agent
cd /d "%~dp0"

echo ============================================================
echo   Warehouse Agent - Starting...
echo   http://localhost:5000
echo ============================================================
echo.

start "" cmd /c "timeout /t 2 /nobreak >nul && start http://localhost:5000"

python server.py

echo.
echo Server stopped. Press any key to close...
pause >nul
