@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Check-Memory.ps1" -Detailed %*
echo.
pause
