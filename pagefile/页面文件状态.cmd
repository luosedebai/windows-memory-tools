@echo off
chcp 65001 >nul
setlocal
set "PS1=%~dp0Verify-Pagefile.ps1"
if not exist "%PS1%" (
  echo [ERROR] Verify-Pagefile.ps1 not found next to this .cmd
  pause
  exit /b 1
)
where pwsh.exe >nul 2>nul
if errorlevel 1 (
  echo [ERROR] pwsh 7 not found in PATH. Install PowerShell 7 and retry.
  pause
  exit /b 1
)
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File "%PS1%"
set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" echo [ERROR] exit code %RC%
pause
exit /b %RC%
