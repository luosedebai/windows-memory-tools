@echo off
setlocal
rem FreeMemForGame - entry point. ASCII only on purpose.
set "PS1=%~dp0FreeMemForGame.ps1"
if not exist "%PS1%" (
  echo [ERROR] FreeMemForGame.ps1 not found next to this bat.
  pause
  exit /b 1
)
set "PSEXE="
where pwsh.exe >nul 2>nul && set "PSEXE=pwsh.exe"
if not defined PSEXE (
  where powershell.exe >nul 2>nul && set "PSEXE=powershell.exe"
)
if not defined PSEXE (
  echo [ERROR] PowerShell not found.
  pause
  exit /b 1
)
"%PSEXE%" -NoProfile -ExecutionPolicy Bypass -STA -File "%PS1%" %*
set "RC=%ERRORLEVEL%"
echo.
echo [exit code %RC%]
pause
exit /b %RC%
