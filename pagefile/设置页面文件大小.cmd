@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion
set "PS1=%~dp0Set-Pagefile.ps1"
if not exist "%PS1%" goto :nops
where pwsh.exe >nul 2>nul
if errorlevel 1 goto :nopwsh
echo ======================================================
echo  Set pagefile size - C:\pagefile.sys (fixed, initial=max)
echo ======================================================
set "MB="
set /p "MB=Size in MB (1024-262144), empty = cancel: "
if not defined MB goto :cancel
echo !MB!| findstr /r /c:"^[0-9][0-9]*$" >nul
if errorlevel 1 goto :notnum
if !MB! LSS 1024 goto :small
if !MB! GTR 262144 goto :big
echo.
echo Will set: C:\pagefile.sys = !MB! MB  (fixed, initial = max)
echo A UAC prompt will appear next. Reboot is required afterwards.
choice /c YN /m "Continue"
if errorlevel 2 goto :cancel
pwsh.exe -NoProfile -ExecutionPolicy Bypass -File "%PS1%" -SizeMB !MB!
set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" echo [ERROR] exit code %RC%
echo Done. Reboot for the new size to take effect.
pause
exit /b %RC%

:cancel
echo Cancelled. Nothing changed.
pause
exit /b 0
:notnum
echo [ERROR] not a number: !MB!
pause
exit /b 1
:small
echo [ERROR] too small, minimum 1024 MB
pause
exit /b 1
:big
echo [ERROR] too large, maximum 262144 MB
pause
exit /b 1
:nops
echo [ERROR] Set-Pagefile.ps1 not found next to this .cmd
pause
exit /b 1
:nopwsh
echo [ERROR] pwsh 7 not found in PATH. Install PowerShell 7 and retry.
pause
exit /b 1
