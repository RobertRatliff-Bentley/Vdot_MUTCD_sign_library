@echo off
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install.ps1" -Uninstall %*
set EXITCODE=%ERRORLEVEL%
echo.
pause
exit /b %EXITCODE%
