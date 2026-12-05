@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\dev.ps1"
set "palace_exit=%ERRORLEVEL%"
if not "%palace_exit%"=="0" (
  echo.
  echo Avvio Palace non riuscito. Leggi il messaggio sopra.
  pause
)
exit /b %palace_exit%
