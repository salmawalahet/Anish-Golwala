@echo off
set "STARTUP_VBS=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\GST-Reconciler-Startup.vbs"
if exist "%STARTUP_VBS%" (
  del /f /q "%STARTUP_VBS%"
  echo Removed auto-start entry: %STARTUP_VBS%
) else (
  echo Auto-start entry was not found.
)
pause
