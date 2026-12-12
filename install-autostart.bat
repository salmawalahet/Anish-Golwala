@echo off
cd /d "%~dp0"

if not exist "client\dist\index.html" (
  echo Building GST Reconciliation Workbench UI...
  call npm run build
)

set "STARTUP_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
set "STARTUP_VBS=%STARTUP_DIR%\GST-Reconciler-Startup.vbs"

(
  echo Set shell = CreateObject^("WScript.Shell"^)
  echo shell.CurrentDirectory = "%~dp0"
  echo shell.Run "cmd /c node server\index.js >> server\server.log 2>&1", 0, False
) > "%STARTUP_VBS%"

echo Auto-start on Windows login installed at:
echo   %STARTUP_VBS%
echo.
echo Starting GST Reconciliation Workbench in the background now...
wscript "%STARTUP_VBS%"
echo Done! Open http://127.0.0.1:3001 in Chrome/Edge (or launch your installed PWA).
pause
