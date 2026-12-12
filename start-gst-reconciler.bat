@echo off
cd /d "%~dp0"
if not exist "client\dist\index.html" (
  echo Building GST Reconciliation Workbench UI...
  call npm run build
)
echo Starting GST Reconciliation Workbench on http://127.0.0.1:3001 ...
start "" "http://127.0.0.1:3001"
npm run start
