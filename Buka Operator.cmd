@echo off
cd /d "%~dp0"
where node.exe >nul 2>nul
if errorlevel 1 (
  echo Node.js diperlukan untuk membuka panel dengan perender PowerPoint.
  pause
  exit /b 1
)
powershell.exe -NoProfile -NonInteractive -WindowStyle Hidden -Command "Start-Process -FilePath (Get-Command node.exe).Source -ArgumentList 'powerpoint-service.js' -WorkingDirectory (Get-Location).Path -WindowStyle Hidden"
