@echo off
setlocal
set "APP_DIR=%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (
  start "LapPhieuWeb" /min powershell.exe -NoProfile -WindowStyle Hidden -Command "Set-Location -LiteralPath '%APP_DIR%'; py -3 app.py"
) else (
  start "LapPhieuWeb" /min powershell.exe -NoProfile -WindowStyle Hidden -Command "Set-Location -LiteralPath '%APP_DIR%'; python app.py"
)
timeout /t 2 /nobreak >nul
start "" "http://127.0.0.1:8765"
endlocal
