@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "try { Invoke-WebRequest -Uri 'http://127.0.0.1:8765/api/stop' -Method Post -TimeoutSec 2 | Out-Null; Write-Host 'Lap phieu da dung.' } catch { Write-Host 'App chua chay.' }"
pause
