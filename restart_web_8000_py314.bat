@echo off
chcp 65001 >nul
cd /d "%~dp0"

net session >nul 2>&1
if not "%errorlevel%"=="0" (
  echo Requesting Administrator permission to restart port 8000...
  powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
  exit /b
)

echo ==========================================
echo Restart Web App - Python 3.14 - Port 8000
echo This script only stops 0.0.0.0:8000.
echo It does not touch dev 8013.
echo ==========================================

set NO_COLOR=1
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1

powershell -NoProfile -ExecutionPolicy Bypass -Command "$conn=Get-NetTCPConnection -LocalAddress '0.0.0.0' -LocalPort 8000 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1; if($conn){Write-Host ('Stopping 8000 PID ' + $conn.OwningProcess); Stop-Process -Id $conn.OwningProcess -Force; Start-Sleep -Seconds 2}else{Write-Host 'No 8000 uvicorn process found.'}; $still=Get-NetTCPConnection -LocalAddress '0.0.0.0' -LocalPort 8000 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1; if($still){Write-Host ('Port 8000 is still occupied by PID ' + $still.OwningProcess); exit 2}"
if not "%errorlevel%"=="0" (
  echo Failed to stop port 8000. Please run this bat as Administrator.
  pause
  exit /b 2
)

start "Media Web 8000" /min py -3.14 -m uvicorn media_web_app_db_v12_easy_mobile:app --host 0.0.0.0 --port 8000 --no-use-colors

timeout /t 5 /nobreak >nul
powershell -NoProfile -ExecutionPolicy Bypass -Command "try{(Invoke-WebRequest -UseBasicParsing http://127.0.0.1:8000/health -TimeoutSec 10).Content}catch{Write-Host ('Health check failed: ' + $_.Exception.Message); exit 1}"

pause
