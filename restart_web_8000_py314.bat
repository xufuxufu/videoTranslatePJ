@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ==========================================
echo Restart DEV Web App - Python 3.14 - Port 8000
echo This script only stops 0.0.0.0:8000, not formal 8000.
echo ==========================================

set NO_COLOR=1
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1

powershell -NoProfile -ExecutionPolicy Bypass -Command "$conn=Get-NetTCPConnection -LocalAddress '0.0.0.0' -LocalPort 8000 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1; if($conn){Write-Host ('Stopping dev 8000 PID ' + $conn.OwningProcess); Stop-Process -Id $conn.OwningProcess -Force; Start-Sleep -Seconds 1}else{Write-Host 'No dev 8000 uvicorn process found.'}"

start "Media Dev 8000" /min py -3.14 -m uvicorn media_web_app_db_v12_easy_mobile:app --host 0.0.0.0 --port 8000 --no-use-colors

timeout /t 5 /nobreak >nul
powershell -NoProfile -ExecutionPolicy Bypass -Command "try{(Invoke-WebRequest -UseBasicParsing http://127.0.0.1:8000/health -TimeoutSec 10).Content}catch{Write-Host ('Health check failed: ' + $_.Exception.Message); exit 1}"

pause
