@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ==========================================
echo Run Web App - Python 3.14 / No Color Log
echo ==========================================

set NO_COLOR=1
set IG_COOKIE_FILE=E:\xf\AIPJ\videoTranslatePJ\ig_cookies.txt
py -3.14 -m uvicorn media_web_app_db_v12_easy_mobile:app --host 0.0.0.0 --port 8000 --no-use-colors
pause
