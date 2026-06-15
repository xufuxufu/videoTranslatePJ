@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ==========================================
echo Setup Python 3.14 Environment
echo ==========================================

py -3.14 --version
if %errorlevel% neq 0 (
    echo ERROR: Python 3.14 not found.
    echo Please install Python 3.14 first.
    pause
    exit /b 1
)

echo.
echo [1/4] Upgrade pip...
py -3.14 -m pip install --upgrade pip setuptools wheel

echo.
echo [2/4] Install packages...
if exist requirements_relative.txt (
    py -3.14 -m pip install -r requirements_relative.txt
) else (
    py -3.14 -m pip install openpyxl requests pillow numpy fastapi uvicorn python-multipart yt-dlp
)

echo.
echo [3/4] Check ffmpeg...
where ffmpeg >nul 2>nul
if %errorlevel% neq 0 (
    echo WARNING: ffmpeg not found in PATH.
    echo Please add ffmpeg\bin to PATH.
) else (
    ffmpeg -version | findstr /i "ffmpeg version"
)

echo.
echo [4/4] Check yt-dlp...
py -3.14 -m yt_dlp --version

echo.
echo Done.
pause
