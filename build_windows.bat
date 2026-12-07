@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

echo ============================================================================
echo   DONG GOI PORTABLE: AutoFormat Van Ban - BCHQS Phuoc Hai (Windows 10/11)
echo ============================================================================
echo.

REM 1. Kiem tra Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [LOI] Khong tim thay Python trong PATH. Vui long cai Python 3.11+ (tick Add Python to PATH).
    pause
    exit /b 1
)

REM 2. Tao moi truong ao build neu chua co
if not exist ".venv_build" (
    echo [1/5] Dang tao moi truong ao .venv_build ...
    python -m venv .venv_build
    if errorlevel 1 exit /b 1
)

call .venv_build\Scripts\activate.bat

echo [2/5] Dang cai dat thu vien tu requirements.txt ...
python -m pip install --upgrade pip
pip install -r requirements.txt
if errorlevel 1 (
    echo [LOI] Cai dat thu vien that bai.
    pause
    exit /b 1
)

echo [3/5] Dang don dep thu muc build/ va dist/ cu ...
if exist "build" rmdir /s /q "build"
if exist "dist\AutoFormat" rmdir /s /q "dist\AutoFormat"
if exist "dist\AutoFormat_BCHQS_PhuocHai" rmdir /s /q "dist\AutoFormat_BCHQS_PhuocHai"
if exist "dist\AutoFormat_BCHQS_PhuocHai.zip" del /f /q "dist\AutoFormat_BCHQS_PhuocHai.zip"

echo [4/5] Dang dong goi PyInstaller (--onedir --windowed) ...
pyinstaller ^
  --noconfirm ^
  --clean ^
  --onedir ^
  --windowed ^
  --name "AutoFormat" ^
  --add-data "static;static" ^
  --collect-all webview ^
  --collect-all docx ^
  --hidden-import uvicorn.logging ^
  --hidden-import uvicorn.loops.auto ^
  --hidden-import uvicorn.protocols.http.auto ^
  --hidden-import uvicorn.protocols.websockets.auto ^
  --hidden-import uvicorn.lifespan.on ^
  --hidden-import python_multipart ^
  --hidden-import multipart ^
  app\main.py

if errorlevel 1 (
    echo [LOI] PyInstaller dong goi that bai!
    pause
    exit /b 1
)

echo [5/5] Dang hoan thien cau truc thu muc Portable va nen file .zip ...
move "dist\AutoFormat" "dist\AutoFormat_BCHQS_PhuocHai" >nul
mkdir "dist\AutoFormat_BCHQS_PhuocHai\data\outputs"

powershell -NoProfile -Command "Compress-Archive -Path 'dist\AutoFormat_BCHQS_PhuocHai' -DestinationPath 'dist\AutoFormat_BCHQS_PhuocHai.zip' -Force"

echo.
echo ============================================================================
echo   HOAN TAT!
echo   - Thu muc chay Portable : dist\AutoFormat_BCHQS_PhuocHai\
echo   - File chay chinh       : dist\AutoFormat_BCHQS_PhuocHai\AutoFormat.exe
echo   - Thu muc du lieu       : dist\AutoFormat_BCHQS_PhuocHai\data\
echo   - File nen gui may khac : dist\AutoFormat_BCHQS_PhuocHai.zip
echo ============================================================================
pause
