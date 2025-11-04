@echo off
chcp 65001 >nul
echo ===============================================
echo    SAP DMS 첨부파일 다운로더 - 간단 버전
echo ===============================================
echo.

REM 현재 디렉토리를 스크립트 위치로 변경
cd /d "%~dp0"

REM Python 설치 확인
python --version >nul 2>&1
if errorlevel 1 (
    echo ❌ Python이 설치되지 않았습니다.
    echo.
    echo Python 3.7 이상을 설치하고 다시 실행해주세요.
    echo 다운로드: https://www.python.org/downloads/
    echo.
    pause
    exit /b 1
)

echo ✅ Python 확인 완료

REM 필요한 패키지 설치 확인 및 설치
echo.
echo 📦 필요한 패키지 확인 중...

python -c "import tkinter" >nul 2>&1
if errorlevel 1 (
    echo ❌ tkinter 모듈이 없습니다. Python 재설치가 필요할 수 있습니다.
    pause
    exit /b 1
)

python -c "import win32com.client" >nul 2>&1
if errorlevel 1 (
    echo 📦 pywin32 모듈 설치 중...
    pip install pywin32
    if errorlevel 1 (
        echo ❌ pywin32 설치에 실패했습니다.
        echo.
        echo 수동으로 다음 명령어를 실행해주세요:
        echo pip install pywin32
        echo.
        pause
        exit /b 1
    )
)

python -c "import pandas" >nul 2>&1
if errorlevel 1 (
    echo 📦 pandas 모듈 설치 중...
    pip install pandas openpyxl
    if errorlevel 1 (
        echo ❌ pandas 설치에 실패했습니다.
        pause
        exit /b 1
    )
)

echo ✅ 모든 패키지 확인 완료
echo.

REM 프로그램 실행
echo 🚀 DMS 다운로더 시작...
echo.
python dms_downloader_simple.py

REM 실행 완료
echo.
echo 프로그램이 종료되었습니다.
pause