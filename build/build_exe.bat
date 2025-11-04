@echo off
chcp 65001 >nul
echo ===============================================
echo    DMS 다운로더 EXE 빌드 스크립트
echo ===============================================
echo.

REM 현재 디렉토리를 스크립트 위치로 변경 (build 폴더)
cd /d "%~dp0"

echo 📂 작업 폴더: %CD%
echo 📂 소스 파일: ..\dms_downloader_simple.py
echo.

REM PyInstaller 설치 확인
python -c "import PyInstaller" >nul 2>&1
if errorlevel 1 (
    echo 📦 PyInstaller 설치 중...
    pip install pyinstaller
    if errorlevel 1 (
        echo ❌ PyInstaller 설치 실패
        pause
        exit /b 1
    )
)

echo ✅ PyInstaller 확인 완료
echo.

REM 이전 빌드 폴더 삭제
if exist "build" rmdir /s /q build
if exist "dist" rmdir /s /q dist
if exist "*.spec" del /q *.spec

echo 🔨 EXE 빌드 시작...
echo.

REM PyInstaller로 빌드 (단일 파일, GUI 모드)
pyinstaller ^
    --onefile ^
    --windowed ^
    --name "DMS다운로더" ^
    --icon=NONE ^
    --add-data "..\README_DMS_다운로더.md;." ^
    --clean ^
    ..\dms_downloader_simple.py

if errorlevel 1 (
    echo ❌ 빌드 실패
    pause
    exit /b 1
)

echo.
echo ✅ 빌드 완료!
echo.
echo 📁 실행 파일 위치: dist\DMS다운로더.exe
echo.

REM 배포 폴더 생성
if not exist "배포용" mkdir "배포용"
copy "dist\DMS다운로더.exe" "배포용\"
if exist "..\README_DMS_다운로더.md" copy "..\README_DMS_다운로더.md" "배포용\"

echo 📦 배포 폴더 생성 완료: build\배포용\
echo.
echo ✨ 이제 'build\배포용' 폴더 안의 파일을 다른 사람에게 전달하면 됩니다!
echo.

pause
