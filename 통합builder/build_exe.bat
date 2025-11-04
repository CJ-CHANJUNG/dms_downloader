@echo off
chcp 65001 >nul
echo ===============================================
echo    DMS 통합 다운로더 EXE 빌드 스크립트
echo ===============================================
echo.

REM 현재 디렉토리를 스크립트 위치로 변경 (통합builder 폴더)
cd /d "%~dp0"

echo 📂 작업 폴더: %CD%
echo 📂 소스 파일: ..\dms_downloader_unified.py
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
    --name "DMS통합다운로더" ^
    --icon=NONE ^
    --add-data "..\README_통합_다운로더.md;." ^
    --clean ^
    ..\dms_downloader_unified.py

if errorlevel 1 (
    echo ❌ 빌드 실패
    pause
    exit /b 1
)

echo.
echo ✅ 빌드 완료!
echo.
echo 📁 실행 파일 위치: dist\DMS통합다운로더.exe
echo.

REM 배포 폴더 생성
if not exist "배포용" mkdir "배포용"
copy "dist\DMS통합다운로더.exe" "배포용\"
if exist "..\README_통합_다운로더.md" copy "..\README_통합_다운로더.md" "배포용\사용설명서.md"

REM 배포용 간단 가이드 생성
echo # DMS 통합 다운로더 > "배포용\빠른시작.txt"
echo. >> "배포용\빠른시작.txt"
echo ## 실행 방법 >> "배포용\빠른시작.txt"
echo 1. SAP GUI를 실행하고 로그인하세요 >> "배포용\빠른시작.txt"
echo 2. DMS통합다운로더.exe를 더블클릭하세요 >> "배포용\빠른시작.txt"
echo 3. 전표번호를 입력하세요: >> "배포용\빠른시작.txt"
echo    - 8자리: 매출전표 ^(예: 94408946^) >> "배포용\빠른시작.txt"
echo    - 10자리: 매입전표 ^(예: 5105824933^) >> "배포용\빠른시작.txt"
echo    - 혼합 입력 가능! >> "배포용\빠른시작.txt"
echo 4. 다운로드 시작 버튼을 클릭하세요 >> "배포용\빠른시작.txt"
echo. >> "배포용\빠른시작.txt"
echo ## 저장 위치 >> "배포용\빠른시작.txt"
echo EXE 파일이 있는 폴더에 DMS_Downloads 폴더가 생성됩니다 >> "배포용\빠른시작.txt"
echo - Billing/ : 매출 전표 첨부파일 >> "배포용\빠른시작.txt"
echo - LIV/ : 매입 전표 첨부파일 >> "배포용\빠른시작.txt"
echo. >> "배포용\빠른시작.txt"
echo ## 필수 조건 >> "배포용\빠른시작.txt"
echo - SAP GUI 설치 및 로그인 필요 >> "배포용\빠른시작.txt"
echo - SAP 스크립팅 활성화 필요 >> "배포용\빠른시작.txt"
echo   ^(SAP Logon - 옵션 - 접근성^&스크립팅 - 스크립팅 탭 - '스크립팅 사용' 체크^) >> "배포용\빠른시작.txt"
echo. >> "배포용\빠른시작.txt"
echo 상세 정보는 사용설명서.md 파일을 참조하세요 >> "배포용\빠른시작.txt"

echo.
echo 📦 배포 폴더 생성 완료: 통합builder\배포용\
echo.
echo ✨ 배포 파일 목록:
echo    - DMS통합다운로더.exe (실행 파일)
echo    - 사용설명서.md (상세 가이드)
echo    - 빠른시작.txt (빠른 시작 가이드)
echo.
echo 🎁 이제 '배포용' 폴더를 압축하여 배포하면 됩니다!
echo.

pause
