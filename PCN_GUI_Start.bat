@echo off
setlocal

cd /d "%~dp0"

echo ============================================
echo   Microchip PCN GUI START
echo ============================================
echo.

if not exist "pcn_gui.py" (
    echo [오류] 현재 폴더에 pcn_gui.py 가 없습니다.
    echo 이 bat 파일을 pcn_gui.py 와 같은 폴더에 두고 다시 실행하세요.
    echo.
    pause
    exit /b 1
)

where py >nul 2>nul
if %errorlevel%==0 (
    py -3 -m streamlit run pcn_gui.py
    goto end
)

where python >nul 2>nul
if %errorlevel%==0 (
    python -m streamlit run pcn_gui.py
    goto end
)

echo [오류] Python 실행 파일을 찾지 못했습니다.
echo Python 설치 후 다시 실행하세요.
echo.
echo 필요한 패키지 예시:
echo   pip install streamlit pandas openpyxl requests selenium webdriver-manager pywin32
echo.
pause
exit /b 1

:end
echo.
echo 프로그램이 종료되었습니다.
pause
endlocal