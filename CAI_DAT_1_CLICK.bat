@echo off
chcp 65001 >nul
setlocal
set "SRC_DIR=%~dp0SOURCE"
if not exist "%SRC_DIR%\install_cadai.py" set "SRC_DIR=%~dp0."
set "TARGET_DIR=C:\CAD_AI_CONNECT"

echo ====================================================================
echo   CAD AI CONNECT (MEP) - CAI DAT 1-CLICK
echo ====================================================================
echo.
echo [0/3] Dang sao chep bo cong cu vao %TARGET_DIR% ...
if not exist "%SRC_DIR%\install_cadai.py" (
    echo [LOI] Khong tim thay install_cadai.py canh file .bat nay. Hay giai nen day du roi chay lai.
    pause
    exit /b 1
)
if /I "%~dp0"=="%TARGET_DIR%\" goto :setup
if not exist "%TARGET_DIR%" mkdir "%TARGET_DIR%"
xcopy /E /Y /I "%SRC_DIR%\*" "%TARGET_DIR%\" >nul
if errorlevel 1 (
    echo [LOI] Khong copy duoc file vao %TARGET_DIR%. Hay kiem tra quyen ghi o C:.
    pause
    exit /b 1
)

:setup
call "%TARGET_DIR%\run_post_install.bat" "%TARGET_DIR%" "autocad,zwcad" "claude,gemini,antigravity"
if errorlevel 1 echo [LOI] CAI DAT CHUA THANH CONG - xem thong bao phia tren.
echo.
pause
