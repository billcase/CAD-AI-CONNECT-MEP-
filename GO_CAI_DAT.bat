@echo off
chcp 65001 >nul
setlocal
set "TARGET_DIR=C:\CAD_AI_CONNECT"

echo ====================================================================
echo   CAD AI CONNECT (MEP) - GO CAI DAT
echo ====================================================================
echo.
if exist "%TARGET_DIR%\.venv\Scripts\python.exe" (
    "%TARGET_DIR%\.venv\Scripts\python.exe" "%TARGET_DIR%\uninstall_cadai.py" --install-dir "%TARGET_DIR%"
) else (
    where python >nul 2>&1
    if %errorlevel%==0 (
        python "%TARGET_DIR%\uninstall_cadai.py" --install-dir "%TARGET_DIR%"
    )
)

set /p DEL_DIR="Ban co muon xoa luon thu muc C:\CAD_AI_CONNECT khong? [Y/N] <N>: "
if /I "%DEL_DIR%"=="Y" (
    rmdir /S /Q "%TARGET_DIR%"
    echo [OK] Da xoa thu muc %TARGET_DIR%.
)
echo.
echo Hoan tat go cai dat!
pause
