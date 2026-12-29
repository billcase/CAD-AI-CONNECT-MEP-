@echo off
chcp 65001 >nul
setlocal
set "APP_DIR=%~1"
if "%APP_DIR%"=="" set "APP_DIR=%~dp0"
if "%APP_DIR:~-1%"=="\" set "APP_DIR=%APP_DIR:~0,-1%"
set "CAD_LIST=%~2"
if "%CAD_LIST%"=="" set "CAD_LIST=autocad,zwcad"
set "CLIENT_LIST=%~3"
if "%CLIENT_LIST%"=="" set "CLIENT_LIST=claude,gemini,antigravity"

echo.
echo ====================================================================
echo   CAD AI CONNECT (MEP) - DANG THIET LAP TU DONG...
echo ====================================================================

set "PY_CMD="
py -3 --version >nul 2>&1 && set "PY_CMD=py -3"
if not defined PY_CMD (
    python --version >nul 2>&1 && set "PY_CMD=python"
)

if "%PY_CMD%"=="" (
    echo [THONG BAO] May chua cai Python 3. Dang tu dong tai va cai dat Python 3.12 qua winget...
    where winget >nul 2>&1
    if %errorlevel%==0 (
        winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements
        echo.
        echo [CHU Y] Da cai xong Python 3.12! Hay dong cua so nay va chay lai CAI_DAT_1_CLICK.bat.
        pause
        exit /b 1
    ) else (
        echo [LOI] Khong tim thay Python 3 va khong co winget.
        echo Vui long tai Python tai https://www.python.org/downloads/ (tich chon "Add Python to PATH") roi chay lai.
        pause
        exit /b 1
    )
)

%PY_CMD% "%APP_DIR%\install_cadai.py" --install-dir "%APP_DIR%" --cad "%CAD_LIST%" --clients "%CLIENT_LIST%"
exit /b %errorlevel%
