@echo off
chcp 65001 >nul
setlocal
set "SRC_DIR=%~dp0SOURCE"
if not exist "%SRC_DIR%\install_cadai.py" set "SRC_DIR=%~dp0."
set "TARGET_DIR=C:\CAD_AI_CONNECT"

echo ========================================================================
echo   CAD AI CONNECT (MEP) v9 (1.8.0) - CAI DAT 1-CLICK
echo   89 MCP Tools + AutoLISP Studio + Quan ly Skill + 4 Antigravity Agents
echo ========================================================================
echo.
echo [0/4] Dang sao chep bo cong cu, AutoLISP Studio, Skills va 4 Agents vao %TARGET_DIR% ...
if not exist "%SRC_DIR%\install_cadai.py" (
    echo [LOI] Khong tim thay install_cadai.py canh file .bat nay. Hay giai nen day du roi chay lai.
    pause
    exit /b 1
)
if /I not "%~dp0"=="%TARGET_DIR%\" (
    if not exist "%TARGET_DIR%" mkdir "%TARGET_DIR%"
    xcopy /E /Y /I "%SRC_DIR%\*" "%TARGET_DIR%\" >nul
    if errorlevel 1 (
        echo [LOI] Khong copy duoc file vao %TARGET_DIR%. Hay kiem tra quyen ghi o C:.
        pause
        exit /b 1
    )
)

REM Tao san thu muc lam viec cho AutoLISP Studio va Skills
if not exist "%TARGET_DIR%\LISP_STUDIO" mkdir "%TARGET_DIR%\LISP_STUDIO"
if not exist "%TARGET_DIR%\skills" mkdir "%TARGET_DIR%\skills"

REM Du phong truong hop thu muc skills nam o ngoai (cung cap voi .bat)
if exist "%~dp0skills\autolisp-studio\SKILL.md" (
    if not exist "%TARGET_DIR%\skills\autolisp-studio\SKILL.md" (
        xcopy /E /Y /I "%~dp0skills\*" "%TARGET_DIR%\skills\" >nul
        echo [OK] Da sao chep du phong thu muc skills vao %TARGET_DIR%\skills
    )
) else if exist "%~dp0skills\tao-skill\SKILL.md" (
    if not exist "%TARGET_DIR%\skills\tao-skill\SKILL.md" (
        xcopy /E /Y /I "%~dp0skills\*" "%TARGET_DIR%\skills\" >nul
        echo [OK] Da sao chep du phong thu muc skills vao %TARGET_DIR%\skills
    )
)

REM Du phong truong hop file agent nam o thu muc ngoai (cung cap voi .bat)
if not exist "%TARGET_DIR%\agents\cadai-orchestrator.md" (
    if exist "%~dp0agents\cadai-orchestrator.md" (
        if not exist "%TARGET_DIR%\agents" mkdir "%TARGET_DIR%\agents"
        xcopy /Y /I "%~dp0agents\cadai-*.md" "%TARGET_DIR%\agents\" >nul
    ) else if exist "%~dp0cadai-orchestrator.md" (
        if not exist "%TARGET_DIR%\agents" mkdir "%TARGET_DIR%\agents"
        xcopy /Y /I "%~dp0cadai-*.md" "%TARGET_DIR%\agents\" >nul
    )
)

REM Kiem tra nhanh 2 module moi (AutoLISP Studio + Skill Manager)
if not exist "%TARGET_DIR%\cadai_autolisp_studio.py" (
    echo [CANH BAO] Chua thay cadai_autolisp_studio.py trong %TARGET_DIR%.
)
if not exist "%TARGET_DIR%\cadai_skill_tools.py" (
    echo [CANH BAO] Chua thay cadai_skill_tools.py trong %TARGET_DIR%.
)

call "%TARGET_DIR%\run_post_install.bat" "%TARGET_DIR%" "autocad,zwcad" "claude,gemini,antigravity"
set "INSTALL_RC=%ERRORLEVEL%"
if not "%INSTALL_RC%"=="0" (
    echo [LOI] CAI DAT CHUA THANH CONG ^(ma %INSTALL_RC%^) - xem thong bao phia tren.
    echo.
    pause
    exit /b %INSTALL_RC%
)

REM Bao dam 4 Custom Agents luon co mat o ca C:\CAD_AI_CONNECT\.agents va %USERPROFILE%\.gemini\agents
if exist "%TARGET_DIR%\agents\cadai-orchestrator.md" (
    if not exist "%TARGET_DIR%\.agents\cadai-orchestrator.md" (
        if not exist "%TARGET_DIR%\.agents" mkdir "%TARGET_DIR%\.agents"
        xcopy /Y /I "%TARGET_DIR%\agents\cadai-*.md" "%TARGET_DIR%\.agents\" >nul
        echo [OK] Da sao chep du phong 4 Custom Agents vao %TARGET_DIR%\.agents
    )
    if not exist "%USERPROFILE%\.gemini\agents\cadai-orchestrator.md" (
        if not exist "%USERPROFILE%\.gemini\agents" mkdir "%USERPROFILE%\.gemini\agents"
        xcopy /Y /I "%TARGET_DIR%\agents\cadai-*.md" "%USERPROFILE%\.gemini\agents\" >nul
        echo [OK] Da sao chep du phong 4 Custom Agents vao %USERPROFILE%\.gemini\agents
    )
) else (
    echo [CANH BAO] Khong thay thu muc agents\cadai-*.md de cai dat cho Antigravity.
)

REM Bao cao trang thai Skills da cai
if exist "%TARGET_DIR%\skills\autolisp-studio\SKILL.md" (
    echo [OK] Skill 'autolisp-studio' san sang tai %TARGET_DIR%\skills\autolisp-studio\SKILL.md
)
if exist "%TARGET_DIR%\skills\tao-skill\SKILL.md" (
    echo [OK] Skill 'tao-skill' san sang tai %TARGET_DIR%\skills\tao-skill\SKILL.md
)

echo.
pause
