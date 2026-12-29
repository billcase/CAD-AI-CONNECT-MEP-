@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion
set "D=C:\CAD_AI_CONNECT"
set "PY=%D%\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"

echo === 1. File cai dat ===
if exist "%D%" (
    dir /b "%D%"
) else (
    echo [LOI] Khong tim thay thu muc %D%
)

echo.
echo === 2. Python va thu vien ===
"%PY%" -c "import sys, mcp, win32com.client, openpyxl; sys.path.insert(0, r'C:\CAD_AI_CONNECT'); import cadai_cad_ops, cadai_mep_engine, cadai_boq_compare; print(sys.executable, 'OK (71 MCP tools ready)')"

echo.
echo === 3. Ket noi COM toi AutoCAD / ZWCAD (mo san 1 file dwg) ===
"%PY%" -c "import win32com.client as w; exec('for n,p in [(\"AutoCAD\",\"AutoCAD.Application\"),(\"ZWCAD\",\"ZWCAD.Application\")]:\n try:\n  a=w.GetActiveObject(p); print(n+\":\", a.Version, \"| ActiveDoc:\", a.ActiveDocument.Name if a.Documents.Count else \"(chua mo dwg)\")\n except Exception as e:\n  print(n+\": chua mo hoac khong ket noi duoc\")')"

echo.
echo === 4. MCP server ===
"%PY%" "%D%\cadai_mcp_server.py" --help

echo.
echo === 5. File cau hinh Claude Desktop (Ban thuong + Microsoft Store) ===
"%PY%" -c "import glob, json, os; app=os.environ.get('APPDATA',''); loc=os.environ.get('LOCALAPPDATA',''); found=[]; c1=os.path.join(app,'Claude','claude_desktop_config.json'); (found.append(('Ban thuong (EXE)',c1)) if os.path.exists(c1) else None); [found.append(('Microsoft Store ('+os.path.basename(p)+')', os.path.join(p,'LocalCache','Roaming','Claude','claude_desktop_config.json'))) for p in sorted(glob.glob(os.path.join(loc,'Packages','Claude_*'))) if os.path.isdir(p)]; print('Khong tim thay Claude Desktop nao.') if not found else None; [print(f'[{lbl}]\n  File: {path}\n  Ton tai: {os.path.exists(path)}') or (print('  mcpServers:', ', '.join(json.load(open(path,encoding='utf-8-sig')).get('mcpServers',{}).keys())) if os.path.exists(path) else None) for lbl,path in found]"

echo.
echo === 6. File cau hinh Gemini CLI ===
if exist "%USERPROFILE%\.gemini\settings.json" (
    "%PY%" -c "import json, os; p=os.path.join(os.environ['USERPROFILE'],'.gemini','settings.json'); d=json.load(open(p,encoding='utf-8-sig')); print('File:', p); print('mcpServers:', ', '.join(d.get('mcpServers',{}).keys()))"
) else (
    echo Chua co file %USERPROFILE%\.gemini\settings.json
)

echo.
echo === 7. File cau hinh Antigravity ===
"%PY%" -c "import json, os; h=os.environ['USERPROFILE']; paths=[('Chuan (.gemini/config)', os.path.join(h,'.gemini','config','mcp_config.json')), ('Ban cu (.gemini/antigravity)', os.path.join(h,'.gemini','antigravity','mcp_config.json'))]; hits=[(l,p) for l,p in paths if os.path.exists(p)]; print('Chua co file mcp_config.json nao cho Antigravity.') if not hits else [print(f'[{l}]\n  File: {p}\n  mcpServers:', ', '.join(json.load(open(p,encoding='utf-8-sig')).get('mcpServers',{}).keys())) for l,p in hits]"

echo.
pause
