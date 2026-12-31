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
echo === 2. Python, thu vien va 89 MCP Tools (CAD + MEP + AutoLISP Studio + Skill Manager) ===
"%PY%" -c "import sys, mcp, win32com.client, openpyxl; sys.path.insert(0, r'C:\CAD_AI_CONNECT'); import cadai_cad_ops, cadai_mep_engine, cadai_boq_compare, cadai_autolisp_studio, cadai_skill_tools, cadai_mcp_server; assert hasattr(cadai_mep_engine, 'build_hybrid_boq') and hasattr(cadai_mep_engine, 'detect_1line_valves_and_accessories'); assert hasattr(cadai_autolisp_studio, 'register_autolisp_studio') and hasattr(cadai_skill_tools, 'register_skill_tools'); srv = cadai_mcp_server.create_server('autocad'); tm = getattr(srv, '_tool_manager', None); cnt = len(tm._tools) if (tm and hasattr(tm, '_tools')) else -1; print(sys.executable, 'OK v9 (' + str(cnt) + ' MCP tools: 56 CAD + 16 MEP + 14 AutoLISP Studio + 3 Skill Manager)')"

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
echo === 8. Custom Agents cho Antigravity (4 file cadai-*.md) ===
"%PY%" -c "import os; d=r'C:\CAD_AI_CONNECT'; h=os.environ['USERPROFILE']; req=['cadai-orchestrator.md','cadai-boq-qs.md','cadai-mep-drafter.md','cadai-qa-auditor.md']; paths=[('Nguon (agents)', os.path.join(d,'agents')), ('Workspace (.agents)', os.path.join(d,'.agents')), ('Toan cuc (.gemini/agents)', os.path.join(h,'.gemini','agents'))]; [print(f'[{lbl}] {p}: {sum(os.path.exists(os.path.join(p,f)) for f in req)}/4 file' + (' | Thieu: ' + ', '.join(f for f in req if not os.path.exists(os.path.join(p,f))) if any(not os.path.exists(os.path.join(p,f)) for f in req) else ' OK')) for lbl,p in paths]"

echo.
echo === 9. AutoLISP Studio va Skills (C:\CAD_AI_CONNECT\skills & LISP_STUDIO) ===
"%PY%" -c "import os, sys; d=r'C:\CAD_AI_CONNECT'; sys.path.insert(0, d); from cadai_skill_tools import SkillManager; from cadai_autolisp_studio import KnowledgeBase, STUDIO_ROOT; sm=SkillManager(os.path.join(d,'skills')); ls=sm.list_skills(); names=[s['name'] for s in ls['skills']]; kb=KnowledgeBase(); print('[Skills]', ls['skills_dir'], ':', ls['total'], 'skill ->', (', '.join(names) if names else '(chua co)')); print('[AutoLISP Studio]', str(STUDIO_ROOT), ':', len(kb.load_templates()), 'templates,', len(kb.load_snippets()), 'snippets (san sang PIPE3_DRAW XDATA)')"

echo.
pause
