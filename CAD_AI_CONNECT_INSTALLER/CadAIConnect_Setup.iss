; ==========================================================================
; CadAIConnect_Setup.iss - Script Inno Setup 6 dong goi 1 file EXE duy nhat
; Cach build: Mo file nay bang Inno Setup Compiler -> nhan Ctrl+F9 (Compile)
; Ket qua   : Output\CadAIConnect_MEP_Setup.exe
; Yeu cau   : Thu muc SOURCE\ co du cadai_mcp_server.py, cadai_autolisp_studio.py,
;             cadai_skill_tools.py, skills\autolisp-studio\SKILL.md, skills\tao-skill\SKILL.md
; ==========================================================================

#define MyAppName      "Cad AI Connect (MEP)"
#define MyAppVersion   "1.8.0"
#define MyAppPublisher "Le Ngoc Bach"
#define MyAppEmail     "Ngocbach@gmail.com"
#define MyAppPhone     "0985600078"

[Setup]
AppId={{8D4F6E2A-9B3C-4E11-A7F5-2C8E9B01C4A1}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppContact={#MyAppEmail} - {#MyAppPhone}
DefaultDirName=C:\CAD_AI_CONNECT
DisableDirPage=no
DefaultGroupName={#MyAppName}
OutputDir=Output
OutputBaseFilename=CadAIConnect_MEP_Setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
InfoBeforeFile=README_CAI_DAT.txt
InfoAfterFile=LISP_COMMANDS_INFO.txt

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "cad_autocad"; Description: "Cau hinh cho AutoCAD (Support Path + Trusted Path + Startup LISP + MCP)"; GroupDescription: "Chon phan mem CAD:"; Flags: checkedonce
Name: "cad_zwcad";   Description: "Cau hinh cho ZWCAD (Support Path + Startup LISP + MCP)";   GroupDescription: "Chon phan mem CAD:"; Flags: checkedonce
Name: "ai_claude";   Description: "Tu dong ket noi Claude Desktop (claude_desktop_config.json)"; GroupDescription: "Chon ung dung AI:"; Flags: checkedonce
Name: "ai_gemini";      Description: "Tu dong ket noi Gemini CLI (~/.gemini/settings.json)";                GroupDescription: "Chon ung dung AI:"; Flags: checkedonce
Name: "ai_antigravity"; Description: "Tu dong ket noi Antigravity (mcp_config.json + 4 Custom Agents)"; GroupDescription: "Chon ung dung AI:"; Flags: checkedonce
Name: "ai_cursor";   Description: "Tu dong ket noi Cursor (~/.cursor/mcp.json)";                 GroupDescription: "Chon ung dung AI:"; Flags: unchecked

[Dirs]
Name: "{app}\skills"
Name: "{app}\LISP_STUDIO"

[Files]
Source: "SOURCE\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Mo thu muc Cad AI Connect"; Filename: "{app}"
Name: "{group}\Mo thu muc AutoLISP Studio (LISP_STUDIO)"; Filename: "{app}\LISP_STUDIO"
Name: "{group}\Mo thu muc Skills (skills)"; Filename: "{app}\skills"
Name: "{group}\Chinh dinh muc gia do (mep_norms.json)"; Filename: "notepad.exe"; Parameters: """{app}\mep_norms.json"""
Name: "{group}\Go cai dat Cad AI Connect"; Filename: "{uninstallexe}"

[Code]
function GetCadList(Param: String): String;
var
  S: String;
begin
  S := '';
  if WizardIsTaskSelected('cad_autocad') then S := 'autocad';
  if WizardIsTaskSelected('cad_zwcad') then
  begin
    if S <> '' then S := S + ',';
    S := S + 'zwcad';
  end;
  if S = '' then S := 'autocad';
  Result := S;
end;

function GetClientList(Param: String): String;
var
  S: String;
begin
  S := '';
  if WizardIsTaskSelected('ai_claude') then S := 'claude';
  if WizardIsTaskSelected('ai_gemini') then
  begin
    if S <> '' then S := S + ',';
    S := S + 'gemini';
  end;
  if WizardIsTaskSelected('ai_antigravity') then
  begin
    if S <> '' then S := S + ',';
    S := S + 'antigravity';
  end;
  if WizardIsTaskSelected('ai_cursor') then
  begin
    if S <> '' then S := S + ',';
    S := S + 'cursor';
  end;
  if S = '' then S := 'claude';
  Result := S;
end;

[Run]
Filename: "{app}\run_post_install.bat"; Parameters: """{app}"" ""{code:GetCadList}"" ""{code:GetClientList}"""; Description: "Chay thiet lap tu dong (Python .venv + CAD Registry + 89 MCP Tools + AutoLISP Studio + Skills + 4 Agents)"; StatusMsg: "Dang cai dat thu vien Python va cau hinh AutoCAD/ZWCAD + AI Client..."; Flags: waituntilterminated

[UninstallRun]
Filename: "{app}\.venv\Scripts\python.exe"; Parameters: """{app}\uninstall_cadai.py"" --install-dir ""{app}"""; Flags: runhidden waituntilterminated; RunOnceId: "CadAIUninstall"

[UninstallDelete]
Type: filesandordirs; Name: "{app}\.venv"
Type: filesandordirs; Name: "{app}\__pycache__"
Type: files; Name: "{app}\_cadai_studio_runner_*.lsp"
Type: files; Name: "{app}\_cadai_tmp_*.lsp"
