# Them server CadAI (AutoCAD + ZWCAD) vao Antigravity. Chay: python cau_hinh_antigravity.py
import json, shutil, sys, time
from pathlib import Path

base_dir = Path(r"C:\CAD_AI_CONNECT")
server = base_dir / "cadai_mcp_server.py"
if not server.exists():
    base_dir = Path(__file__).resolve().parent
    server = base_dir / "cadai_mcp_server.py"
if not server.exists():
    sys.exit("Khong tim thay cadai_mcp_server.py. Hay chep script nay vao thu muc CadAI.")

venv_py = base_dir / ".venv" / "Scripts" / "python.exe"
python_exe = str(venv_py) if venv_py.exists() else sys.executable

gemini = Path.home() / ".gemini"
files = [gemini / "config" / "mcp_config.json"]
old = gemini / "antigravity" / "mcp_config.json"
if old.exists():
    files.append(old)

# Doc het truoc, file nao loi cu phap thi dung lai, khong ghi de
configs = []
for f in files:
    text = f.read_text(encoding="utf-8-sig").strip() if f.exists() else ""
    try:
        configs.append((f, json.loads(text or "{}")))
    except json.JSONDecodeError as e:
        sys.exit(f"{f} sai JSON o dong {e.lineno}, cot {e.colno}. Chua sua gi.")

for f, data in configs:
    f.parent.mkdir(parents=True, exist_ok=True)
    if f.exists():
        shutil.copy2(f, f.with_name(f"mcp_config.backup-{time.strftime('%Y%m%d-%H%M%S')}.json"))
    servers = data.setdefault("mcpServers", {})
    for cad in ("autocad", "zwcad"):
        servers[cad] = {"command": python_exe, "args": [str(server), "--cad", cad]}
    f.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    print("Da ghi:", f)
    print("Python:", python_exe)
    print("Cac server:", ", ".join(servers))
