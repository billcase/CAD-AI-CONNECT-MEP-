"""
cau_hinh_cadai.py - Nối nhanh cấu hình MCP Cad AI Connect vào Claude Desktop & Antigravity
Hỗ trợ tự động tìm:
  - Claude Desktop bản Microsoft Store (%LOCALAPPDATA%\Packages\Claude_*)
  - Claude Desktop bản cài thường (%APPDATA%\Claude)
  - Antigravity (%USERPROFILE%\.gemini\config\mcp_config.json & antigravity\mcp_config.json)
Đặt file này cùng thư mục với cadai_mcp_server.py rồi chạy.
"""
from __future__ import annotations

import glob
import json
import os
import shutil
import sys
import time
from pathlib import Path

OLD_SERVERS = ("cad-mcp", "cad-ai-bridge", "cadai")


def find_python_exe(base_dir: Path) -> str:
    venv_py = base_dir / ".venv" / "Scripts" / "python.exe"
    if venv_py.exists():
        return str(venv_py)
    return sys.executable


def find_all_targets() -> list[tuple[str, Path]]:
    targets: list[tuple[str, Path]] = []
    home = Path.home()
    local = os.environ.get("LOCALAPPDATA") or str(home / "AppData" / "Local")
    appdata = os.environ.get("APPDATA") or str(home / "AppData" / "Roaming")

    # 1. Claude Desktop bản Microsoft Store
    has_store = False
    for pkg in sorted(glob.glob(os.path.join(local, "Packages", "Claude_*"))):
        if os.path.isdir(pkg):
            has_store = True
            cfg = Path(pkg) / "LocalCache" / "Roaming" / "Claude" / "claude_desktop_config.json"
            targets.append((f"Claude Microsoft Store ({Path(pkg).name})", cfg))

    # 2. Claude Desktop bản cài thường
    normal_dir = Path(appdata) / "Claude"
    if normal_dir.is_dir() or not has_store:
        targets.append(("Claude Ban thuong (EXE)", normal_dir / "claude_desktop_config.json"))

    # 3. Antigravity (duong dan chuan ~/.gemini/config/mcp_config.json + ban cu neu ton tai)
    ag_main = home / ".gemini" / "config" / "mcp_config.json"
    targets.append(("Antigravity", ag_main))
    ag_old = home / ".gemini" / "antigravity" / "mcp_config.json"
    if ag_old.exists():
        targets.append(("Antigravity (legacy)", ag_old))

    return targets


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    server = base_dir / "cadai_mcp_server.py"
    if not server.exists():
        sys.exit(f"[LOI] Khong thay {server}. Hay dat file nay cung thu muc voi cadai_mcp_server.py.")

    python_exe = find_python_exe(base_dir)
    targets = find_all_targets()

    print(f"Python su dung : {python_exe}")
    print(f"MCP Server     : {server}")

    for label, cfg in targets:
        cfg.parent.mkdir(parents=True, exist_ok=True)
        data = {}
        if cfg.exists():
            raw = cfg.read_text(encoding="utf-8-sig")
            if raw.strip():
                try:
                    data = json.loads(raw)
                except ValueError as exc:
                    print(f"[LOI] File {cfg} bi loi cu phap JSON ({exc}) -> bo qua de bao toan file.")
                    continue
            backup = cfg.with_name(f"{cfg.stem}.backup-{time.strftime('%Y%m%d-%H%M%S')}.json")
            shutil.copy2(cfg, backup)
            print(f"[{label}] Sao luu: {backup}")

        servers = data.setdefault("mcpServers", {})
        for name in OLD_SERVERS:
            if servers.pop(name, None) is not None:
                print(f"[{label}] Da go cau hinh cu: {name}")

        servers["autocad"] = {"command": python_exe, "args": [str(server), "--cad", "autocad"]}
        servers["zwcad"] = {"command": python_exe, "args": [str(server), "--cad", "zwcad"]}

        cfg.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"[{label}] Da ghi: {cfg}")
        print(f"[{label}] Cac server hien co: {', '.join(servers.keys())}")

    print("\n[HOAN TAT] Hay:")
    print("  - Claude Desktop: thoat han (ca icon duoi khay he thong) roi mo lai.")
    print("  - Antigravity   : mo Manage MCP Servers -> bam Refresh (hoac khoi dong lai).")


if __name__ == "__main__":
    main()
