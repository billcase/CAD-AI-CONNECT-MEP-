"""
uninstall_cadai.py - Gỡ sạch cấu hình Cad AI Connect khỏi AutoCAD, ZWCAD và AI Client
(Hỗ trợ cả Claude Desktop bản Microsoft Store và bản cài thường).
"""
from __future__ import annotations

import argparse
import glob
import json
import os
from typing import List, Optional

try:
    import winreg
except ImportError:
    winreg = None


def _remove_semicolon_path(existing: str, target_prefix: str) -> Optional[str]:
    parts = [p.strip() for p in existing.split(";") if p.strip()]
    norm_target = os.path.normcase(os.path.normpath(target_prefix))
    kept = []
    changed = False
    for p in parts:
        np = os.path.normcase(os.path.normpath(p))
        if np == norm_target or np.startswith(norm_target + os.sep):
            changed = True
        else:
            kept.append(p)
    return ";".join(kept) if changed else None


def _enum_subkeys(key) -> List[str]:
    out = []
    idx = 0
    while True:
        try:
            out.append(winreg.EnumKey(key, idx))
            idx += 1
        except OSError:
            break
    return out


def _remove_startup_entry(profile_key, target_file: str) -> None:
    if winreg is None:
        return
    try:
        sk = winreg.OpenKey(profile_key, r"Dialogs\Appload\Startup", 0, winreg.KEY_ALL_ACCESS)
    except OSError:
        return
    try:
        try:
            num_str, _ = winreg.QueryValueEx(sk, "NumStartup")
            num = int(num_str)
        except OSError:
            return
        norm_target = os.path.normcase(os.path.normpath(target_file))
        kept = []
        changed = False
        for i in range(1, num + 1):
            try:
                val, _ = winreg.QueryValueEx(sk, f"{i}Startup")
                if os.path.normcase(os.path.normpath(str(val))) == norm_target:
                    changed = True
                else:
                    kept.append(str(val))
            except OSError:
                pass
        if changed:
            for i in range(1, num + 1):
                try:
                    winreg.DeleteValue(sk, f"{i}Startup")
                except OSError:
                    pass
            for idx, val in enumerate(kept, 1):
                winreg.SetValueEx(sk, f"{idx}Startup", 0, winreg.REG_SZ, val)
            winreg.SetValueEx(sk, "NumStartup", 0, winreg.REG_SZ, str(len(kept)))
    finally:
        winreg.CloseKey(sk)


def clean_cad_registry(install_dir: str) -> None:
    if winreg is None:
        return
    startup_lsp = os.path.join(install_dir, "cadai_startup.lsp")

    def walk(cur_path: str, depth: int = 0):
        if depth > 5:
            return
        try:
            k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, cur_path)
        except OSError:
            return
        try:
            subs = _enum_subkeys(k)
            if "Profiles" in subs:
                profs_path = f"{cur_path}\\Profiles"
                try:
                    pk = winreg.OpenKey(winreg.HKEY_CURRENT_USER, profs_path)
                    for prof in _enum_subkeys(pk):
                        try:
                            p_key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{profs_path}\\{prof}", 0, winreg.KEY_ALL_ACCESS)
                            try:
                                for sub_name in ("General", "Config", "Variables"):
                                    try:
                                        ck = winreg.OpenKey(p_key, sub_name, 0, winreg.KEY_ALL_ACCESS)
                                        for val_name in ("ACAD", "ZWCAD", "SupportPath", "TRUSTEDPATHS"):
                                            try:
                                                cur_val, rtype = winreg.QueryValueEx(ck, val_name)
                                                upd = _remove_semicolon_path(str(cur_val), install_dir)
                                                if upd is not None:
                                                    winreg.SetValueEx(ck, val_name, 0, rtype, upd)
                                            except OSError:
                                                pass
                                        winreg.CloseKey(ck)
                                    except OSError:
                                        pass
                                _remove_startup_entry(p_key, startup_lsp)
                            finally:
                                winreg.CloseKey(p_key)
                        except OSError:
                            pass
                    winreg.CloseKey(pk)
                except OSError:
                    pass
            else:
                for s in subs:
                    walk(f"{cur_path}\\{s}", depth + 1)
        finally:
            winreg.CloseKey(k)

    walk(r"Software\Autodesk\AutoCAD")
    walk(r"Software\ZWSOFT\ZWCAD")
    print("  [OK] Da go Support Path, Trusted Paths va Startup Suite khoi AutoCAD/ZWCAD.")


def clean_mcp_json(config_path: str) -> None:
    if not os.path.exists(config_path):
        return
    try:
        with open(config_path, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
    except Exception:
        return
    servers = data.get("mcpServers")
    if not isinstance(servers, dict):
        return
    changed = False
    for key in list(servers.keys()):
        entry = servers[key]
        args = entry.get("args", []) if isinstance(entry, dict) else []
        if any("cadai_mcp_server.py" in str(a) for a in args):
            del servers[key]
            changed = True
    if changed:
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print(f"  [OK] Da go cau hinh Cad AI Connect khoi: {config_path}")



ANTIGRAVITY_AGENT_FILES = [
    "cadai-orchestrator.md",
    "cadai-boq-qs.md",
    "cadai-mep-drafter.md",
    "cadai-qa-auditor.md",
]


def clean_antigravity_agents(
    install_dir: str,
    home_override: Optional[str] = None,
) -> None:
    """Chỉ gỡ đúng 4 file agent cadai-*.md, giữ nguyên các agent khác của người dùng."""
    home = home_override or os.path.expanduser("~")
    targets = [
        os.path.join(install_dir, ".agents"),
        os.path.join(home, ".gemini", "agents"),
    ]
    for dst in targets:
        if not os.path.isdir(dst):
            continue
        removed = 0
        for fn in ANTIGRAVITY_AGENT_FILES:
            fp = os.path.join(dst, fn)
            if os.path.exists(fp):
                try:
                    os.remove(fp)
                    removed += 1
                except OSError:
                    pass
        if removed:
            print(f"  [OK] Da go {removed} Custom Agents Cad AI Connect khoi: {dst}")
        # Chi xoa thu muc .agents trong thu muc cai dat neu da trong
        if os.path.normcase(dst) == os.path.normcase(os.path.join(install_dir, ".agents")):
            try:
                if not os.listdir(dst):
                    os.rmdir(dst)
            except OSError:
                pass


def main() -> None:
    parser = argparse.ArgumentParser(description="Cad AI Connect Uninstaller")
    parser.add_argument("--install-dir", default=r"C:\CAD_AI_CONNECT")
    parser.add_argument("--skip-registry", action="store_true")
    args = parser.parse_args()

    install_dir = os.path.abspath(args.install_dir)
    if not args.skip_registry:
        clean_cad_registry(install_dir)

    home = os.path.expanduser("~")
    appdata = os.environ.get("APPDATA") or os.path.join(home, "AppData", "Roaming")
    local = os.environ.get("LOCALAPPDATA") or os.path.join(home, "AppData", "Local")
    store_cfgs = [
        os.path.join(pkg, "LocalCache", "Roaming", "Claude", "claude_desktop_config.json")
        for pkg in sorted(glob.glob(os.path.join(local, "Packages", "Claude_*")))
        if os.path.isdir(pkg)
    ]
    for cfg in store_cfgs + [
        os.path.join(appdata, "Claude", "claude_desktop_config.json"),
        os.path.join(home, ".gemini", "settings.json"),
        os.path.join(home, ".gemini", "config", "mcp_config.json"),
        os.path.join(home, ".gemini", "antigravity", "mcp_config.json"),
        os.path.join(home, ".cursor", "mcp.json"),
    ]:
        clean_mcp_json(cfg)
    clean_antigravity_agents(install_dir)
    print("  [HOAN TAT] Da go bo cau hinh Cad AI Connect.")


if __name__ == "__main__":
    main()
