"""
install_cadai.py - Trình cài đặt tự động 1-Click cho Cad AI Connect (Windows)
Thực hiện tự động:
  1. Tạo môi trường Python cô lập (.venv) & cài mcp, pywin32, openpyxl
  2. Đăng ký C:\CAD_AI_CONNECT vào Support Path, Trusted Paths và Startup Suite của AutoCAD & ZWCAD
  3. Tự động nối MCP Server (autocad / zwcad) vào Claude Desktop (Microsoft Store & bản thường),
     Antigravity, Gemini CLI và Cursor (có sao lưu .bak trước khi sửa)
  4. Tự động cài 4 Custom Agents (cadai-*.md) cho Antigravity vào .agents\ và ~/.gemini/agents\
"""
from __future__ import annotations

import argparse
import glob
import json
import os
import shutil
import subprocess
import sys
import time
from typing import Dict, List, Optional, Tuple

try:
    import winreg
except ImportError:
    winreg = None


def log(msg: str) -> None:
    print(msg, flush=True)


def run_cmd(cmd: List[str], desc: str) -> bool:
    log(f"  -> {desc}...")
    try:
        res = subprocess.run(cmd, check=False, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True)
        if res.returncode != 0:
            log(f"  [CANH BAO] Lenh tra ve ma {res.returncode}:\n{res.stdout[-800:]}")
            return False
        return True
    except Exception as exc:
        log(f"  [LOI] {desc}: {exc}")
        return False


def setup_venv(install_dir: str, skip_pip: bool = False) -> str:
    """Tạo .venv trong thư mục cài đặt và cài thư viện cần thiết. Trả về đường dẫn python.exe."""
    venv_dir = os.path.join(install_dir, ".venv")
    venv_py = os.path.join(venv_dir, "Scripts", "python.exe") if os.name == "nt" else os.path.join(venv_dir, "bin", "python")

    if not os.path.exists(venv_py):
        ok = run_cmd([sys.executable, "-m", "venv", venv_dir], f"Tao moi truong Python co lap tai {venv_dir}")
        if not ok or not os.path.exists(venv_py):
            log("  [THONG BAO] Khong tao duoc .venv -> dung truc tiep Python he thong.")
            venv_py = sys.executable

    if not skip_pip:
        run_cmd([venv_py, "-m", "pip", "install", "--upgrade", "pip"], "Cap nhat pip")
        pkgs = ["mcp", "openpyxl"]
        if os.name == "nt":
            pkgs.append("pywin32")
        ok = run_cmd([venv_py, "-m", "pip", "install", "--upgrade", *pkgs], f"Cai dat thu vien: {', '.join(pkgs)}")
        if not ok:
            log("  [CANH BAO] pip bao loi, dang kiem tra lai thu vien...")
        mods = "import mcp.server.fastmcp, openpyxl" + (", win32com.client" if os.name == "nt" else "")
        if not run_cmd([venv_py, "-c", mods], "Kiem tra thu vien"):
            log("  [LOI] Thieu thu vien -> DUNG cai dat, chua ghi cau hinh. Kiem tra mang roi chay lai.")
            sys.exit(1)
    return venv_py


def _append_semicolon_path(existing: str, new_path: str) -> Optional[str]:
    parts = [p.strip() for p in existing.split(";") if p.strip()]
    norm_new = os.path.normcase(os.path.normpath(new_path))
    for p in parts:
        if os.path.normcase(os.path.normpath(p)) == norm_new:
            return None
    parts.append(new_path)
    return ";".join(parts)


def _register_startup_suite(profile_key, startup_lsp: str) -> bool:
    """Đăng ký cadai_startup.lsp vào Dialogs\\Appload\\Startup của profile CAD."""
    if winreg is None:
        return False
    try:
        sk = winreg.CreateKey(profile_key, r"Dialogs\Appload\Startup")
    except OSError:
        return False
    try:
        try:
            num_str, _ = winreg.QueryValueEx(sk, "NumStartup")
            num = int(num_str)
        except OSError:
            num = 0
        norm_target = os.path.normcase(os.path.normpath(startup_lsp))
        for i in range(1, num + 1):
            try:
                val, _ = winreg.QueryValueEx(sk, f"{i}Startup")
                if os.path.normcase(os.path.normpath(str(val))) == norm_target:
                    return False
            except OSError:
                pass
        new_idx = num + 1
        winreg.SetValueEx(sk, f"{new_idx}Startup", 0, winreg.REG_SZ, startup_lsp)
        winreg.SetValueEx(sk, "NumStartup", 0, winreg.REG_SZ, str(new_idx))
        return True
    finally:
        winreg.CloseKey(sk)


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


def configure_autocad(install_dir: str) -> int:
    """Thêm Support Path, Trusted Paths và Startup Suite cho tất cả bản AutoCAD tìm thấy."""
    if winreg is None:
        return 0
    count = 0
    startup_lsp = os.path.join(install_dir, "cadai_startup.lsp")
    trusted_entry = os.path.join(install_dir, "...")
    base_path = r"Software\Autodesk\AutoCAD"
    try:
        root = winreg.OpenKey(winreg.HKEY_CURRENT_USER, base_path)
    except OSError:
        log("  - Khong tim thay AutoCAD trong Registry (bo qua).")
        return 0

    try:
        for rel in _enum_subkeys(root):
            try:
                rel_k = winreg.OpenKey(root, rel)
            except OSError:
                continue
            for prod in _enum_subkeys(rel_k):
                prof_base = f"{base_path}\\{rel}\\{prod}\\Profiles"
                try:
                    profs_k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, prof_base)
                except OSError:
                    continue
                for prof in _enum_subkeys(profs_k):
                    try:
                        p_key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{prof_base}\\{prof}", 0, winreg.KEY_ALL_ACCESS)
                    except OSError:
                        continue
                    try:
                        try:
                            gen_k = winreg.OpenKey(p_key, "General", 0, winreg.KEY_ALL_ACCESS)
                            cur_acad, rtype = winreg.QueryValueEx(gen_k, "ACAD")
                            upd = _append_semicolon_path(str(cur_acad), install_dir)
                            if upd is not None:
                                winreg.SetValueEx(gen_k, "ACAD", 0, rtype, upd)
                            winreg.CloseKey(gen_k)
                        except OSError:
                            pass
                        try:
                            var_k = winreg.CreateKey(p_key, "Variables")
                            try:
                                cur_tp, rtype = winreg.QueryValueEx(var_k, "TRUSTEDPATHS")
                            except OSError:
                                cur_tp, rtype = "", winreg.REG_SZ
                            upd_tp = _append_semicolon_path(str(cur_tp), trusted_entry)
                            if upd_tp is not None:
                                winreg.SetValueEx(var_k, "TRUSTEDPATHS", 0, rtype, upd_tp)
                            winreg.CloseKey(var_k)
                        except OSError:
                            pass
                        _register_startup_suite(p_key, startup_lsp)
                        count += 1
                    finally:
                        winreg.CloseKey(p_key)
                winreg.CloseKey(profs_k)
            winreg.CloseKey(rel_k)
    finally:
        winreg.CloseKey(root)
    log(f"  [OK] Da cau hinh {count} profile AutoCAD (Support Path + Trusted Path + Startup LISP).")
    return count


def configure_zwcad(install_dir: str) -> int:
    """Thêm Support Path và Startup Suite cho tất cả bản ZWCAD tìm thấy."""
    if winreg is None:
        return 0
    count = 0
    startup_lsp = os.path.join(install_dir, "cadai_startup.lsp")
    base_path = r"Software\ZWSOFT\ZWCAD"
    try:
        root = winreg.OpenKey(winreg.HKEY_CURRENT_USER, base_path)
    except OSError:
        log("  - Khong tim thay ZWCAD trong Registry (bo qua).")
        return 0

    def walk_profiles(cur_path: str, depth: int = 0):
        nonlocal count
        if depth > 4:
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
                                for sub_name in ("Config", "General"):
                                    try:
                                        ck = winreg.OpenKey(p_key, sub_name, 0, winreg.KEY_ALL_ACCESS)
                                        for val_name in ("ACAD", "ZWCAD", "SupportPath"):
                                            try:
                                                cur_val, rtype = winreg.QueryValueEx(ck, val_name)
                                                upd = _append_semicolon_path(str(cur_val), install_dir)
                                                if upd is not None:
                                                    winreg.SetValueEx(ck, val_name, 0, rtype, upd)
                                            except OSError:
                                                pass
                                        winreg.CloseKey(ck)
                                    except OSError:
                                        pass
                                _register_startup_suite(p_key, startup_lsp)
                                count += 1
                            finally:
                                winreg.CloseKey(p_key)
                        except OSError:
                            pass
                    winreg.CloseKey(pk)
                except OSError:
                    pass
            else:
                for s in subs:
                    walk_profiles(f"{cur_path}\\{s}", depth + 1)
        finally:
            winreg.CloseKey(k)

    winreg.CloseKey(root)
    walk_profiles(base_path)
    log(f"  [OK] Da cau hinh {count} profile ZWCAD (Support Path + Startup LISP).")
    return count


def find_claude_config_targets(
    appdata: str,
    localappdata: str,
) -> List[Tuple[str, str]]:
    """
    Tìm toàn bộ vị trí cấu hình Claude Desktop trên Windows:
      - Bản Microsoft Store (MSIX): %LOCALAPPDATA%\\Packages\\Claude_*\\LocalCache\\Roaming\\Claude\\claude_desktop_config.json
      - Bản cài thường (EXE):       %APPDATA%\\Claude\\claude_desktop_config.json
    Nếu máy chỉ cài bản Microsoft Store, sẽ ghi thẳng vào thư mục Store (không tạo rác ở %APPDATA%\\Claude).
    Nếu cài cả hai, cập nhật đồng bộ cả hai. Nếu chưa thấy bản nào, tạo mặc định ở %APPDATA%\\Claude.
    """
    targets: List[Tuple[str, str]] = []

    store_pkgs = [
        p for p in sorted(glob.glob(os.path.join(localappdata, "Packages", "Claude_*")))
        if os.path.isdir(p)
    ]
    for pkg in store_pkgs:
        store_cfg = os.path.join(pkg, "LocalCache", "Roaming", "Claude", "claude_desktop_config.json")
        targets.append(("Microsoft Store", store_cfg))

    classic_dir = os.path.join(appdata, "Claude")
    classic_cfg = os.path.join(classic_dir, "claude_desktop_config.json")
    if os.path.isdir(classic_dir) or not targets:
        targets.append(("Ban thuong (EXE)", classic_cfg))

    return targets


def merge_mcp_json(
    config_path: str,
    python_exe: str,
    server_script: str,
    cads: List[str],
    label: str = "",
) -> bool:
    """Gộp an toàn cấu hình MCP autocad/zwcad vào file JSON client (có backup .bak)."""
    os.makedirs(os.path.dirname(config_path), exist_ok=True)
    data: Dict = {}
    if os.path.exists(config_path):
        shutil.copy2(config_path, f"{config_path}.{time.strftime('%Y%m%d_%H%M%S')}.bak")
        try:
            with open(config_path, "r", encoding="utf-8-sig") as f:
                text = f.read()
            data = json.loads(text) if text.strip() else {}
            if not isinstance(data, dict):
                raise ValueError("noi dung khong phai object JSON")
        except (OSError, ValueError) as exc:
            log(f"  [LOI] Khong doc duoc {config_path}: {exc}")
            log("        File duoc GIU NGUYEN. Hay sua loi cu phap roi chay lai.")
            return False

    if not isinstance(data.get("mcpServers"), dict):
        data["mcpServers"] = {}

    py_norm = os.path.normpath(python_exe)
    srv_norm = os.path.normpath(server_script)

    for cad in cads:
        cad_l = cad.strip().lower()
        if cad_l in ("autocad", "zwcad"):
            data["mcpServers"][cad_l] = {
                "command": py_norm,
                "args": [srv_norm, "--cad", cad_l],
            }

    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    tag = f" [{label}]" if label else ""
    log(f"  [OK]{tag} Da ghi cau hinh MCP ({', '.join(cads)}) vao: {config_path}")
    return True


def configure_ai_clients(
    install_dir: str,
    python_exe: str,
    cads: List[str],
    clients: List[str],
    home_override: Optional[str] = None,
    appdata_override: Optional[str] = None,
    localappdata_override: Optional[str] = None,
) -> None:
    server_script = os.path.join(install_dir, "cadai_mcp_server.py")
    home = home_override or os.path.expanduser("~")
    appdata = appdata_override or (
        os.path.join(home, "AppData", "Roaming") if home_override else (os.environ.get("APPDATA") or os.path.join(home, "AppData", "Roaming"))
    )
    localappdata = localappdata_override or (
        os.path.join(home, "AppData", "Local") if home_override else (os.environ.get("LOCALAPPDATA") or os.path.join(home, "AppData", "Local"))
    )

    if "claude" in clients:
        for edition, cfg_path in find_claude_config_targets(appdata, localappdata):
            merge_mcp_json(cfg_path, python_exe, server_script, cads, label=f"Claude {edition}")

    if "gemini" in clients:
        gemini_cfg = os.path.join(home, ".gemini", "settings.json")
        merge_mcp_json(gemini_cfg, python_exe, server_script, cads, label="Gemini CLI")

    if "antigravity" in clients:
        # Ban Antigravity moi doc ~/.gemini/config/mcp_config.json; neu co file cu thi dong bo ca hai
        ag_main = os.path.join(home, ".gemini", "config", "mcp_config.json")
        merge_mcp_json(ag_main, python_exe, server_script, cads, label="Antigravity")
        ag_legacy = os.path.join(home, ".gemini", "antigravity", "mcp_config.json")
        if os.path.exists(ag_legacy):
            merge_mcp_json(ag_legacy, python_exe, server_script, cads, label="Antigravity (legacy)")

    if "cursor" in clients:
        cursor_cfg = os.path.join(home, ".cursor", "mcp.json")
        merge_mcp_json(cursor_cfg, python_exe, server_script, cads, label="Cursor")



ANTIGRAVITY_AGENT_FILES = [
    "cadai-orchestrator.md",
    "cadai-boq-qs.md",
    "cadai-mep-drafter.md",
    "cadai-qa-auditor.md",
]


def install_antigravity_agents(
    install_dir: str,
    home_override: Optional[str] = None,
) -> int:
    """Sao chép 4 file Custom Agent cadai-*.md vào <install_dir>\.agents và ~/.gemini/agents."""
    src_dir = os.path.join(install_dir, "agents")
    if not os.path.isdir(src_dir):
        src_dir = install_dir

    available = [fn for fn in ANTIGRAVITY_AGENT_FILES if os.path.exists(os.path.join(src_dir, fn))]
    if not available:
        log(f"  [CANH BAO] Khong tim thay file agent cadai-*.md trong {src_dir} (bo qua).")
        return 0

    if len(available) < len(ANTIGRAVITY_AGENT_FILES):
        missing = [fn for fn in ANTIGRAVITY_AGENT_FILES if fn not in available]
        log(f"  [CANH BAO] Thieu mot so file agent: {', '.join(missing)}")

    home = home_override or os.path.expanduser("~")
    targets = [
        os.path.join(install_dir, ".agents"),
        os.path.join(home, ".gemini", "agents"),
    ]
    for dst in targets:
        os.makedirs(dst, exist_ok=True)
        for fn in available:
            shutil.copy2(os.path.join(src_dir, fn), os.path.join(dst, fn))
        log(f"  [OK] Da cai {len(available)} Custom Agents cho Antigravity vao: {dst}")
    return len(available)


def main() -> None:
    parser = argparse.ArgumentParser(description="Cad AI Connect 1-Click Installer")
    parser.add_argument("--install-dir", default=r"C:\CAD_AI_CONNECT")
    parser.add_argument("--cad", default="autocad,zwcad", help="Danh sach CAD: autocad,zwcad")
    parser.add_argument("--clients", default="claude,gemini,antigravity", help="Danh sach AI client: claude,gemini,antigravity,cursor")
    parser.add_argument("--skip-pip", action="store_true")
    parser.add_argument("--skip-registry", action="store_true")
    parser.add_argument("--skip-agents", action="store_true")
    args = parser.parse_args()

    install_dir = os.path.abspath(args.install_dir)
    cads = [c.strip().lower() for c in args.cad.split(",") if c.strip()]
    clients = [c.strip().lower() for c in args.clients.split(",") if c.strip()]

    log("================================================================")
    log("  CAD AI CONNECT (MEP) - CAI DAT TU DONG")
    log(f"  Thu muc cai dat : {install_dir}")
    log(f"  Phan mem CAD    : {', '.join(cads)}")
    log(f"  AI Clients      : {', '.join(clients)}")
    log("================================================================")

    log("\n[1/4] Thiet lap moi truong Python & thu vien MCP...")
    python_exe = setup_venv(install_dir, skip_pip=args.skip_pip)

    if not args.skip_registry:
        log("\n[2/4] Cau hinh AutoCAD / ZWCAD (Support Path + Trusted Path + Startup LISP)...")
        if "autocad" in cads:
            configure_autocad(install_dir)
        if "zwcad" in cads:
            configure_zwcad(install_dir)
    else:
        log("\n[2/4] Bo qua cau hinh Registry CAD (--skip-registry).")

    log("\n[3/4] Noi tu dong MCP Server vao AI Client...")
    configure_ai_clients(install_dir, python_exe, cads, clients)

    if "antigravity" in clients and not args.skip_agents:
        log("\n[4/4] Cai dat 4 Custom Agents cho Antigravity...")
        install_antigravity_agents(install_dir)
    else:
        log("\n[4/4] Bo qua cai dat Custom Agents cho Antigravity.")

    log("\n================================================================")
    log("  [HOAN TAT] Cad AI Connect da san sang su dung!")
    log("  Buoc tiep theo:")
    log("    1. Khoi dong lai AutoCAD / ZWCAD (neu dang mo).")
    log("    2. Thoat han Claude Desktop / bam Refresh trong Manage MCP Servers cua Antigravity.")
    log("    3. Tren Antigravity: kiem tra Plugins -> Installed -> Custom Agents (4 agent cadai-*).")
    log("    3. Thu lenh: 'Kiem tra trang thai nap LISP va boc khoi luong ban ve nay'")
    log("================================================================")


if __name__ == "__main__":
    main()
