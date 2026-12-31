"""
cai_agents_antigravity.py - Sao chép nhanh 4 Custom Agents Cad AI Connect (MEP) vào thư mục Antigravity.
Chạy: python cai_agents_antigravity.py
  - Mặc định chép vào:
      1. C:\CAD_AI_CONNECT\.agents\          (thư mục agents dùng trong workspace Cad AI Connect)
      2. %USERPROFILE%\.gemini\agents\       (thư mục agents dùng chung toàn cục - nếu muốn)
  - Có thể truyền --target "duong\dan\khac" nếu bản Antigravity trên máy bạn lưu Custom Agents ở nơi khác.
"""
from __future__ import annotations

import argparse
import os
import shutil
from pathlib import Path

AGENT_FILES = [
    "cadai-orchestrator.md",
    "cadai-boq-qs.md",
    "cadai-mep-drafter.md",
    "cadai-qa-auditor.md",
]


def main() -> None:
    parser = argparse.ArgumentParser(description="Cai dat 4 Custom Agents Cad AI Connect cho Antigravity")
    parser.add_argument("--workspace", default=r"C:\CAD_AI_CONNECT", help="Thu muc du an Cad AI Connect")
    parser.add_argument("--target", action="append", default=[], help="Thu muc dich tuy chinh (co the truyen nhieu lan)")
    parser.add_argument("--skip-global", action="store_true", help="Khong chep vao ~/.gemini/agents")
    args = parser.parse_args()

    here = Path(__file__).resolve().parent
    src_dir = here / "agents" if (here / "agents").is_dir() else here

    missing = [fn for fn in AGENT_FILES if not (src_dir / fn).exists()]
    if missing:
        raise SystemExit(f"[LOI] Thieu file agent trong {src_dir}: {', '.join(missing)}")

    targets = []
    if args.target:
        targets.extend(Path(t) for t in args.target)
    else:
        targets.append(Path(args.workspace) / ".agents")
        if not args.skip_global:
            targets.append(Path.home() / ".gemini" / "agents")

    for dst in targets:
        dst.mkdir(parents=True, exist_ok=True)
        for fn in AGENT_FILES:
            shutil.copy2(src_dir / fn, dst / fn)
        print(f"[OK] Da chep {len(AGENT_FILES)} agent vao: {dst}")

    print("\nBuoc tiep theo tren Antigravity:")
    print("  1. Mo Plugins -> Installed -> Custom Agents (hoac khoi dong lai Antigravity).")
    print("  2. Neu ban Antigravity tren may chua tu nhan file tu thu muc tren, hay bam dau '+' / Create")
    print("     trong muc Custom Agents va dan noi dung tung file .md tu thu muc agents\\ vao.")


if __name__ == "__main__":
    main()
