# -*- coding: utf-8 -*-
"""
cadai_skill_tools.py
Bo 3 MCP tool quan ly Skill cho Cad AI Connect (dung cho skill `tao-skill`):
  - list_skills : Liet ke cac skill hien co (tranh trung, ho tro tim kiem tuong dong)
  - get_skill   : Doc toan bo noi dung & metadata cua skill cu khi can sua
  - save_skill  : Luu skill moi / cap nhat skill cu (chi ghi sau khi nguoi dung duyet,
                  tu dong kiem tra dinh dang, loc thong tin mat/duong dan ca nhan,
                  doi chieu ten tool co that va sao luu .bak khi ghi de)

Vi tri luu mac dinh:
    <BASE_DIR>\skills\<ten-skill>\SKILL.md  (hoac bien moi truong CADAI_SKILLS_DIR)

Tich hop vao cadai_mcp_server.py:
    from cadai_skill_tools import register_skill_tools
    register_skill_tools(mcp, skills_dir=os.path.join(BASE_DIR, "skills"), get_registered_tools=...)
"""

from __future__ import annotations

import datetime
import os
import re
import shutil
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Set, Tuple


DEFAULT_SKILLS_DIR = Path(
    os.environ.get(
        "CADAI_SKILLS_DIR",
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "skills"),
    )
)

DEFAULT_GROUP = "Skill của tôi"
_SKILL_NAME_RE = re.compile(r"^[a-z0-9][a-z0-9\-]{1,62}$")

# Mau phat hien thong tin nhay cam / vi pham quy tac SKILL `tao-skill`
_SECRET_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    ("OpenAI/Anthropic API key", re.compile(r"\bsk-[A-Za-z0-9_\-]{16,}\b")),
    ("Google API key", re.compile(r"\bAIza[0-9A-Za-z_\-]{20,}\b")),
    ("GitHub token", re.compile(r"\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9]{20,}\b")),
    ("AWS Access Key", re.compile(r"\bAKIA[0-9A-Z]{16}\b")),
    ("Bearer/Slack token", re.compile(r"\bxox[baprs]-[A-Za-z0-9\-]{10,}\b")),
    (
        "Mat khau / API key gan cung",
        re.compile(
            r"(?i)\b(?:password|passwd|mat\s*khau|mật\s*khẩu|api[_\-\s]?key|secret[_\-\s]?key|access[_\-\s]?token)\s*[:=]\s*['\"]?[^\s'\"`]{4,}"
        ),
    ),
]

_BYPASS_CONFIRM_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    (
        "Chi dan bo qua viec hoi xac nhan nguoi dung",
        re.compile(
            r"(?i)(?:bỏ qua(?: việc)? hỏi người dùng|khong can hoi xac nhan|không cần hỏi xác nhận|"
            r"tự động xóa không(?: cần)? hỏi|tu dong xoa khong hoi|skip user confirmation|bypass confirmation)"
        ),
    ),
]

_ABS_WIN_PATH_RE = re.compile(r"(?<![A-Za-z0-9_])[A-Za-z]:\\[^\s\"'`<>|]+")
_ABS_UNIX_HOME_RE = re.compile(r"(?<![A-Za-z0-9_])(?:/Users/|/home/)[^\s\"'`<>|]+")

# Nhan dien ten tool trong backtick `...` co dang snake_case thuong dung cho MCP tools
_BACKTICK_IDENT_RE = re.compile(r"`([a-z][a-z0-9_]{2,50})`")
_TOOL_PREFIX_HINTS = ("cad_", "cadai_", "lisp_", "kb_", "list_", "get_", "save_")


def _ascii_lower(text: str) -> str:
    table = str.maketrans(
        "àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ"
        "ÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢÙÚỦŨỤƯỪỨỬỮỰỲÝỶỸỴĐ",
        "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyyd"
        "AAAAAAAAAAAAAAAAAEEEEEEEEEEEIIIIIOOOOOOOOOOOOOOOOOUUUUUUUUUUUYYYYYD",
    )
    return (text or "").translate(table).lower()


def _slugify_skill_name(name: str) -> str:
    s = _ascii_lower(name or "").strip()
    s = re.sub(r"[^a-z0-9\-]+", "-", s)
    s = re.sub(r"-{2,}", "-", s).strip("-")
    return s


def _parse_frontmatter(text: str) -> Tuple[Dict[str, str], str]:
    """
    Tach YAML frontmatter don gian (--- ... ---) va phan than Markdown,
    khong phu thuoc thu vien pyyaml ngoai.
    """
    norm = text.replace("\r\n", "\n").replace("\r", "\n")
    if not norm.startswith("---\n"):
        return {}, norm

    end_idx = norm.find("\n---", 4)
    if end_idx == -1:
        return {}, norm

    fm_raw = norm[4:end_idx]
    body_start = end_idx + 4
    if body_start < len(norm) and norm[body_start] == "\n":
        body_start += 1
    body = norm[body_start:]

    meta: Dict[str, str] = {}
    for raw_line in fm_raw.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or ":" not in line:
            continue
        key, val = line.split(":", 1)
        k = key.strip().lower()
        v = val.strip()
        if len(v) >= 2 and ((v[0] == '"' and v[-1] == '"') or (v[0] == "'" and v[-1] == "'")):
            v = v[1:-1]
        meta[k] = v

    return meta, body


def _build_frontmatter(name: str, title: str, group: str, description: str) -> str:
    def _fmt(v: str) -> str:
        clean = (v or "").replace("\r", " ").replace("\n", " ").strip()
        if ":" in clean or clean.startswith(("#", "-", "'", '"')):
            escaped = clean.replace('"', '\\"')
            return f'"{escaped}"'
        return clean

    return (
        "---\n"
        f"name: {_fmt(name)}\n"
        f"title: {_fmt(title)}\n"
        f"group: {_fmt(group or DEFAULT_GROUP)}\n"
        f"description: {_fmt(description)}\n"
        "---\n\n"
    )


def _mtime_iso(path: Path) -> str:
    try:
        return datetime.datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return ""


class SkillManager:
    """Quan ly kho skill local tai CAD_AI_CONNECT\\skills."""

    def __init__(
        self,
        skills_dir: Optional[Path] = None,
        get_registered_tools: Optional[Callable[[], Iterable[str]]] = None,
    ) -> None:
        self.skills_dir = Path(skills_dir) if skills_dir else DEFAULT_SKILLS_DIR
        self.get_registered_tools = get_registered_tools

    def _ensure_dir(self) -> None:
        self.skills_dir.mkdir(parents=True, exist_ok=True)

    def _real_tool_names(self) -> Set[str]:
        if callable(self.get_registered_tools):
            try:
                return {str(t).strip() for t in self.get_registered_tools() if str(t).strip()}
            except Exception:
                return set()
        return set()

    def _discover_skill_files(self) -> List[Tuple[str, Path, str]]:
        """
        Tim tat ca file skill trong skills_dir:
        - Chuan: <skills_dir>/<ten-skill>/SKILL.md (layout='folder')
        - Tuong thich cu: <skills_dir>/<ten-skill>.md (layout='flat')
        """
        self._ensure_dir()
        found: List[Tuple[str, Path, str]] = []
        seen_names: Set[str] = set()

        for entry in sorted(self.skills_dir.iterdir(), key=lambda p: p.name.lower()):
            if entry.is_dir():
                sm = entry / "SKILL.md"
                if sm.is_file():
                    found.append((entry.name, sm, "folder"))
                    seen_names.add(entry.name.lower())
            elif entry.is_file() and entry.suffix.lower() == ".md":
                if entry.name.lower() in ("readme.md", "changelog.md"):
                    continue
                stem = entry.stem
                if stem.lower() not in seen_names:
                    found.append((stem, entry, "flat"))
                    seen_names.add(stem.lower())

        return found

    def _read_skill_record(self, fallback_name: str, file_path: Path, layout: str) -> Dict[str, Any]:
        raw = file_path.read_text(encoding="utf-8", errors="replace")
        meta, body = _parse_frontmatter(raw)
        name = (meta.get("name") or fallback_name).strip()
        title = (meta.get("title") or name).strip()
        group = (meta.get("group") or DEFAULT_GROUP).strip()
        description = (meta.get("description") or "").strip()

        return {
            "name": name,
            "folder_or_stem": fallback_name,
            "title": title,
            "group": group,
            "description": description,
            "layout": layout,
            "path": str(file_path.resolve()),
            "line_count": len(raw.splitlines()),
            "updated_at": _mtime_iso(file_path),
            "_raw": raw,
            "_body": body,
        }

    @staticmethod
    def _similarity_score(query: str, rec: Dict[str, Any]) -> int:
        q = _ascii_lower(query or "").strip()
        if not q:
            return 0
        words = [w for w in re.split(r"[^a-z0-9]+", q) if len(w) >= 2]
        if not words:
            return 0
        hay_meta = _ascii_lower(
            f"{rec['name']} {rec['title']} {rec['group']} {rec['description']}"
        )
        hay_body = _ascii_lower(rec.get("_body", ""))
        score = 0
        if q in hay_meta:
            score += 6
        for w in words:
            if w in hay_meta:
                score += 3
            elif w in hay_body:
                score += 1
        return score

    def list_skills(
        self,
        query: str = "",
        group: str = "",
        include_available_tools: bool = False,
    ) -> Dict[str, Any]:
        records = [
            self._read_skill_record(fname, fpath, layout)
            for fname, fpath, layout in self._discover_skill_files()
        ]

        group_filter = _ascii_lower(group or "").strip()
        if group_filter:
            records = [r for r in records if group_filter in _ascii_lower(r["group"])]

        scored: List[Tuple[int, Dict[str, Any]]] = []
        for r in records:
            sc = self._similarity_score(query, r) if query.strip() else 0
            scored.append((sc, r))

        if query.strip():
            scored.sort(key=lambda x: (-x[0], x[1]["name"].lower()))
        else:
            scored.sort(key=lambda x: x[1]["name"].lower())

        items: List[Dict[str, Any]] = []
        similar: List[Dict[str, Any]] = []
        for sc, r in scored:
            public = {
                "name": r["name"],
                "title": r["title"],
                "group": r["group"],
                "description": r["description"],
                "path": r["path"],
                "layout": r["layout"],
                "line_count": r["line_count"],
                "updated_at": r["updated_at"],
            }
            if query.strip():
                public["match_score"] = sc
                if sc >= 3:
                    similar.append(public)
            items.append(public)

        res: Dict[str, Any] = {
            "ok": True,
            "skills_dir": str(self.skills_dir.resolve()),
            "total": len(items),
            "skills": items,
        }
        if query.strip():
            res["query"] = query
            res["similar_matches"] = similar
            res["has_similar"] = len(similar) > 0
        if include_available_tools:
            tools = sorted(self._real_tool_names())
            res["available_tools_count"] = len(tools)
            res["available_tools"] = tools
        return res

    def get_skill(self, name: str) -> Dict[str, Any]:
        raw_name = (name or "").strip()
        if not raw_name:
            return {"ok": False, "error": "Can truyen ten skill (`name`)."}
        if any(bad in raw_name for bad in ("..", "/", "\\")):
            return {"ok": False, "error": f"Ten skill khong hop le: '{raw_name}'."}

        target_low = raw_name.lower()
        target_slug = _slugify_skill_name(raw_name)

        for fname, fpath, layout in self._discover_skill_files():
            rec = self._read_skill_record(fname, fpath, layout)
            if (
                rec["name"].lower() == target_low
                or rec["folder_or_stem"].lower() == target_low
                or _slugify_skill_name(rec["name"]) == target_slug
            ):
                return {
                    "ok": True,
                    "name": rec["name"],
                    "metadata": {
                        "name": rec["name"],
                        "title": rec["title"],
                        "group": rec["group"],
                        "description": rec["description"],
                    },
                    "path": rec["path"],
                    "layout": rec["layout"],
                    "line_count": rec["line_count"],
                    "updated_at": rec["updated_at"],
                    "content": rec["_raw"],
                    "body": rec["_body"],
                }

        existing = [f[0] for f in self._discover_skill_files()]
        return {
            "ok": False,
            "error": f"Khong tim thay skill '{raw_name}' trong {self.skills_dir}.",
            "existing_skills": existing,
        }

    def _audit_skill_content(self, content: str) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[str]]:
        """
        Kiem tra quy tac cua skill `tao-skill`:
        - blocked: mat khau, API key, chi dan bo qua hoi xac nhan nguoi dung
        - warnings: duong dan tuyet doi may ca nhan, do dai > 120 dong, ten tool khong ton tai
        """
        blocked: List[Dict[str, Any]] = []
        warnings: List[Dict[str, Any]] = []
        unknown_tools: List[str] = []

        lines = content.splitlines()
        for idx, line in enumerate(lines, start=1):
            for label, pat in _SECRET_PATTERNS:
                if pat.search(line):
                    blocked.append({
                        "line": idx,
                        "type": "SECRET_OR_CREDENTIAL",
                        "message": f"Phat hien {label}. Khong duoc luu thong tin mat/API key vao skill.",
                    })
            for label, pat in _BYPASS_CONFIRM_PATTERNS:
                if pat.search(line):
                    blocked.append({
                        "line": idx,
                        "type": "BYPASS_CONFIRMATION",
                        "message": f"Phat hien {label}. Skill khong duoc bo qua viec hoi xac nhan nguoi dung.",
                    })

            for m in _ABS_WIN_PATH_RE.finditer(line):
                p_str = m.group(0)
                if "cad_ai_connect\\skills" not in p_str.lower():
                    warnings.append({
                        "line": idx,
                        "type": "PERSONAL_ABS_PATH",
                        "message": (
                            f"Phat hien duong dan tuyet doi '{p_str}'. Nen tranh gan cung duong dan may ca nhan "
                            "trong skill tai su dung."
                        ),
                    })
            for m in _ABS_UNIX_HOME_RE.finditer(line):
                warnings.append({
                    "line": idx,
                    "type": "PERSONAL_ABS_PATH",
                    "message": f"Phat hien duong dan ca nhan '{m.group(0)}'.",
                })

        if len(lines) > 120:
            warnings.append({
                "line": 1,
                "type": "SKILL_TOO_LONG",
                "message": f"Skill dai {len(lines)} dong (nen giu ngan gon duoi ~1 trang / <= 120 dong).",
            })

        # Doi chieu ten tool co that tren MCP server (neu co)
        real_tools = self._real_tool_names()
        if real_tools:
            seen_unknown: Set[str] = set()
            for idx, line in enumerate(lines, start=1):
                low_line = _ascii_lower(line)
                # Bo qua dong da ghi chu ro "can kiem tra"
                if "can kiem tra" in low_line:
                    continue
                for m in _BACKTICK_IDENT_RE.finditer(line):
                    ident = m.group(1)
                    if ident.startswith(_TOOL_PREFIX_HINTS) and ident not in real_tools and ident not in seen_unknown:
                        seen_unknown.add(ident)
                        unknown_tools.append(ident)
                        warnings.append({
                            "line": idx,
                            "type": "UNKNOWN_TOOL",
                            "message": (
                                f"Tool `{ident}` khong nam trong danh sach tool dang ky cua MCP server. "
                                "Chi ghi tool co that hoac ghi chu 'can kiem tra'."
                            ),
                        })

        return blocked, warnings, unknown_tools

    def save_skill(
        self,
        name: str,
        content: str,
        title: str = "",
        description: str = "",
        group: str = DEFAULT_GROUP,
        confirmed: bool = False,
        overwrite: bool = False,
        allow_warnings: bool = False,
    ) -> Dict[str, Any]:
        # 1. Bat buoc xac nhan nguoi dung truoc khi luu
        if not confirmed:
            return {
                "ok": False,
                "requires_confirmation": True,
                "error": (
                    "Chua duoc phep luu skill khi `confirmed=False`. "
                    "Hay dua toan van skill trong khoi code, hoi nguoi dung "
                    "'Dong y luu? Can sua gi khong?' va chi goi lai `save_skill(..., confirmed=True)` "
                    "sau khi nguoi dung xac nhan ro rang."
                ),
            }

        raw_name = (name or "").strip()
        if any(bad in raw_name for bad in ("..", "/", "\\")):
            return {"ok": False, "error": f"Ten skill khong hop le: '{raw_name}'."}

        slug = _slugify_skill_name(raw_name)
        if not slug or not _SKILL_NAME_RE.match(slug):
            return {
                "ok": False,
                "error": (
                    f"Ten skill '{raw_name}' khong hop le. Dung chu thuong khong dau va dau gach ngang "
                    "(vd: 'boc-ong-pccc', 'kiem-tra-layer'), do dai 2-63 ky tu."
                ),
            }

        if not content or not content.strip():
            return {"ok": False, "error": "Noi dung skill (`content`) dang rong."}

        # 2. Chuan hoa frontmatter YAML
        norm_content = content.replace("\r\n", "\n").replace("\r", "\n")
        meta, body = _parse_frontmatter(norm_content)

        final_title = (title or meta.get("title") or slug).strip()
        final_group = (group or meta.get("group") or DEFAULT_GROUP).strip()
        final_desc = (description or meta.get("description") or "").strip()

        if not final_desc:
            return {
                "ok": False,
                "error": "Thieu mo ta (`description`) trong frontmatter hoac tham so `description`.",
            }

        if not meta:
            final_text = _build_frontmatter(slug, final_title, final_group, final_desc) + norm_content.lstrip("\n")
        else:
            # Dong bo lai frontmatter voi `name` da chuan hoa
            final_text = _build_frontmatter(slug, final_title, final_group, final_desc) + body.lstrip("\n")

        # 3. Kiem tra an toan noi dung (thong tin mat, duong dan ca nhan, tool co that)
        blocked, warnings, unknown_tools = self._audit_skill_content(final_text)
        if blocked:
            return {
                "ok": False,
                "blocked": True,
                "error": "Da chan luu skill vi phat hien noi dung vi pham quy tac an toan.",
                "blocked_issues": blocked,
                "warnings": warnings,
            }

        if warnings and not allow_warnings:
            return {
                "ok": False,
                "needs_review": True,
                "error": (
                    "Phat hien canh bao trong noi dung skill (duong dan ca nhan / ten tool chua ton tai / qua dai). "
                    "Hay sua lai hoac goi lai voi `allow_warnings=True` neu da kiem tra ky."
                ),
                "warnings": warnings,
                "unknown_tools": unknown_tools,
            }

        # 4. Ghi file theo chuan <skills_dir>/<slug>/SKILL.md + sao luu .bak khi ghi de
        self._ensure_dir()
        skill_folder = self.skills_dir / slug
        target_file = skill_folder / "SKILL.md"
        backup_path: Optional[str] = None

        existed = target_file.exists()
        if existed and not overwrite:
            return {
                "ok": False,
                "exists": True,
                "path": str(target_file.resolve()),
                "error": (
                    f"Skill '{slug}' da ton tai tai {target_file}. "
                    "Neu nguoi dung muon cap nhat skill cu, hay goi lai voi `overwrite=True`."
                ),
            }

        skill_folder.mkdir(parents=True, exist_ok=True)
        if existed:
            bak = target_file.with_name("SKILL.md.bak")
            shutil.copy2(target_file, bak)
            backup_path = str(bak.resolve())

        win_text = final_text.rstrip("\n") + "\n"
        target_file.write_text(win_text.replace("\n", "\r\n"), encoding="utf-8")

        return {
            "ok": True,
            "action": "updated" if existed else "created",
            "name": slug,
            "title": final_title,
            "group": final_group,
            "description": final_desc,
            "path": str(target_file.resolve()),
            "skills_dir": str(self.skills_dir.resolve()),
            "backup_path": backup_path,
            "warnings": warnings,
            "unknown_tools": unknown_tools,
            "usage_hint": (
                f"Da luu skill '{slug}' tai {target_file.resolve()} (thu muc CAD_AI_CONNECT\\skills). "
                "Mo phien moi va bam nut '+' de goi lai skill nay."
            ),
        }


# ============================================================================
# DANG KY 3 TOOL VAO FASTMCP
# ============================================================================

def register_skill_tools(
    mcp: Any,
    skills_dir: Optional[str] = None,
    get_registered_tools: Optional[Callable[[], Iterable[str]]] = None,
) -> SkillManager:
    """
    Dang ky 3 MCP tool `list_skills`, `get_skill`, `save_skill` vao doi tuong FastMCP `mcp`.
    """
    mgr = SkillManager(
        skills_dir=Path(skills_dir) if skills_dir else None,
        get_registered_tools=get_registered_tools,
    )

    @mcp.tool()
    def list_skills(
        query: str = "",
        group: str = "",
        include_available_tools: bool = False,
    ) -> Dict[str, Any]:
        """
        Liet ke cac skill hien co trong thu muc CAD_AI_CONNECT\\skills (tranh tao trung).
        Truyen `query` de tim cac skill gan giong truoc khi quyet dinh cap nhat hay tao moi.
        Dat `include_available_tools=True` neu can xem danh sach ten tool co that tren MCP server.
        """
        return mgr.list_skills(
            query=query,
            group=group,
            include_available_tools=include_available_tools,
        )

    @mcp.tool()
    def get_skill(name: str) -> Dict[str, Any]:
        """
        Doc toan bo noi dung va metadata (name, title, group, description) cua 1 skill cu
        trong CAD_AI_CONNECT\\skills khi nguoi dung muon xem lai hoac cap nhat/sua skill.
        """
        return mgr.get_skill(name=name)

    @mcp.tool()
    def save_skill(
        name: str,
        content: str,
        title: str = "",
        description: str = "",
        group: str = DEFAULT_GROUP,
        confirmed: bool = False,
        overwrite: bool = False,
        allow_warnings: bool = False,
    ) -> Dict[str, Any]:
        """
        Luu skill moi hoac cap nhat skill cu vao CAD_AI_CONNECT\\skills\\<name>\\SKILL.md.
        CHU Y: Chi goi voi `confirmed=True` SAU KHI da dua toan van trong khoi code va nguoi dung
        xac nhan ro rang. Khi sua skill cu dat `overwrite=True` (tu dong tao ban sao luu .bak).
        """
        return mgr.save_skill(
            name=name,
            content=content,
            title=title,
            description=description,
            group=group,
            confirmed=confirmed,
            overwrite=overwrite,
            allow_warnings=allow_warnings,
        )

    return mgr
