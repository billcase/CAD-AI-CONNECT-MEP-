# -*- coding: utf-8 -*-
"""
cadai_autolisp_studio.py
AutoLISP Studio — Moi truong viet, kiem tra, quan ly phien ban & tai su dung
AutoLISP tich hop cho AutoCAD (bao gom 2027) va ZWCAD qua FastMCP.

5 Module hop nhat:
  - Module E: RuntimeBridge   (info, get_selection, scratch doc runner)
  - Module A: KnowledgeBase   (kb_search, kb_save_snippet, env + snippets + templates)
  - Module C: Validator       (lisp_check, lisp_guard)
  - Module B: Composer        (lisp_compose, lisp_explain, lisp_refactor)
  - Module D: ProjectManager  (lisp_save, lisp_test, lisp_rollback, lisp_history, lisp_package)

Uu tien MEP:
  - Khi viet lenh ve ong hoac phu kien (pipe / fitting / valve / elbow / tee / reducer...),
    Studio tu dong chon template & snippet ghi dong bo XDATA chuan `PIPE3_DRAW`
    (6 truong: system, category, direction, size, riser, z_elev), tuong thich
    truc tiep voi PIPE3_XDATA.lsp (PX_SET / PX_GET) va bo BOQ TK3.

Tich hop vao cadai_mcp_server.py:
    from cadai_autolisp_studio import register_autolisp_studio
    register_autolisp_studio(mcp, bridge=bridge)
"""

from __future__ import annotations

import datetime
import json
import os
import re
import shutil
import tempfile
import time
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    import pythoncom
    import win32com.client
except ImportError:
    pythoncom = None
    win32com = None


# ============================================================================
# CAU HINH STUDIO & CHUAN XDATA MEP
# ============================================================================

STUDIO_ROOT = Path(
    os.environ.get("CADAI_STUDIO_DIR", r"C:\CAD_AI_CONNECT\LISP_STUDIO")
)
KB_DIR = STUDIO_ROOT / "knowledge_base"
PROJECTS_DIR = STUDIO_ROOT / "projects"
DIST_DIR = STUDIO_ROOT / "dist"
DEFAULT_AUTHOR = os.environ.get("CADAI_AUTHOR", "Le Ngoc Bach")

PIPE3_XDATA_APP = "PIPE3_DRAW"
PIPE3_XDATA_SCHEMA = [
    {"index": 0, "name": "system",    "dxf_code": 1000, "type": "STR",  "desc": "He thong (vd: CHW, PCCC, CAP_NUOC)"},
    {"index": 1, "name": "category",  "dxf_code": 1000, "type": "STR",  "desc": "Hang muc (vd: PIPE, FITTING, ELBOW, TEE, REDUCER, VALVE)"},
    {"index": 2, "name": "direction", "dxf_code": 1000, "type": "STR",  "desc": "Huong / loai tuyen (vd: H, V, UP, DOWN)"},
    {"index": 3, "name": "size",      "dxf_code": 1000, "type": "STR",  "desc": "Kich thuoc / DN (vd: DN50, DN100, D65)"},
    {"index": 4, "name": "riser",     "dxf_code": 1040, "type": "REAL", "desc": "Chieu cao ong dung / chenh cao do (m hoac mm theo du an)"},
    {"index": 5, "name": "z_elev",    "dxf_code": 1040, "type": "REAL", "desc": "Cao do Z cua ong / phu kien"},
]

PIPE_FITTING_KEYWORDS = {
    "ong", "pipe", "piping", "fitting", "phukien", "phu kien",
    "elbow", "cut", "co90", "co45", "tee", "te", "reducer", "conthu",
    "cross", "chu thap", "valve", "van", "flange", "bich", "mat bich",
    "hdpe", "ppr", "pvc", "steel", "thep", "inox", "copper",
    "qq1", "qq2", "qq3", "qq4", "pipe3", "pipe3_draw", "px_set",
    "riser", "ong dung", "duong ong", "cap nuoc", "thoat nuoc", "pccc", "chw",
}

AUTOCAD_PROGIDS = [
    "AutoCAD.Application",
    "AutoCAD.Application.26.0",  # 2027
    "AutoCAD.Application.25.1",  # 2026
    "AutoCAD.Application.25.0",  # 2025
    "AutoCAD.Application.24.3",  # 2024
    "AutoCAD.Application.24.2",  # 2023
    "AutoCAD.Application.24.1",  # 2022
    "AutoCAD.Application.24",    # 2021
]

ZWCAD_PROGIDS = [
    "ZWCAD.Application",
    "ZWCAD.Application.2026",
    "ZWCAD.Application.2025",
    "ZWCAD.Application.2024",
    "ZWCAD.Application.2023",
    "ZWCAD.Application.2022",
]

_BLOCKED_DIRS = [
    Path(os.environ.get("SystemRoot", r"C:\Windows")).resolve(),
    Path(os.environ.get("ProgramFiles", r"C:\Program Files")).resolve(),
    Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")).resolve(),
]

_NON_ASCII_RE = re.compile(r"[^\x00-\x7F]")


def _now_iso() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _today_str() -> str:
    return datetime.date.today().strftime("%Y-%m-%d")


def _ascii_safe(text: str) -> str:
    """Chuyen tieng Viet co dau sang khong dau de dung an toan trong cau nhac LISP."""
    table = str.maketrans(
        "àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ"
        "ÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬÈÉẺẼẸÊỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢÙÚỦŨỤƯỪỨỬỮỰỲÝỶỸỴĐ",
        "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyyd"
        "AAAAAAAAAAAAAAAAAEEEEEEEEEEEIIIIIOOOOOOOOOOOOOOOOOUUUUUUUUUUUYYYYYD",
    )
    return (text or "").translate(table)


def _sanitize_ident(name: str, fallback: str = "MYCMD") -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_\-]", "", _ascii_safe(name or "").strip())
    if not cleaned:
        return fallback
    if cleaned[0].isdigit():
        cleaned = "C_" + cleaned
    return cleaned


def _lisp_path_str(p: Path) -> str:
    return str(p.resolve()).replace("\\", "/")


def _is_blocked_path(target: Path) -> bool:
    resolved = target.resolve()
    for blocked in _BLOCKED_DIRS:
        try:
            resolved.relative_to(blocked)
            return True
        except ValueError:
            continue
    return False


def _is_pipe_or_fitting_text(text: str) -> bool:
    """Nhan dien yeu cau lien quan den ve ong hoac phu kien MEP."""
    norm = _ascii_safe(text or "").lower()
    words = set(re.findall(r"[a-z0-9_]+", norm))
    for kw in PIPE_FITTING_KEYWORDS:
        if " " in kw:
            if kw in norm:
                return True
        else:
            if kw in words:
                return True
    return False


def _parse_pipe3_xdata(pairs: List[List[Any]]) -> Optional[Dict[str, Any]]:
    """
    Giai ma XDATA `PIPE3_DRAW` (6 truong: system, category, direction, size, riser, z_elev)
    tu mang cap [dxf_code, value] doc qua COM GetXData.
    """
    if not pairs:
        return None
    in_app = False
    collected: List[Tuple[int, Any]] = []
    for code, val in pairs:
        if code == 1001:
            if str(val).upper() == PIPE3_XDATA_APP:
                in_app = True
                collected = []
            elif in_app:
                break
        elif in_app and code in (1000, 1040, 1070, 1071):
            collected.append((code, val))

    if not collected:
        return None

    fields = ["system", "category", "direction", "size", "riser", "z_elev"]
    parsed: Dict[str, Any] = {"app": PIPE3_XDATA_APP}
    for idx, fname in enumerate(fields):
        if idx < len(collected):
            parsed[fname] = collected[idx][1]
    return parsed


# ============================================================================
# MODULE E: RUNTIME BRIDGE (AutoCAD & ZWCAD COM + JSON EXCHANGE)
# ============================================================================

class RuntimeBridge:
    """Cau noi truc tiep voi AutoCAD/ZWCAD qua COM va file JSON tam."""

    def __init__(
        self,
        external_bridge: Any = None,
        default_cad: str = "auto",
        trusted_tmp_dir: Optional[str] = None,
    ) -> None:
        self.external_bridge = external_bridge
        ext_cad = getattr(external_bridge, "cad_type", "") if external_bridge is not None else ""
        self.default_cad = (default_cad if default_cad and default_cad != "auto" else ext_cad or "auto").lower()
        self.trusted_tmp_dir = Path(trusted_tmp_dir) if trusted_tmp_dir else None
        self._scratch_docs: Dict[str, str] = {}

    @staticmethod
    def _com_init() -> None:
        if pythoncom is not None:
            try:
                pythoncom.CoInitialize()
            except Exception:
                pass

    def connect(
        self, target_cad: str = "auto"
    ) -> Tuple[Optional[Any], str, str, Optional[str]]:
        self._com_init()
        effective_target = (
            self.default_cad
            if (not target_cad or target_cad.strip().lower() == "auto")
            else target_cad.strip().lower()
        )

        if self.external_bridge is not None:
            for method_name in ("get_app", "connect", "ensure_connected"):
                fn = getattr(self.external_bridge, method_name, None)
                if callable(fn):
                    try:
                        res = fn()
                        app = getattr(self.external_bridge, "app", None) or (
                            res if hasattr(res, "ActiveDocument") else None
                        )
                        if app is not None:
                            name = str(getattr(app, "Name", "") or "")
                            cad_name = "ZWCAD" if "zw" in name.lower() else "AutoCAD"
                            if effective_target == "auto" or effective_target == cad_name.lower():
                                return app, cad_name, name or cad_name, None
                    except Exception:
                        pass

        if win32com is None:
            return None, "", "", "Thieu thu vien pywin32 (win32com.client)."

        target = effective_target
        if target == "autocad":
            candidates = [("AutoCAD", pid) for pid in AUTOCAD_PROGIDS]
        elif target == "zwcad":
            candidates = [("ZWCAD", pid) for pid in ZWCAD_PROGIDS]
        else:
            candidates = (
                [("AutoCAD", pid) for pid in AUTOCAD_PROGIDS]
                + [("ZWCAD", pid) for pid in ZWCAD_PROGIDS]
            )

        for cad_name, prog_id in candidates:
            try:
                app = win32com.client.GetActiveObject(prog_id)
                if app is not None:
                    return app, cad_name, prog_id, None
            except Exception:
                continue

        return (
            None,
            "",
            "",
            f"Khong tim thay AutoCAD hoac ZWCAD dang mo (target={target_cad}).",
        )

    @staticmethod
    def _get_var(doc: Any, name: str, default: Any = None) -> Any:
        try:
            return doc.GetVariable(name)
        except Exception:
            return default

    @staticmethod
    def _safe_pt(val: Any) -> Optional[List[float]]:
        if val is None:
            return None
        try:
            return [round(float(x), 4) for x in val]
        except Exception:
            return None

    @staticmethod
    def _active_doc(app: Any) -> Optional[Any]:
        try:
            if app.Documents.Count == 0:
                return None
            return app.ActiveDocument
        except Exception:
            return None

    def get_environment_info(self, target_cad: str = "auto") -> Dict[str, Any]:
        app, cad_name, prog_id, err = self.connect(target_cad=target_cad)
        if err or app is None:
            return {
                "ok": False,
                "connected": False,
                "error": err,
                "studio_root": str(STUDIO_ROOT),
                "pipe3_xdata_app": PIPE3_XDATA_APP,
            }

        doc = self._active_doc(app)
        open_docs: List[str] = []
        try:
            for i in range(app.Documents.Count):
                open_docs.append(str(app.Documents.Item(i).Name))
        except Exception:
            pass

        out: Dict[str, Any] = {
            "ok": True,
            "connected": True,
            "cad_app": cad_name,
            "prog_id": prog_id,
            "app_version": str(getattr(app, "Version", "") or ""),
            "vlisp_supported": True,
            "open_docs_count": len(open_docs),
            "open_docs": open_docs,
            "scratch_doc_tracked": self._scratch_docs.get(cad_name),
            "studio_root": str(STUDIO_ROOT),
            "pipe3_xdata_app": PIPE3_XDATA_APP,
        }

        if doc is None:
            out["has_active_doc"] = False
            return out

        sel_count = 0
        try:
            sel_count = int(doc.PickfirstSelectionSet.Count)
        except Exception:
            try:
                sel_count = int(doc.ActiveSelectionSet.Count)
            except Exception:
                sel_count = 0

        full_name = str(getattr(doc, "FullName", "") or "")
        out.update({
            "has_active_doc": True,
            "doc_name": str(getattr(doc, "Name", "") or ""),
            "doc_path": full_name,
            "is_unsaved_new_doc": full_name == "",
            "saved": bool(getattr(doc, "Saved", False)),
            "active_space": "ModelSpace" if getattr(doc, "ActiveSpace", 1) == 1 else "PaperSpace",
            "sysvars": {
                "CLAYER": self._get_var(doc, "CLAYER"),
                "INSUNITS": self._get_var(doc, "INSUNITS"),
                "DIMSCALE": self._get_var(doc, "DIMSCALE"),
                "OSMODE": self._get_var(doc, "OSMODE"),
                "CMDECHO": self._get_var(doc, "CMDECHO"),
                "ACADVER": self._get_var(doc, "ACADVER"),
            },
            "selection_count": sel_count,
        })
        return out

    def _read_entity(self, ent: Any, include_xdata: bool = True) -> Dict[str, Any]:
        info: Dict[str, Any] = {}
        for attr, key in (
            ("Handle", "handle"),
            ("ObjectName", "object_name"),
            ("EntityName", "entity_name"),
            ("Layer", "layer"),
            ("Color", "color"),
            ("Linetype", "linetype"),
        ):
            try:
                val = getattr(ent, attr, None)
                if val is not None:
                    info[key] = val
            except Exception:
                pass

        obj_name = str(info.get("object_name") or info.get("entity_name") or "")
        info["dxf_type"] = self._object_name_to_dxf(obj_name)

        try:
            pmin, pmax = ent.GetBoundingBox()
            info["bbox"] = {"min": self._safe_pt(pmin), "max": self._safe_pt(pmax)}
        except Exception:
            pass

        low = obj_name.lower()
        if "line" in low and "polyline" not in low and "mline" not in low:
            info["start"] = self._safe_pt(getattr(ent, "StartPoint", None))
            info["end"] = self._safe_pt(getattr(ent, "EndPoint", None))
            try:
                info["length"] = round(float(ent.Length), 4)
            except Exception:
                pass
        elif "polyline" in low:
            for prop, key in (
                ("Closed", "closed"),
                ("Length", "length"),
                ("Area", "area"),
                ("ConstantWidth", "constant_width"),
                ("Elevation", "elevation"),
            ):
                try:
                    v = getattr(ent, prop)
                    info[key] = round(float(v), 4) if isinstance(v, (int, float)) and not isinstance(v, bool) else v
                except Exception:
                    pass
        elif "circle" in low or "arc" in low:
            info["center"] = self._safe_pt(getattr(ent, "Center", None))
            for prop, key in (("Radius", "radius"), ("Diameter", "diameter"), ("ArcLength", "length")):
                try:
                    info[key] = round(float(getattr(ent, prop)), 4)
                except Exception:
                    pass
        elif "blockreference" in low:
            try:
                info["block_name"] = getattr(ent, "EffectiveName", None) or ent.Name
            except Exception:
                try:
                    info["block_name"] = ent.Name
                except Exception:
                    pass
            info["insertion_point"] = self._safe_pt(getattr(ent, "InsertionPoint", None))
            try:
                if getattr(ent, "HasAttributes", False):
                    info["attributes"] = {
                        str(att.TagString): str(att.TextString)
                        for att in ent.GetAttributes()
                    }
            except Exception:
                pass
        elif "text" in low:
            for prop, key in (("TextString", "text"), ("Height", "height")):
                try:
                    v = getattr(ent, prop)
                    info[key] = round(float(v), 4) if isinstance(v, (int, float)) else str(v)
                except Exception:
                    pass
        elif "mline" in low:
            for prop, key in (("StyleName", "style_name"), ("MLineScale", "scale")):
                try:
                    info[key] = getattr(ent, prop)
                except Exception:
                    pass

        if include_xdata:
            try:
                xtypes, xvals = ent.GetXData("")
                if xtypes and xvals:
                    pairs = []
                    for code, val in zip(xtypes, xvals):
                        if isinstance(val, (tuple, list)):
                            val = [round(float(x), 4) if isinstance(x, float) else x for x in val]
                        pairs.append([int(code), val])
                    info["xdata"] = pairs
                    p3 = _parse_pipe3_xdata(pairs)
                    if p3:
                        info["pipe3_xdata"] = p3
            except Exception:
                pass

        return info

    @staticmethod
    def _object_name_to_dxf(obj_name: str) -> str:
        low = (obj_name or "").lower()
        mapping = {
            "acdbpolyline": "LWPOLYLINE",
            "acdb2dpolyline": "POLYLINE",
            "acdb3dpolyline": "POLYLINE",
            "acdbline": "LINE",
            "acdbcircle": "CIRCLE",
            "acdbarc": "ARC",
            "acdbblockreference": "INSERT",
            "acdbtext": "TEXT",
            "acdbmtext": "MTEXT",
            "acdbmline": "MLINE",
            "acdbhatch": "HATCH",
            "acdbpoint": "POINT",
            "acdbellipse": "ELLIPSE",
            "acdbspline": "SPLINE",
        }
        for k, v in mapping.items():
            if k in low:
                return v
        if "dimension" in low:
            return "DIMENSION"
        return obj_name or "UNKNOWN"

    def get_selection(
        self,
        limit: int = 50,
        include_xdata: bool = True,
        target_cad: str = "auto",
    ) -> Dict[str, Any]:
        app, cad_name, _prog_id, err = self.connect(target_cad=target_cad)
        if err or app is None:
            return {"ok": False, "error": err}

        doc = self._active_doc(app)
        if doc is None:
            return {"ok": False, "error": "Chua co ban ve nao dang mo trong CAD."}

        sset = None
        source_set = ""
        for attr in ("PickfirstSelectionSet", "ActiveSelectionSet"):
            try:
                cand = getattr(doc, attr)
                if cand.Count > 0:
                    sset = cand
                    source_set = attr
                    break
            except Exception:
                continue

        if sset is None:
            return {
                "ok": True,
                "cad_app": cad_name,
                "doc_name": str(getattr(doc, "Name", "") or ""),
                "total_selected": 0,
                "returned": 0,
                "by_dxf_type": {},
                "by_layer": {},
                "has_xdata": False,
                "pipe3_xdata_sample": None,
                "ssget_filter_hint": None,
                "entities": [],
                "note": "Hien khong co doi tuong nao dang duoc chon tren ban ve.",
            }

        total = int(sset.Count)
        max_n = max(1, min(int(limit), 200))
        entities: List[Dict[str, Any]] = []
        by_dxf: Dict[str, int] = {}
        by_layer: Dict[str, int] = {}
        has_xdata = False
        pipe3_sample: Optional[Dict[str, Any]] = None

        for idx in range(min(total, max_n)):
            try:
                item = self._read_entity(sset.Item(idx), include_xdata=include_xdata)
                entities.append(item)
                dt = str(item.get("dxf_type") or "UNKNOWN")
                ly = str(item.get("layer") or "0")
                by_dxf[dt] = by_dxf.get(dt, 0) + 1
                by_layer[ly] = by_layer.get(ly, 0) + 1
                if item.get("xdata"):
                    has_xdata = True
                if pipe3_sample is None and item.get("pipe3_xdata"):
                    pipe3_sample = item["pipe3_xdata"]
            except Exception as ex:
                entities.append({"index": idx, "error": str(ex)})

        dxf_types = sorted(k for k in by_dxf if k != "UNKNOWN")
        layers = sorted(by_layer.keys())
        filter_parts = []
        if dxf_types:
            filter_parts.append(f'(0 . "{",".join(dxf_types)}")')
        if len(layers) == 1:
            filter_parts.append(f'(8 . "{layers[0]}")')
        ssget_hint = f"'({' '.join(filter_parts)})" if filter_parts else None

        return {
            "ok": True,
            "cad_app": cad_name,
            "doc_name": str(getattr(doc, "Name", "") or ""),
            "selection_source": source_set,
            "total_selected": total,
            "returned": len(entities),
            "by_dxf_type": by_dxf,
            "by_layer": by_layer,
            "has_xdata": has_xdata,
            "pipe3_xdata_sample": pipe3_sample,
            "ssget_filter_hint": ssget_hint,
            "entities": entities,
        }

    def ensure_scratch_document(self, app: Any, cad_name: str) -> Tuple[Any, bool, bool]:
        """Mo hoac tai su dung ban ve nhap trong (FullName == ''), tuyet doi khong dung file project."""
        tracked = self._scratch_docs.get(cad_name)
        if tracked:
            try:
                for i in range(app.Documents.Count):
                    d = app.Documents.Item(i)
                    if str(d.Name) == tracked and str(getattr(d, "FullName", "") or "") == "":
                        try:
                            d.Activate()
                        except Exception:
                            pass
                        time.sleep(0.2)
                        return d, False, True
            except Exception:
                pass

        try:
            scratch = app.Documents.Add()
        except Exception:
            scratch = app.Documents.Add("")
        try:
            scratch.Activate()
        except Exception:
            pass
        time.sleep(0.5)
        self._scratch_docs[cad_name] = str(scratch.Name)
        return scratch, True, False


# ============================================================================
# MODULE A: KNOWLEDGE BASE (Environment + Snippets + Templates)
# ============================================================================

PIPE3_XDATA_HELPER_LISP = """(defun _px-ensure-app ( / )
  (if (not (tblsearch "APPID" "PIPE3_DRAW"))
    (regapp "PIPE3_DRAW")
  )
)

(defun _px-set-sync (en sys cat dir sz riser z-elev / ed xd)
  ;; Dong bo XDATA chuan PIPE3_DRAW (6 truong: system, category, direction, size, riser, z_elev)
  ;; Uu tien goi PX_SET neu PIPE3_XDATA.lsp da nap, neu chua co thi tu ghi dung cau truc -3
  (if en
    (if (member (type PX_SET) '(SUBR USUBR EXRXSUBR))
      (PX_SET en
              (if sys (vl-princ-to-string sys) "")
              (if cat (vl-princ-to-string cat) "")
              (if dir (vl-princ-to-string dir) "")
              (if sz  (vl-princ-to-string sz)  "")
              (if (numberp riser) (float riser) 0.0)
              (if (numberp z-elev) (float z-elev) 0.0))
      (progn
        (_px-ensure-app)
        (setq ed (entget en)
              xd (list -3
                   (list "PIPE3_DRAW"
                     (cons 1000 (if sys (vl-princ-to-string sys) ""))
                     (cons 1000 (if cat (vl-princ-to-string cat) ""))
                     (cons 1000 (if dir (vl-princ-to-string dir) ""))
                     (cons 1000 (if sz  (vl-princ-to-string sz)  ""))
                     (cons 1040 (if (numberp riser) (float riser) 0.0))
                     (cons 1040 (if (numberp z-elev) (float z-elev) 0.0))
                   )))
        (entmod (append ed (list xd)))
      )
    )
  )
)

(defun _px-get-sync (en / ed xd vals)
  ;; Doc 6 truong XDATA PIPE3_DRAW: (system category direction size riser z_elev)
  (if en
    (if (member (type PX_GET) '(SUBR USUBR EXRXSUBR))
      (PX_GET en)
      (progn
        (setq ed (entget en '("PIPE3_DRAW"))
              xd (assoc -3 ed))
        (if xd
          (progn
            (setq vals (mapcar 'cdr (cdadr xd)))
            vals
          )
          nil
        )
      )
    )
    nil
  )
)

(defun _px-sync-list (ent-list sys cat dir sz riser z-elev / en)
  ;; Gan dong bo XDATA PIPE3_DRAW cho toan bo danh sach doi tuong vua ve (vd: 3 net ong / block fitting)
  (foreach en ent-list
    (if (and en (entget en))
      (_px-set-sync en sys cat dir sz riser z-elev)
    )
  )
)"""

DEFAULT_SNIPPETS: List[Dict[str, Any]] = [
    {
        "id": "pipe3_xdata_sync",
        "title": "Ghi & doc dong bo XDATA PIPE3_DRAW (6 truong cho ong & fitting)",
        "tags": [
            "xdata", "pipe3_draw", "pipe3", "pipe", "ong", "fitting", "phu kien",
            "elbow", "tee", "reducer", "valve", "mep", "px_set", "px_get", "tk3",
        ],
        "description": (
            "Bo ham _px-set-sync / _px-get-sync / _px-sync-list ghi dong bo 6 truong "
            "XDATA PIPE3_DRAW (system, category, direction, size, riser, z_elev), "
            "tuong thich truc tiep voi PIPE3_XDATA.lsp va TK3."
        ),
        "code": PIPE3_XDATA_HELPER_LISP,
    },
    {
        "id": "pipe_3line_entmake_xdata",
        "title": "Ve doan ong 3 net (tam + 2 bien) bang entmakex va ghi dong bo XDATA",
        "tags": ["pipe", "ong", "3-line", "entmakex", "xdata", "pipe3_draw", "mep", "draw"],
        "description": "Tao 3 doan LINE (1 tim + 2 mep ong theo duong kinh OD) va gan ngay XDATA PIPE3_DRAW cho ca 3 net.",
        "code": (
            "(defun _draw-pipe-3line (p1 p2 od lay-pipe lay-cen sys dir sz riser z-elev / ang half p1a p2a p1b p2b e1 e2 ec)\n"
            "  (setq ang  (angle p1 p2)\n"
            "        half (/ (float od) 2.0)\n"
            "        p1a  (polar p1 (+ ang (/ pi 2.0)) half)\n"
            "        p2a  (polar p2 (+ ang (/ pi 2.0)) half)\n"
            "        p1b  (polar p1 (- ang (/ pi 2.0)) half)\n"
            "        p2b  (polar p2 (- ang (/ pi 2.0)) half)\n"
            "        e1   (entmakex (list '(0 . \"LINE\") (cons 8 lay-pipe) (cons 10 p1a) (cons 11 p2a)))\n"
            "        e2   (entmakex (list '(0 . \"LINE\") (cons 8 lay-pipe) (cons 10 p1b) (cons 11 p2b)))\n"
            "        ec   (entmakex (list '(0 . \"LINE\") (cons 8 lay-cen)  (cons 10 p1)  (cons 11 p2))))\n"
            "  (_px-sync-list (list e1 e2 ec) sys \"PIPE\" dir sz riser z-elev)\n"
            "  (list e1 e2 ec)\n"
            ")"
        ),
    },
    {
        "id": "fitting_block_insert_xdata",
        "title": "Chen block phu kien (Elbow/Tee/Reducer/Valve) va ghi dong bo XDATA",
        "tags": ["fitting", "phu kien", "elbow", "tee", "reducer", "valve", "block", "insert", "xdata", "pipe3_draw"],
        "description": "Chen block phu kien bang entmakex (khong bi anh huong OSMODE) va dong bo XDATA PIPE3_DRAW ngay lap tuc.",
        "code": (
            "(defun _insert-fitting-sync (blk-name ins-pt ang-rad scale lay sys cat dir sz riser z-elev / en)\n"
            "  (if (tblsearch \"BLOCK\" blk-name)\n"
            "    (progn\n"
            "      (setq en (entmakex\n"
            "                 (list\n"
            "                   '(0 . \"INSERT\")\n"
            "                   (cons 2 blk-name)\n"
            "                   (cons 8 (if lay lay (getvar \"CLAYER\")))\n"
            "                   (cons 10 ins-pt)\n"
            "                   (cons 41 (if scale (float scale) 1.0))\n"
            "                   (cons 42 (if scale (float scale) 1.0))\n"
            "                   (cons 43 (if scale (float scale) 1.0))\n"
            "                   (cons 50 (if ang-rad (float ang-rad) 0.0))\n"
            "                 )))\n"
            "      (if en (_px-set-sync en sys cat dir sz riser z-elev))\n"
            "      en\n"
            "    )\n"
            "    nil\n"
            "  )\n"
            ")"
        ),
    },
    {
        "id": "ssget_loop_entmod",
        "title": "Duyet SelectionSet va sua DXF (doi layer/mau)",
        "tags": ["selection", "ssget", "layer", "polyline", "entmod", "change layer"],
        "description": "Duyet tat ca doi tuong trong tap chon ss va cap nhat ma DXF (vi du ma 8 = Layer).",
        "code": (
            "(setq i 0 cnt 0)\n"
            "(while (< i (sslength ss))\n"
            "  (setq en (ssname ss i)\n"
            "        ed (entget en))\n"
            "  (if (assoc 8 ed)\n"
            "    (setq ed (subst (cons 8 target-layer) (assoc 8 ed) ed))\n"
            "    (setq ed (append ed (list (cons 8 target-layer))))\n"
            "  )\n"
            "  (if (entmod ed)\n"
            "    (setq cnt (1+ cnt))\n"
            "  )\n"
            "  (setq i (1+ i))\n"
            ")"
        ),
    },
    {
        "id": "ensure_layer_exists",
        "title": "Tao layer neu chua ton tai (entmake)",
        "tags": ["layer", "tblsearch", "entmake", "create layer"],
        "description": "Kiem tra layer bang tblsearch va tao nhanh bang entmake khong can goi command.",
        "code": (
            "(defun _ensure-layer (lay col / )\n"
            "  (if (not (tblsearch \"LAYER\" lay))\n"
            "    (entmake\n"
            "      (list\n"
            "        '(0 . \"LAYER\")\n"
            "        '(100 . \"AcDbSymbolTableRecord\")\n"
            "        '(100 . \"AcDbLayerTableRecord\")\n"
            "        (cons 2 lay)\n"
            "        '(70 . 0)\n"
            "        (cons 62 (if col col 7))\n"
            "        '(6 . \"Continuous\")\n"
            "      )\n"
            "    )\n"
            "  )\n"
            ")"
        ),
    },
    {
        "id": "curve_total_length",
        "title": "Tinh tong chieu dai Curve (Line/Polyline/Arc/Spline)",
        "tags": ["length", "chieu dai", "polyline", "line", "boq", "thong ke", "vlax-curve"],
        "description": "Do chieu dai chinh xac cho Line, LWPolyline, Arc, Circle, Spline tren ca AutoCAD va ZWCAD.",
        "code": (
            "(defun _ent-length (en / obj res)\n"
            "  (setq obj (vlax-ename->vla-object en)\n"
            "        res (vl-catch-all-apply\n"
            "              '(lambda () (vlax-curve-getDistAtParam obj (vlax-curve-getEndParam obj)))))\n"
            "  (if (vl-catch-all-error-p res) 0.0 res)\n"
            ")"
        ),
    },
    {
        "id": "mline_length_by_scale_layer",
        "title": "Do chieu dai MLINE theo Scale va Layer (kieu lenh tml)",
        "tags": ["mline", "tml", "scale", "layer", "boq", "thong ke", "length"],
        "description": "Tinh tong chieu dai doan MLINE bang cach cong khoang cach cac dinh ma 11, gom nhom theo Layer + Scale (ma 40).",
        "code": (
            "(defun _mline-length (en / ed pts p1 p2 tot)\n"
            "  (setq ed (entget en) pts '() tot 0.0)\n"
            "  (foreach item ed\n"
            "    (if (= (car item) 11) (setq pts (append pts (list (cdr item)))))\n"
            "  )\n"
            "  (while (> (length pts) 1)\n"
            "    (setq p1 (car pts) p2 (cadr pts)\n"
            "          tot (+ tot (distance p1 p2))\n"
            "          pts (cdr pts))\n"
            "  )\n"
            "  tot\n"
            ")"
        ),
    },
    {
        "id": "entmake_lwpolyline",
        "title": "Ve LWPolyline nhanh bang entmakex",
        "tags": ["entmake", "entmakex", "draw", "ve", "lwpolyline", "polyline"],
        "description": "Tao LWPOLYLINE tu danh sach diem 2D khong can tat/mo OSMODE.",
        "code": (
            "(defun _make-lwpoly (pts lay closed / dxf p)\n"
            "  (setq dxf (list\n"
            "              '(0 . \"LWPOLYLINE\")\n"
            "              '(100 . \"AcDbEntity\")\n"
            "              (cons 8 (if lay lay (getvar \"CLAYER\")))\n"
            "              '(100 . \"AcDbPolyline\")\n"
            "              (cons 90 (length pts))\n"
            "              (cons 70 (if closed 1 0))))\n"
            "  (foreach p pts\n"
            "    (setq dxf (append dxf (list (list 10 (car p) (cadr p)))))\n"
            "  )\n"
            "  (entmakex dxf)\n"
            ")"
        ),
    },
    {
        "id": "export_csv_rows",
        "title": "Xuat bang thong ke ra file CSV (tuong thich Excel)",
        "tags": ["csv", "export", "excel", "boq", "thong ke", "file"],
        "description": "Ghi danh sach cac dong ra file CSV (luu y: thao tac ghi file can xac nhan allow_danger).",
        "code": (
            "(defun _write-csv (filepath rows / fp line row item)\n"
            "  (setq fp (open filepath \"w\"))\n"
            "  (if fp\n"
            "    (progn\n"
            "      (foreach row rows\n"
            "        (setq line \"\")\n"
            "        (foreach item row\n"
            "          (if (> (strlen line) 0) (setq line (strcat line \",\")))\n"
            "          (setq line (strcat line \"\\\"\" (vl-princ-to-string item) \"\\\"\"))\n"
            "        )\n"
            "        (write-line line fp)\n"
            "      )\n"
            "      (close fp)\n"
            "      T\n"
            "    )\n"
            "    nil\n"
            "  )\n"
            ")"
        ),
    },
]

DEFAULT_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "command_pipe_fitting_xdata",
        "title": "Lenh ve ong / phu kien MEP co ghi dong bo XDATA PIPE3_DRAW",
        "tags": [
            "pipe", "ong", "fitting", "phu kien", "elbow", "tee", "reducer",
            "valve", "mep", "xdata", "pipe3_draw", "qq1", "qq2", "qq3", "qq4",
        ],
        "description": (
            "Khung lenh uu tien cho ve ong/fitting: day du *error*, UndoMark, OSMODE, "
            "va tu dong ghi dong bo 6 truong XDATA PIPE3_DRAW (tuong thich PX_SET/TK3) "
            "cho moi doi tuong ong/phu kien tao ra."
        ),
        "skeleton": """{header}
(vl-load-com)

;; ============================================================================
;; HAM DONG BO XDATA CHUAN PIPE3_DRAW (TUONG THICH PIPE3_XDATA.lsp & TK3)
;; 6 truong: system(1000) category(1000) direction(1000) size(1000) riser(1040) z_elev(1040)
;; ============================================================================
(defun {prefix}-ensure-app ( / )
  (if (not (tblsearch "APPID" "PIPE3_DRAW"))
    (regapp "PIPE3_DRAW")
  )
)

(defun {prefix}-px-set (en sys cat dir sz riser z-elev / ed xd)
  (if en
    (if (member (type PX_SET) '(SUBR USUBR EXRXSUBR))
      (PX_SET en
              (if sys (vl-princ-to-string sys) "")
              (if cat (vl-princ-to-string cat) "")
              (if dir (vl-princ-to-string dir) "")
              (if sz  (vl-princ-to-string sz)  "")
              (if (numberp riser) (float riser) 0.0)
              (if (numberp z-elev) (float z-elev) 0.0))
      (progn
        ({prefix}-ensure-app)
        (setq ed (entget en)
              xd (list -3
                   (list "PIPE3_DRAW"
                     (cons 1000 (if sys (vl-princ-to-string sys) ""))
                     (cons 1000 (if cat (vl-princ-to-string cat) ""))
                     (cons 1000 (if dir (vl-princ-to-string dir) ""))
                     (cons 1000 (if sz  (vl-princ-to-string sz)  ""))
                     (cons 1040 (if (numberp riser) (float riser) 0.0))
                     (cons 1040 (if (numberp z-elev) (float z-elev) 0.0))
                   )))
        (entmod (append ed (list xd)))
      )
    )
  )
)

(defun {prefix}-px-sync-batch (ent-list sys cat dir sz riser z-elev / en)
  (foreach en ent-list
    (if (and en (entget en))
      ({prefix}-px-set en sys cat dir sz riser z-elev)
    )
  )
)

{helpers}
(defun c:{cmd_name} ( / *error* _doc _old_osmode _old_cmdecho
                        sys cat dir sz riser z-elev inp
                        pt1 pt2 created-ents)
  (defun *error* (msg)
    (if _old_osmode (setvar "OSMODE" _old_osmode))
    (if _old_cmdecho (setvar "CMDECHO" _old_cmdecho))
    (if _doc (vl-catch-all-apply 'vla-EndUndoMark (list _doc)))
    (if (and msg (not (wcmatch (strcase msg) "*BREAK*,*CANCEL*,*EXIT*")))
      (princ (strcat "\\nLoi: " msg))
    )
    (princ)
  )

  (setq _doc (vla-get-ActiveDocument (vlax-get-acad-object))
        _old_osmode (getvar "OSMODE")
        _old_cmdecho (getvar "CMDECHO")
        ;; Gia tri mac dinh (co the tu dong ke thua tu doi tuong mau dang chon)
        sys    "{default_sys}"
        cat    "{default_cat}"
        dir    "{default_dir}"
        sz     "{default_size}"
        riser  {default_riser}
        z-elev {default_zelev}
        created-ents '())
  (setvar "CMDECHO" 0)
  (vl-catch-all-apply 'vla-StartUndoMark (list _doc))

  ;; Nhap nhanh thong so dong bo XDATA (Enter giu gia tri mac dinh)
  (setq inp (getstring T (strcat "\\nHe thong (System) <" sys ">: ")))
  (if (and inp (/= inp "")) (setq sys inp))

  (setq inp (getstring T (strcat "\\nKich thuoc (Size/DN) <" sz ">: ")))
  (if (and inp (/= inp "")) (setq sz inp))

  (setq inp (getreal (strcat "\\nCao do Z <" (rtos z-elev 2 1) ">: ")))
  (if inp (setq z-elev (float inp)))

  ;; --- NOI DUNG VE ONG / FITTING ---
  {body}

  ;; --- DONG BO XDATA PIPE3_DRAW CHO TOAN BO DOI TUONG VUA VE ---
  (if created-ents
    (progn
      ({prefix}-px-sync-batch created-ents sys cat dir sz riser z-elev)
      (princ (strcat "\\nHoan tat! Da tao va ghi dong bo XDATA PIPE3_DRAW cho "
                     (itoa (length created-ents)) " doi tuong [" sys "/" cat "/" sz "/Z="
                     (rtos z-elev 2 1) "]."))
    )
  )

  (setvar "OSMODE" _old_osmode)
  (setvar "CMDECHO" _old_cmdecho)
  (vl-catch-all-apply 'vla-EndUndoMark (list _doc))
  (princ)
)
(princ "\\nDa nap lenh {cmd_name} (co dong bo XDATA PIPE3_DRAW).")
(princ)
""",
    },
    {
        "id": "command_basic",
        "title": "Lenh co ban (co *error*, UndoMark, OSMODE)",
        "tags": ["basic", "co ban", "command", "general"],
        "description": "Khung lenh chuan cho AutoCAD & ZWCAD, day du header, *error* cuc bo, vla-StartUndoMark/EndUndoMark va luu/tra OSMODE.",
        "skeleton": """{header}
(vl-load-com)

{helpers}
(defun c:{cmd_name} ( / *error* _doc _old_osmode _old_cmdecho pt1)
  (defun *error* (msg)
    (if _old_osmode (setvar "OSMODE" _old_osmode))
    (if _old_cmdecho (setvar "CMDECHO" _old_cmdecho))
    (if _doc (vl-catch-all-apply 'vla-EndUndoMark (list _doc)))
    (if (and msg (not (wcmatch (strcase msg) "*BREAK*,*CANCEL*,*EXIT*")))
      (princ (strcat "\\nLoi: " msg))
    )
    (princ)
  )

  (setq _doc (vla-get-ActiveDocument (vlax-get-acad-object))
        _old_osmode (getvar "OSMODE")
        _old_cmdecho (getvar "CMDECHO"))
  (setvar "CMDECHO" 0)
  (vl-catch-all-apply 'vla-StartUndoMark (list _doc))

  ;; --- NOI DUNG CHINH ---
  {body}

  (setvar "OSMODE" _old_osmode)
  (setvar "CMDECHO" _old_cmdecho)
  (vl-catch-all-apply 'vla-EndUndoMark (list _doc))
  (princ)
)
(princ "\\nDa nap lenh {cmd_name}.")
(princ)
""",
    },
    {
        "id": "command_selection",
        "title": "Lenh xu ly tap chon doi tuong (SelectionSet + loc DXF)",
        "tags": ["selection", "ssget", "layer", "polyline", "doi layer", "sua", "chinh sua"],
        "description": "Khung lenh chon nhieu doi tuong (tu dong dien bo loc DXF theo ngu canh CAD), duyet an toan, boc UndoMark.",
        "skeleton": """{header}
(vl-load-com)

{helpers}
(defun c:{cmd_name} ( / *error* _doc _old_osmode _old_cmdecho ss i en ed cnt)
  (defun *error* (msg)
    (if _old_osmode (setvar "OSMODE" _old_osmode))
    (if _old_cmdecho (setvar "CMDECHO" _old_cmdecho))
    (if _doc (vl-catch-all-apply 'vla-EndUndoMark (list _doc)))
    (if (and msg (not (wcmatch (strcase msg) "*BREAK*,*CANCEL*,*EXIT*")))
      (princ (strcat "\\nLoi: " msg))
    )
    (princ)
  )

  (setq _doc (vla-get-ActiveDocument (vlax-get-acad-object))
        _old_osmode (getvar "OSMODE")
        _old_cmdecho (getvar "CMDECHO"))
  (setvar "CMDECHO" 0)
  (vl-catch-all-apply 'vla-StartUndoMark (list _doc))

  (princ "\\nChon doi tuong can xu ly: ")
  (setq ss {ssget_expr})
  (if ss
    (progn
      (setq i 0 cnt 0)
      {body}
      (princ (strcat "\\nHoan tat! Da xu ly " (itoa cnt) " doi tuong."))
    )
    (princ "\\nKhong co doi tuong nao duoc chon.")
  )

  (setvar "OSMODE" _old_osmode)
  (setvar "CMDECHO" _old_cmdecho)
  (vl-catch-all-apply 'vla-EndUndoMark (list _doc))
  (princ)
)
(princ "\\nDa nap lenh {cmd_name}.")
(princ)
""",
    },
    {
        "id": "command_boq_report",
        "title": "Lenh thong ke / BOQ (tinh chieu dai, dem doi tuong, gom nhom theo Layer)",
        "tags": ["boq", "thong ke", "count", "length", "mep", "bao cao", "tk3", "tml"],
        "description": "Khung lenh thong ke MEP: chon doi tuong, gom nhom theo Layer va in bang ket qua ra Command Line.",
        "skeleton": """{header}
(vl-load-com)

{helpers}
(defun {prefix}-calc-length (en / obj res)
  (setq obj (vlax-ename->vla-object en)
        res (vl-catch-all-apply
              '(lambda () (vlax-curve-getDistAtParam obj (vlax-curve-getEndParam obj)))))
  (if (vl-catch-all-error-p res) 0.0 res)
)

(defun c:{cmd_name} ( / *error* _doc _old_cmdecho ss i en ed lay len stats entry item)
  (defun *error* (msg)
    (if _old_cmdecho (setvar "CMDECHO" _old_cmdecho))
    (if _doc (vl-catch-all-apply 'vla-EndUndoMark (list _doc)))
    (if (and msg (not (wcmatch (strcase msg) "*BREAK*,*CANCEL*,*EXIT*")))
      (princ (strcat "\\nLoi: " msg))
    )
    (princ)
  )

  (setq _doc (vla-get-ActiveDocument (vlax-get-acad-object))
        _old_cmdecho (getvar "CMDECHO")
        stats '())
  (setvar "CMDECHO" 0)
  (vl-catch-all-apply 'vla-StartUndoMark (list _doc))

  (princ "\\nChon doi tuong can thong ke: ")
  (setq ss {ssget_expr})
  (if ss
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i)
              ed (entget en)
              lay (cdr (assoc 8 ed))
              len ({prefix}-calc-length en)
              entry (assoc lay stats))
        (if entry
          (setq stats (subst (list lay (1+ (cadr entry)) (+ (caddr entry) len)) entry stats))
          (setq stats (cons (list lay 1 len) stats))
        )
        (setq i (1+ i))
      )
      (princ "\\n--- KET QUA THONG KE ---")
      (foreach item stats
        (princ (strcat "\\nLayer: " (car item)
                       " | SL: " (itoa (cadr item))
                       " | Tong dai: " (rtos (caddr item) 2 2)))
      )
      {body}
    )
    (princ "\\nKhong co doi tuong nao duoc chon.")
  )

  (setvar "CMDECHO" _old_cmdecho)
  (vl-catch-all-apply 'vla-EndUndoMark (list _doc))
  (princ)
)
(princ "\\nDa nap lenh {cmd_name}.")
(princ)
""",
    },
]


class KnowledgeBase:
    """Kho tri thuc 3 tang: Environment + Snippets + Templates (luu ben vung JSON)."""

    def __init__(self, kb_dir: Path = KB_DIR) -> None:
        self.kb_dir = kb_dir
        self.snippets_file = self.kb_dir / "snippets.json"
        self.templates_file = self.kb_dir / "templates.json"
        self._ensure_initialized()

    def _ensure_initialized(self) -> None:
        self.kb_dir.mkdir(parents=True, exist_ok=True)
        if not self.snippets_file.exists():
            self.snippets_file.write_text(
                json.dumps(DEFAULT_SNIPPETS, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        if not self.templates_file.exists():
            self.templates_file.write_text(
                json.dumps(DEFAULT_TEMPLATES, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

    def load_snippets(self) -> List[Dict[str, Any]]:
        self._ensure_initialized()
        return json.loads(self.snippets_file.read_text(encoding="utf-8"))

    def load_templates(self) -> List[Dict[str, Any]]:
        self._ensure_initialized()
        return json.loads(self.templates_file.read_text(encoding="utf-8"))

    def get_template(self, template_id: str) -> Optional[Dict[str, Any]]:
        for t in self.load_templates():
            if t["id"] == template_id:
                return t
        return None

    def get_snippet(self, snippet_id: str) -> Optional[Dict[str, Any]]:
        for s in self.load_snippets():
            if s["id"] == snippet_id:
                return s
        return None

    @staticmethod
    def _score(query: str, item: Dict[str, Any]) -> int:
        q = _ascii_safe(query or "").lower()
        words = [w for w in re.split(r"[^a-z0-9_]+", q) if len(w) >= 2]
        if not words:
            return 1
        haystack = _ascii_safe(
            " ".join([
                item.get("id", ""),
                item.get("title", ""),
                item.get("description", ""),
                " ".join(item.get("tags", [])),
            ])
        ).lower()
        score = 0
        for w in words:
            if w in haystack:
                score += 2
            for tag in item.get("tags", []):
                if w == _ascii_safe(tag).lower():
                    score += 3
        return score

    def search(self, query: str = "", top_k: int = 5) -> Dict[str, Any]:
        snippets = self.load_snippets()
        templates = self.load_templates()
        is_pipe_fitting = _is_pipe_or_fitting_text(query)

        scored_tpl = []
        for t in templates:
            sc = self._score(query, t)
            if is_pipe_fitting and t["id"] == "command_pipe_fitting_xdata":
                sc += 10  # Uu tien tuyet doi template dong bo XDATA khi ve ong/fitting
            scored_tpl.append((sc, t))
        scored_tpl.sort(key=lambda x: x[0], reverse=True)

        scored_snp = []
        for s in snippets:
            sc = self._score(query, s)
            if is_pipe_fitting and s["id"] == "pipe3_xdata_sync":
                sc += 8
            scored_snp.append((sc, s))
        scored_snp.sort(key=lambda x: x[0], reverse=True)

        best_templates = [
            {
                "id": t["id"],
                "title": t["title"],
                "tags": t.get("tags", []),
                "description": t.get("description", ""),
                "score": sc,
            }
            for sc, t in scored_tpl[:top_k]
            if (sc > 0 or not query.strip())
        ]
        if not best_templates and templates:
            t0 = next((t for t in templates if t["id"] == "command_basic"), templates[0])
            best_templates = [{
                "id": t0["id"],
                "title": t0["title"],
                "tags": t0.get("tags", []),
                "description": t0.get("description", ""),
                "score": 0,
            }]

        best_snippets = [
            {
                "id": s["id"],
                "title": s["title"],
                "tags": s.get("tags", []),
                "description": s.get("description", ""),
                "code": s.get("code", ""),
                "score": sc,
            }
            for sc, s in scored_snp[:top_k]
            if (sc > 0 or not query.strip())
        ]

        return {
            "ok": True,
            "query": query,
            "is_pipe_or_fitting_detected": is_pipe_fitting,
            "xdata_sync_recommended": is_pipe_fitting,
            "pipe3_xdata_schema": PIPE3_XDATA_SCHEMA if is_pipe_fitting else None,
            "recommended_template": best_templates[0]["id"] if best_templates else "command_basic",
            "templates": best_templates,
            "snippets": best_snippets,
            "total_templates": len(templates),
            "total_snippets": len(snippets),
        }

    def save_snippet(
        self,
        snippet_id: str,
        title: str,
        code: str,
        description: str = "",
        tags: Optional[List[str]] = None,
        overwrite: bool = True,
    ) -> Dict[str, Any]:
        sid = _sanitize_ident(snippet_id, fallback=f"snip_{int(time.time())}").lower()
        snippets = self.load_snippets()
        idx = next((i for i, s in enumerate(snippets) if s["id"] == sid), None)
        if idx is not None and not overwrite:
            return {"ok": False, "error": f"Snippet '{sid}' da ton tai (overwrite=False)."}

        entry = {
            "id": sid,
            "title": title.strip() or sid,
            "tags": [t.strip().lower() for t in (tags or []) if t.strip()],
            "description": description.strip(),
            "code": code.strip(),
            "updated_at": _now_iso(),
        }
        if idx is not None:
            snippets[idx] = entry
            action = "updated"
        else:
            snippets.append(entry)
            action = "created"

        self.snippets_file.write_text(
            json.dumps(snippets, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return {
            "ok": True,
            "action": action,
            "snippet": entry,
            "total_snippets": len(snippets),
        }


# ============================================================================
# MODULE C: VALIDATOR (TOKENIZER + AST + STATIC CHECK + AUTO GUARD)
# ============================================================================

_PROMPT_FUNCS = {
    "princ", "prin1", "print", "prompt", "alert",
    "getpoint", "getdist", "getreal", "getint", "getstring",
    "getkword", "getangle", "getcorner", "getorient",
    "entsel", "nentsel", "nentselp", "initget",
}
_CMD_FUNCS = {"command", "command-s", "vl-cmdf"}
_DRAW_COMMANDS = {
    "LINE", "PLINE", "LWPOLYLINE", "CIRCLE", "ARC", "RECTANG", "RECTANGLE",
    "INSERT", "TEXT", "MTEXT", "MLINE", "POINT", "HATCH", "OFFSET", "COPY",
    "MOVE", "ROTATE", "MIRROR", "TRIM", "EXTEND", "FILLET", "CHAMFER",
    "DIMLINEAR", "DIMALIGNED", "LEADER", "MLEADER",
}
_DANGER_SYMBOLS = {
    "vl-file-delete": "Xoa file tren o cung.",
    "vl-file-rename": "Doi ten / di chuyen file tren o cung.",
    "vl-file-copy": "Sao chep file tren o cung.",
    "vl-mkdir": "Tao thu muc tren o cung.",
    "vl-registry-write": "Ghi du lieu vao Windows Registry.",
    "vl-registry-delete": "Xoa khoa Windows Registry.",
    "startapp": "Chay chuong trinh / tien trinh ngoai CAD.",
    "vlax-create-object": "Khoi tao doi tuong COM ben ngoai CAD.",
    "vlax-get-or-create-object": "Ket noi/khoi tao doi tuong COM ben ngoai CAD.",
    "arxload": "Nap thu vien nhi phan ARX ngoai.",
    "netload": "Nap thu vien .NET DLL ngoai.",
    "dos_delete": "Xoa file bang DOSLib.",
    "dos_execute": "Chay lenh he dieu hanh bang DOSLib.",
    "dos_exewait": "Chay lenh he dieu hanh bang DOSLib.",
}
_DANGER_STRINGS = [
    ("wscript.shell", "Goi WScript.Shell de chay lenh he thong."),
    ("scripting.filesystemobject", "Truy cap truc tiep he thong tap tin qua FSO."),
    ("cmd.exe", "Goi Command Prompt (cmd.exe)."),
    ("powershell", "Goi PowerShell."),
]
_DANGER_CAD_COMMANDS = {
    "QUIT": "Thoat phan mem CAD.",
    "EXIT": "Thoat phan mem CAD.",
    "CLOSE": "Dong ban ve hien tai.",
    "QSAVE": "Tu dong ghi de luu ban ve.",
    "SAVE": "Tu dong luu ban ve.",
    "SAVEAS": "Tu dong luu ban ve sang ten khac.",
    "PURGE": "Xoa dinh nghia block/layer/style trong ban ve.",
}


class _Token:
    __slots__ = ("kind", "text", "line", "col", "start", "end")

    def __init__(self, kind: str, text: str, line: int, col: int, start: int, end: int) -> None:
        self.kind = kind
        self.text = text
        self.line = line
        self.col = col
        self.start = start
        self.end = end


class _ListNode:
    __slots__ = ("items", "start", "end", "line")

    def __init__(self, items: List[Any], start: int, end: int, line: int) -> None:
        self.items = items
        self.start = start
        self.end = end
        self.line = line


def _tokenize_lisp(code: str) -> Tuple[List[_Token], List[Dict[str, Any]]]:
    tokens: List[_Token] = []
    errors: List[Dict[str, Any]] = []
    n = len(code)
    i = 0
    line = 1
    col = 1

    while i < n:
        ch = code[i]
        if ch == "\n":
            i += 1
            line += 1
            col = 1
            continue
        if ch in " \t\r\f\v":
            i += 1
            col += 1
            continue

        if ch == ";":
            if i + 1 < n and code[i + 1] == "|":
                sl, sc = line, col
                i += 2
                col += 2
                closed = False
                while i < n:
                    if code[i] == "|" and i + 1 < n and code[i + 1] == ";":
                        i += 2
                        col += 2
                        closed = True
                        break
                    if code[i] == "\n":
                        line += 1
                        col = 1
                    else:
                        col += 1
                    i += 1
                if not closed:
                    errors.append({"line": sl, "col": sc, "message": "Comment khoi ;| ... |; chua dong."})
                continue
            while i < n and code[i] != "\n":
                i += 1
                col += 1
            continue

        if ch == '"':
            sl, sc, st = line, col, i
            buf = []
            i += 1
            col += 1
            closed = False
            while i < n:
                c = code[i]
                if c == "\\" and i + 1 < n:
                    buf.append(c)
                    buf.append(code[i + 1])
                    if code[i + 1] == "\n":
                        line += 1
                        col = 1
                    else:
                        col += 2
                    i += 2
                    continue
                if c == '"':
                    i += 1
                    col += 1
                    closed = True
                    break
                buf.append(c)
                if c == "\n":
                    line += 1
                    col = 1
                else:
                    col += 1
                i += 1
            if not closed:
                errors.append({"line": sl, "col": sc, "message": "Chuoi ky tu \"...\" chua dong."})
            tokens.append(_Token("STR", "".join(buf), sl, sc, st, i))
            continue

        if ch in "()'":
            kind = "QUOTE" if ch == "'" else ch
            tokens.append(_Token(kind, ch, line, col, i, i + 1))
            i += 1
            col += 1
            continue

        sl, sc, st = line, col, i
        while i < n and code[i] not in " \t\r\n\f\v()\";'":
            i += 1
            col += 1
        tokens.append(_Token("SYM", code[st:i], sl, sc, st, i))

    return tokens, errors


def _parse_ast(tokens: List[_Token]) -> Tuple[List[Any], List[Dict[str, Any]]]:
    errors: List[Dict[str, Any]] = []
    stack: List[Tuple[List[Any], _Token]] = [([], _Token("ROOT", "", 1, 1, 0, 0))]
    quote_pending: List[int] = [0]

    def _attach(node: Any) -> None:
        while quote_pending[-1] > 0:
            s = node.start if hasattr(node, "start") else 0
            e = node.end if hasattr(node, "end") else 0
            ln = node.line if hasattr(node, "line") else 1
            node = _ListNode([_Token("SYM", "quote", ln, 1, s, s), node], s, e, ln)
            quote_pending[-1] -= 1
        stack[-1][0].append(node)

    for tok in tokens:
        if tok.kind == "QUOTE":
            quote_pending[-1] += 1
        elif tok.kind == "(":
            stack.append(([], tok))
            quote_pending.append(0)
        elif tok.kind == ")":
            if len(stack) == 1:
                errors.append({
                    "line": tok.line,
                    "col": tok.col,
                    "message": "Du ngoac dong ')' khong co ngoac mo tuong ung.",
                })
            else:
                items, open_tok = stack.pop()
                quote_pending.pop()
                _attach(_ListNode(items, open_tok.start, tok.end, open_tok.line))
        else:
            _attach(tok)

    while len(stack) > 1:
        _items, open_tok = stack.pop()
        errors.append({
            "line": open_tok.line,
            "col": open_tok.col,
            "message": "Thieu ngoac dong ')' cho ngoac mo '(' tai vi tri nay.",
        })

    return stack[0][0], errors


class Validator:
    """Module C: Static Check + Risk Guard + XDATA Sync Check + Auto Guard."""

    @staticmethod
    def _snippet(lines: List[str], line_no: int) -> str:
        return lines[line_no - 1].strip() if 1 <= line_no <= len(lines) else ""

    def check(self, code: str, require_pipe_xdata: bool = False) -> Dict[str, Any]:
        if not code or not code.strip():
            return {
                "ok": False,
                "commands_found": [],
                "functions_found": [],
                "errors": [{"line": 1, "col": 1, "message": "Ma AutoLISP dang rong."}],
                "warnings": [],
                "risk_warnings": [],
                "danger": [],
                "has_danger": False,
                "has_risk": False,
                "xdata_sync_status": "not_applicable",
            }

        lines = code.splitlines()
        tokens, tok_errors = _tokenize_lisp(code)
        ast, parse_errors = _parse_ast(tokens)

        errors: List[Dict[str, Any]] = tok_errors + parse_errors
        warnings: List[Dict[str, Any]] = []
        risk_warnings: List[Dict[str, Any]] = []
        danger: List[Dict[str, Any]] = []

        commands_found: List[str] = []
        functions_found: List[str] = []
        uses_vl = False
        has_vl_load_com = False
        uses_draw_command = False
        uses_entmake_draw = False
        touches_osmode = False
        has_undo = False

        # Kiem tra trang thai XDATA PIPE3_DRAW
        has_pipe3_app = False
        has_regapp = False
        has_px_set = False
        has_minus3_xdata = False

        seen_danger = set()
        seen_risk = set()

        def add_danger(line_no: int, pattern: str, reason: str) -> None:
            k = (line_no, pattern)
            if k not in seen_danger:
                seen_danger.add(k)
                danger.append({
                    "line": line_no,
                    "pattern": pattern,
                    "reason": reason,
                    "snippet": self._snippet(lines, line_no),
                })

        def add_risk(line_no: int, pattern: str, reason: str) -> None:
            k = (line_no, pattern)
            if k not in seen_risk:
                seen_risk.add(k)
                risk_warnings.append({
                    "line": line_no,
                    "pattern": pattern,
                    "reason": reason,
                    "snippet": self._snippet(lines, line_no),
                })

        for tok in tokens:
            low = tok.text.lower()
            if tok.kind == "SYM":
                if low == "vl-load-com":
                    has_vl_load_com = True
                elif low.startswith(("vl-", "vla-", "vlax-", "vlr-")):
                    uses_vl = True
                if low in ("vla-startundomark", "vla-endundomark"):
                    has_undo = True
                if low in ("entmake", "entmakex"):
                    uses_entmake_draw = True
                if low == "regapp":
                    has_regapp = True
                if low == "px_set" or low.endswith("-px-set") or low == "_px-set-sync":
                    has_px_set = True
                if low == "-3":
                    has_minus3_xdata = True
                if low in ("entdel", "vla-delete"):
                    add_risk(
                        tok.line,
                        tok.text,
                        "Co thao tac xoa doi tuong (entdel/vla-delete) — nen chay thu tren ban ve nhap truoc.",
                    )
                if low.startswith("acet-"):
                    warnings.append({
                        "line": tok.line,
                        "code": "ZWCAD_COMPAT",
                        "message": f"Ham '{tok.text}' thuoc Express Tools, co the khong co tren ZWCAD.",
                    })
                if low in _DANGER_SYMBOLS:
                    add_danger(tok.line, tok.text, _DANGER_SYMBOLS[low])
            elif tok.kind == "STR":
                if low == "osmode":
                    touches_osmode = True
                if tok.text.upper() == PIPE3_XDATA_APP:
                    has_pipe3_app = True
                for needle, reason in _DANGER_STRINGS:
                    if needle in low:
                        add_danger(tok.line, needle, reason)

        has_undo_begin = has_undo
        has_undo_end = has_undo

        def walk(
            node: Any,
            declared: Optional[set] = None,
            in_quote: bool = False,
            reported: Optional[set] = None,
            local_only: Optional[set] = None,
        ) -> None:
            nonlocal uses_draw_command, touches_osmode, has_undo_begin, has_undo_end

            if not isinstance(node, _ListNode) or not node.items:
                return
            items = node.items
            head = items[0]

            if isinstance(head, _Token) and head.kind == "SYM":
                h_low = head.text.lower()

                # Bat loi bien cuc bo bi goi nhu ham (hay gap khi bien dich .fas tren AutoCAD)
                if (
                    not in_quote
                    and local_only is not None
                    and h_low in local_only
                    and h_low != "*error*"
                ):
                    warnings.append({
                        "line": head.line,
                        "code": "LOCAL_USED_AS_FUNC",
                        "message": (
                            f"'{head.text}' dang nam trong danh sach bien cuc bo ( / ...) "
                            "nhung lai duoc goi nhu ham. Se gay canh bao/loi khi bien dich .fas tren AutoCAD."
                        ),
                    })

                if h_low == "quote" or in_quote:
                    for ch in items[1:]:
                        walk(ch, declared, True, reported, local_only)
                    return

                if h_low == "open" and len(items) >= 3:
                    mtok = items[2]
                    if isinstance(mtok, _Token) and mtok.kind == "STR" and mtok.text.lower() in ("w", "a"):
                        add_danger(head.line, f'open "{mtok.text}"', "Mo file ghi/noi du lieu len o cung.")

                if h_low in ("getvar", "setvar") and len(items) >= 2:
                    if isinstance(items[1], _Token) and items[1].text.lower() == "osmode":
                        touches_osmode = True

                if h_low == "defun" and len(items) >= 3:
                    name_tok = items[1]
                    params_node = items[2]
                    fn_name = name_tok.text if isinstance(name_tok, _Token) else ""
                    fn_low = fn_name.lower()

                    local_set = set()
                    locals_after_slash = set()
                    has_slash = False
                    if isinstance(params_node, _ListNode):
                        for p in params_node.items:
                            if isinstance(p, _Token) and p.kind == "SYM":
                                if p.text == "/":
                                    has_slash = True
                                else:
                                    pl = p.text.lower()
                                    local_set.add(pl)
                                    if has_slash:
                                        locals_after_slash.add(pl)

                    # Thu thap ten cac ham con defun ben trong than (khong canh bao LOCAL_USED_AS_FUNC voi chung)
                    nested_defuns = set()
                    for bi in items[3:]:
                        if (
                            isinstance(bi, _ListNode)
                            and len(bi.items) >= 2
                            and isinstance(bi.items[0], _Token)
                            and bi.items[0].text.lower() == "defun"
                            and isinstance(bi.items[1], _Token)
                        ):
                            nested_defuns.add(bi.items[1].text.lower())
                    check_local_calls = locals_after_slash - nested_defuns

                    if fn_low.startswith("c:"):
                        commands_found.append(fn_name[2:])
                        if not has_slash:
                            warnings.append({
                                "line": head.line,
                                "code": "NO_LOCALS",
                                "message": f"Lenh '{fn_name}' chua khai bao bien cuc bo '( / ...)'.",
                            })
                        if "*error*" not in local_set:
                            warnings.append({
                                "line": head.line,
                                "code": "NO_LOCAL_ERROR",
                                "message": f"Lenh '{fn_name}' chua co '*error*' cuc bo.",
                            })
                        last_expr = items[-1]
                        has_end_princ = (
                            isinstance(last_expr, _ListNode)
                            and last_expr.items
                            and isinstance(last_expr.items[0], _Token)
                            and last_expr.items[0].text.lower() == "princ"
                        )
                        if not has_end_princ:
                            warnings.append({
                                "line": head.line,
                                "code": "MISSING_PRINC",
                                "message": f"Lenh '{fn_name}' nen ket thuc bang (princ) de khong in 'nil'.",
                            })
                    elif fn_name and fn_low != "*error*":
                        functions_found.append(fn_name)

                    fn_rep = set()
                    for body_item in items[3:]:
                        walk(body_item, local_set, False, fn_rep, check_local_calls)
                    return

                if h_low == "foreach" and len(items) >= 3:
                    vtok = items[1]
                    ns = set(declared) if declared is not None else None
                    if ns is not None and isinstance(vtok, _Token) and vtok.kind == "SYM":
                        vl = vtok.text.lower()
                        if vl not in ns:
                            warnings.append({
                                "line": vtok.line,
                                "code": "UNDECLARED_LOCAL",
                                "message": f"Bien lap '{vtok.text}' trong foreach chua khai bao cuc bo.",
                            })
                        ns.add(vl)
                    for ch in items[2:]:
                        walk(ch, ns, False, reported, local_only)
                    return

                if h_low == "setq" and declared is not None:
                    idx = 1
                    while idx < len(items):
                        vtok = items[idx]
                        if isinstance(vtok, _Token) and vtok.kind == "SYM":
                            vn = vtok.text
                            vl = vn.lower()
                            is_glob = len(vn) >= 3 and vn.startswith("*") and vn.endswith("*") and vl != "*error*"
                            if vl not in declared and not is_glob and (reported is None or vl not in reported):
                                if reported is not None:
                                    reported.add(vl)
                                warnings.append({
                                    "line": vtok.line,
                                    "code": "UNDECLARED_LOCAL",
                                    "message": f"Bien '{vn}' gan bang setq nhung chua khai bao cuc bo.",
                                })
                        if idx + 1 < len(items):
                            walk(items[idx + 1], declared, False, reported, local_only)
                        idx += 2
                    return

                if h_low in _CMD_FUNCS:
                    if len(items) >= 2 and isinstance(items[1], _Token) and items[1].kind == "STR":
                        raw = items[1].text.strip()
                        norm = raw.lstrip("_.").upper()
                        if norm in _DANGER_CAD_COMMANDS:
                            add_danger(items[1].line, f'command "{raw}"', _DANGER_CAD_COMMANDS[norm])
                        if norm == "ERASE":
                            is_all = any(
                                isinstance(a, _Token) and a.kind == "STR" and a.text.strip().lstrip("_").upper() == "ALL"
                                for a in items[2:]
                            )
                            if is_all:
                                add_danger(items[1].line, 'command "ERASE" "ALL"', "Xoa toan bo doi tuong trong ban ve.")
                            else:
                                add_risk(items[1].line, f'command "{raw}"', "Co lenh ERASE xoa doi tuong — nen thu tren ban nhap.")
                        if norm == "UNDO":
                            for a in items[2:]:
                                if isinstance(a, _Token) and a.kind == "STR":
                                    au = a.text.strip().lstrip("_").upper()
                                    if au in ("BEGIN", "BE"):
                                        has_undo_begin = True
                                    elif au in ("END", "E"):
                                        has_undo_end = True
                        if norm in _DRAW_COMMANDS:
                            uses_draw_command = True
                        if raw and raw[0].isalpha() and not raw.startswith((".", "_", "-")):
                            warnings.append({
                                "line": items[1].line,
                                "code": "CMD_PREFIX",
                                "message": f'Nen dung "_.{raw.upper()}" thay vi "{raw}".',
                            })

                if h_low in _PROMPT_FUNCS:
                    for a in items[1:]:
                        if isinstance(a, _Token) and a.kind == "STR" and _NON_ASCII_RE.search(a.text):
                            warnings.append({
                                "line": a.line,
                                "code": "VIETNAMESE_PROMPT",
                                "message": f'Cau nhac trong {head.text} co dau: "{a.text[:50]}". Nen viet khong dau.',
                            })

            for ch in items:
                walk(ch, declared, in_quote, reported, local_only)

        for top in ast:
            walk(top)

        if uses_vl and not has_vl_load_com:
            warnings.append({
                "line": 1,
                "code": "MISSING_VL_LOAD_COM",
                "message": "Co dung ham vl-/vla-/vlax- nhung chua co (vl-load-com).",
            })
        if commands_found and not (has_undo_begin and has_undo_end):
            warnings.append({
                "line": 1,
                "code": "MISSING_UNDO_GROUP",
                "message": "Chua co gom nhom UNDO (vla-StartUndoMark/EndUndoMark hoac _.UNDO _Begin/_End).",
            })
        if uses_draw_command and not touches_osmode:
            warnings.append({
                "line": 1,
                "code": "OSMODE_NOT_HANDLED",
                "message": "Co dung (command ...) ve/sua doi tuong nhung chua luu/tat/tra lai OSMODE.",
            })

        # Kiem tra dong bo XDATA cho ma ve ong / fitting
        is_pipe_code = require_pipe_xdata or (
            _is_pipe_or_fitting_text(code) and (uses_draw_command or uses_entmake_draw)
        )
        has_xdata_sync = (has_pipe3_app and (has_minus3_xdata or has_regapp)) or has_px_set
        if is_pipe_code:
            if has_xdata_sync:
                xdata_status = "synced"
                if has_pipe3_app and not has_regapp and not has_px_set:
                    warnings.append({
                        "line": 1,
                        "code": "MISSING_REGAPP",
                        "message": 'Co ghi XDATA "PIPE3_DRAW" nhung chua goi (regapp "PIPE3_DRAW").',
                    })
            else:
                xdata_status = "missing"
                warnings.append({
                    "line": 1,
                    "code": "MISSING_PIPE_XDATA",
                    "message": (
                        "Phat hien ma ve ong/fitting nhung CHUA ghi dong bo XDATA chuan "
                        'PIPE3_DRAW (6 truong: system, category, direction, size, riser, z_elev). '
                        "Hay dung snippet 'pipe3_xdata_sync' hoac chay lisp_guard(inject_pipe_xdata=True)."
                    ),
                })
        else:
            xdata_status = "synced" if has_xdata_sync else "not_applicable"

        return {
            "ok": len(errors) == 0,
            "commands_found": commands_found,
            "functions_found": functions_found,
            "errors": errors,
            "warnings": warnings,
            "risk_warnings": risk_warnings,
            "danger": danger,
            "has_danger": len(danger) > 0,
            "has_risk": len(risk_warnings) > 0,
            "xdata_sync_status": xdata_status,
            "summary": (
                f"Loi: {len(errors)} | Canh bao: {len(warnings)} | "
                f"Rui ro: {len(risk_warnings)} | Danger: {len(danger)} | "
                f"XDATA: {xdata_status}"
            ),
        }

    def auto_guard(
        self,
        code: str,
        wrap_body_catch: bool = False,
        inject_pipe_xdata: bool = False,
    ) -> Dict[str, Any]:
        """
        Tu dong boc bao ve cho cac lenh (defun c:...):
        - Chen (vl-load-com) neu thieu
        - Them *error* cuc bo, vla-StartUndoMark/EndUndoMark, luu/tra OSMODE/CMDECHO, (princ)
        - Neu inject_pipe_xdata=True (hoac ma ve ong/fitting thieu XDATA): chen san bo ham
          dong bo XDATA PIPE3_DRAW (_px-set-sync / _px-get-sync / _px-sync-list).
        """
        initial = self.check(code, require_pipe_xdata=inject_pipe_xdata)
        if not initial["ok"]:
            return {
                "ok": False,
                "error": "Ma con loi cu phap, hay sua loi ngoac/chuoi truoc khi chay lisp_guard.",
                "check": initial,
            }

        tokens, _ = _tokenize_lisp(code)
        ast, _ = _parse_ast(tokens)
        changes: List[str] = []
        edits: List[Tuple[int, int, str]] = []
        needs_vl_load = "vl-load-com" not in code.lower()

        for node in ast:
            if not isinstance(node, _ListNode) or len(node.items) < 4:
                continue
            head = node.items[0]
            name_tok = node.items[1]
            params_node = node.items[2]
            if not (
                isinstance(head, _Token)
                and head.text.lower() == "defun"
                and isinstance(name_tok, _Token)
                and name_tok.text.lower().startswith("c:")
            ):
                continue

            cmd_full = name_tok.text
            body_nodes = node.items[3:]
            body_start = body_nodes[0].start
            body_end = body_nodes[-1].end
            body_src = code[body_start:body_end]

            existing_args: List[str] = []
            existing_locals: List[str] = []
            seen_slash = False
            if isinstance(params_node, _ListNode):
                for p in params_node.items:
                    if isinstance(p, _Token) and p.kind == "SYM":
                        if p.text == "/":
                            seen_slash = True
                        elif seen_slash:
                            existing_locals.append(p.text)
                        else:
                            existing_args.append(p.text)

            low_locals = {v.lower() for v in existing_locals}
            has_err = "*error*" in low_locals
            has_undo = "startundomark" in body_src.lower() or "_begin" in body_src.lower()

            if has_err and has_undo:
                last_expr = body_nodes[-1]
                has_princ = (
                    isinstance(last_expr, _ListNode)
                    and last_expr.items
                    and isinstance(last_expr.items[0], _Token)
                    and last_expr.items[0].text.lower() == "princ"
                )
                if not has_princ:
                    edits.append((body_end, body_end, "\n  (princ)"))
                    changes.append(f"{cmd_full}: them (princ) cuoi lenh.")
                continue

            add_locals = ["*error*", "_doc", "_old_osmode", "_old_cmdecho"]
            if wrap_body_catch:
                add_locals.append("_guard_res")
            for lv in add_locals:
                if lv.lower() not in low_locals:
                    existing_locals.append(lv)
                    low_locals.add(lv.lower())

            new_params = "("
            if existing_args:
                new_params += " ".join(existing_args) + " "
            new_params += "/ " + " ".join(existing_locals) + ")"

            indented_body = "\n".join(
                ("    " + ln if ln.strip() else "") for ln in body_src.splitlines()
            )
            if wrap_body_catch:
                core_block = (
                    "  (setq _guard_res\n"
                    "    (vl-catch-all-apply\n"
                    "      '(lambda ()\n"
                    f"{indented_body}\n"
                    "      )\n"
                    "    )\n"
                    "  )\n"
                    "  (if (vl-catch-all-error-p _guard_res)\n"
                    "    (princ (strcat \"\\nLoi thuc thi: \" (vl-catch-all-error-message _guard_res)))\n"
                    "  )"
                )
                changes.append(f"{cmd_full}: boc than lenh bang vl-catch-all-apply.")
            else:
                core_block = body_src

            rebuilt = (
                f"(defun {cmd_full} {new_params}\n"
                "  (defun *error* (msg)\n"
                "    (if _old_osmode (setvar \"OSMODE\" _old_osmode))\n"
                "    (if _old_cmdecho (setvar \"CMDECHO\" _old_cmdecho))\n"
                "    (if _doc (vl-catch-all-apply 'vla-EndUndoMark (list _doc)))\n"
                "    (if (and msg (not (wcmatch (strcase msg) \"*BREAK*,*CANCEL*,*EXIT*\")))\n"
                "      (princ (strcat \"\\nLoi: \" msg))\n"
                "    )\n"
                "    (princ)\n"
                "  )\n"
                "  (setq _doc (vla-get-ActiveDocument (vlax-get-acad-object))\n"
                "        _old_osmode (getvar \"OSMODE\")\n"
                "        _old_cmdecho (getvar \"CMDECHO\"))\n"
                "  (setvar \"CMDECHO\" 0)\n"
                "  (vl-catch-all-apply 'vla-StartUndoMark (list _doc))\n\n"
                f"  {core_block}\n\n"
                "  (setvar \"OSMODE\" _old_osmode)\n"
                "  (setvar \"CMDECHO\" _old_cmdecho)\n"
                "  (vl-catch-all-apply 'vla-EndUndoMark (list _doc))\n"
                "  (princ)\n"
                ")"
            )
            edits.append((node.start, node.end, rebuilt))
            changes.append(f"{cmd_full}: chen *error* cuc bo, OSMODE/CMDECHO, UndoMark va (princ).")

        guarded = code
        for s, e, rep in sorted(edits, key=lambda x: x[0], reverse=True):
            guarded = guarded[:s] + rep + guarded[e:]

        if inject_pipe_xdata and PIPE3_XDATA_APP not in guarded.upper():
            guarded = PIPE3_XDATA_HELPER_LISP + "\n\n" + guarded
            changes.insert(0, "Chen bo ham dong bo XDATA PIPE3_DRAW (_px-set-sync / _px-get-sync / _px-sync-list).")

        if needs_vl_load and (edits or inject_pipe_xdata):
            guarded = "(vl-load-com)\n\n" + guarded
            changes.insert(0, "Chen (vl-load-com) o dau file.")

        final_check = self.check(guarded, require_pipe_xdata=inject_pipe_xdata)
        return {
            "ok": final_check["ok"],
            "changes_applied": changes,
            "guarded_code": guarded,
            "check_after_guard": final_check,
        }


# ============================================================================
# MODULE B: COMPOSER (Compose + Explain + Refactor)
# ============================================================================

class Composer:
    """Module B: Sinh skeleton thong minh (uu tien XDATA cho ong/fitting), giai thich & refactor."""

    def __init__(self, kb: KnowledgeBase, bridge: RuntimeBridge, validator: Validator) -> None:
        self.kb = kb
        self.bridge = bridge
        self.validator = validator

    def compose(
        self,
        command_name: str,
        description: str,
        template_id: str = "",
        snippet_ids: Optional[List[str]] = None,
        use_selection_context: bool = True,
        force_pipe_xdata: bool = False,
        author: str = DEFAULT_AUTHOR,
        target_cad: str = "auto",
    ) -> Dict[str, Any]:
        cmd = _sanitize_ident(command_name, fallback="MYCMD").upper()
        prefix = cmd.lower()
        desc_ascii = _ascii_safe(description or f"Lenh {cmd}")

        # 1. Nhan dien bai toan ve ong / fitting
        is_pipe_fitting = force_pipe_xdata or _is_pipe_or_fitting_text(f"{command_name} {description}")

        # 2. Goi y template & snippet tu Knowledge Base
        kb_match = self.kb.search(query=description, top_k=4)
        if template_id.strip():
            chosen_tpl_id = template_id.strip()
        elif is_pipe_fitting:
            chosen_tpl_id = "command_pipe_fitting_xdata"
        else:
            chosen_tpl_id = kb_match["recommended_template"]

        tpl = self.kb.get_template(chosen_tpl_id) or self.kb.load_templates()[0]

        if snippet_ids:
            chosen_snip_ids = list(snippet_ids)
        else:
            chosen_snip_ids = [
                s["id"]
                for s in kb_match["snippets"][:2]
                if s.get("score", 0) >= 2
                and not (tpl["id"] == "command_pipe_fitting_xdata" and s["id"] == "pipe3_xdata_sync")
            ]

        helpers_blocks: List[str] = []
        used_snippets: List[str] = []
        for sid in chosen_snip_ids:
            sn = self.kb.get_snippet(sid)
            if sn:
                used_snippets.append(sid)
                if "(defun " in sn["code"]:
                    helpers_blocks.append(f";; Snippet: {sn['id']} - {sn['title']}\n{sn['code']}\n")

        # 3. Doc ngu canh thuc te tu Runtime Bridge (neu CAD dang mo)
        sel_ctx: Optional[Dict[str, Any]] = None
        ssget_expr = "(ssget)"
        ctx_note = "Chua ket noi CAD hoac chua chon doi tuong mau."

        # Gia tri XDATA mac dinh (se tu dong ke thua neu nguoi dung chon ong/fitting mau tren CAD)
        default_sys = "CHW"
        default_cat = "FITTING" if any(k in _ascii_safe(description).lower() for k in ("fitting", "phu kien", "elbow", "tee", "reducer", "valve", "van", "co", "cut")) else "PIPE"
        default_dir = "H"
        default_size = "DN50"
        default_riser = 0.0
        default_zelev = 3200.0

        if use_selection_context:
            sel = self.bridge.get_selection(limit=20, include_xdata=True, target_cad=target_cad)
            if sel.get("ok") and sel.get("total_selected", 0) > 0:
                sel_ctx = {
                    "cad_app": sel.get("cad_app"),
                    "doc_name": sel.get("doc_name"),
                    "total_selected": sel.get("total_selected"),
                    "by_dxf_type": sel.get("by_dxf_type"),
                    "by_layer": sel.get("by_layer"),
                    "has_xdata": sel.get("has_xdata"),
                    "pipe3_xdata_sample": sel.get("pipe3_xdata_sample"),
                    "ssget_filter_hint": sel.get("ssget_filter_hint"),
                }
                if sel.get("ssget_filter_hint"):
                    ssget_expr = f"(ssget {sel['ssget_filter_hint']})"
                p3 = sel.get("pipe3_xdata_sample")
                if p3:
                    default_sys = str(p3.get("system") or default_sys)
                    default_cat = str(p3.get("category") or default_cat)
                    default_dir = str(p3.get("direction") or default_dir)
                    default_size = str(p3.get("size") or default_size)
                    if isinstance(p3.get("riser"), (int, float)):
                        default_riser = float(p3["riser"])
                    if isinstance(p3.get("z_elev"), (int, float)):
                        default_zelev = float(p3["z_elev"])
                ctx_note = (
                    f"Da doc ngu canh tu {sel['cad_app']} ({sel['doc_name']}): "
                    f"{sel['total_selected']} doi tuong {sel['by_dxf_type']}."
                    + (" Da ke thua XDATA PIPE3_DRAW tu doi tuong mau." if p3 else "")
                )

        # 4. Sinh body phu hop template
        if tpl["id"] == "command_pipe_fitting_xdata":
            body = (
                "(setq pt1 (getpoint \"\\nChon diem bat dau: \"))\n"
                "  (if pt1\n"
                "    (progn\n"
                "      (setq pt2 (getpoint pt1 \"\\nChon diem tiep theo: \"))\n"
                "      (if pt2\n"
                "        (progn\n"
                "          ;; TODO: Thay bang ham ve ong 3 net / chen block fitting\n"
                "          ;; Moi doi tuong tao bang entmakex dua vao danh sach created-ents\n"
                "          (setq created-ents\n"
                "            (list (entmakex (list '(0 . \"LINE\")\n"
                "                                  (cons 8 (getvar \"CLAYER\"))\n"
                "                                  (cons 10 pt1)\n"
                "                                  (cons 11 pt2)))))\n"
                "        )\n"
                "        (princ \"\\nDa huy thao tac.\")\n"
                "      )\n"
                "    )\n"
                "    (princ \"\\nDa huy thao tac.\")\n"
                "  )"
            )
        elif tpl["id"] == "command_selection":
            body = (
                "(while (< i (sslength ss))\n"
                "        (setq en (ssname ss i)\n"
                "              ed (entget en))\n"
                "        ;; TODO: Them logic xu ly tung doi tuong tai day\n"
                "        (setq cnt (1+ cnt)\n"
                "              i (1+ i))\n"
                "      )"
            )
        elif tpl["id"] == "command_boq_report":
            body = ";; TODO: Co the bo sung xuat bang / CSV tai day"
        else:
            body = (
                "(setq pt1 (getpoint \"\\nChon diem bat dau: \"))\n"
                "  (if pt1\n"
                "    (princ (strcat \"\\nToa do da chon: \" (vl-princ-to-string pt1)))\n"
                "    (princ \"\\nDa huy thao tac.\")\n"
                "  )"
            )

        xdata_line = (
            ";; XDATA    : Dong bo PIPE3_DRAW (system, category, direction, size, riser, z_elev)\n"
            if tpl["id"] == "command_pipe_fitting_xdata"
            else ""
        )
        header = (
            ";; ============================================================================\n"
            f";; Lenh     : {cmd}\n"
            f";; Mo ta    : {desc_ascii}\n"
            f";; Tac gia  : {_ascii_safe(author)}\n"
            f";; Ngay tao : {_today_str()}\n"
            f"{xdata_line}"
            f";; Cach dung: Nap file bang APPLOAD, go lenh {cmd} tai Command Line.\n"
            ";; Tuong thich: AutoCAD & ZWCAD\n"
            ";; ============================================================================"
        )

        code = tpl["skeleton"].format(
            header=header,
            helpers="\n".join(helpers_blocks),
            cmd_name=cmd,
            prefix=prefix,
            ssget_expr=ssget_expr,
            body=body,
            default_sys=default_sys,
            default_cat=default_cat,
            default_dir=default_dir,
            default_size=default_size,
            default_riser=default_riser,
            default_zelev=default_zelev,
        )
        check = self.validator.check(code, require_pipe_xdata=is_pipe_fitting)

        return {
            "ok": True,
            "command_name": cmd,
            "template_used": tpl["id"],
            "snippets_used": used_snippets,
            "xdata_sync_enabled": tpl["id"] == "command_pipe_fitting_xdata",
            "pipe3_xdata_defaults": {
                "app": PIPE3_XDATA_APP,
                "system": default_sys,
                "category": default_cat,
                "direction": default_dir,
                "size": default_size,
                "riser": default_riser,
                "z_elev": default_zelev,
            } if is_pipe_fitting else None,
            "selection_context": sel_ctx,
            "context_note": ctx_note,
            "code": code,
            "check": check,
        }

    def explain(self, code: str) -> Dict[str, Any]:
        """Phan tich AST de giai thich ma LISP cu/cua nguoi khac."""
        tokens, tok_errs = _tokenize_lisp(code)
        ast, parse_errs = _parse_ast(tokens)
        check = self.validator.check(code)

        cad_commands = set()
        sysvars_read = set()
        sysvars_write = set()
        uses_xdata = False
        uses_pipe3_xdata = PIPE3_XDATA_APP in code.upper() or "PX_SET" in code.upper()
        uses_com = False
        uses_file_io = False
        loop_count = 0

        def walk(node: Any) -> None:
            nonlocal uses_xdata, uses_com, uses_file_io, loop_count
            if not isinstance(node, _ListNode) or not node.items:
                return
            head = node.items[0]
            if isinstance(head, _Token) and head.kind == "SYM":
                hl = head.text.lower()
                if hl in ("while", "repeat", "foreach"):
                    loop_count += 1
                if hl in _CMD_FUNCS and len(node.items) >= 2 and isinstance(node.items[1], _Token):
                    cad_commands.add(node.items[1].text)
                if hl == "getvar" and len(node.items) >= 2 and isinstance(node.items[1], _Token):
                    sysvars_read.add(node.items[1].text.upper())
                if hl == "setvar" and len(node.items) >= 2 and isinstance(node.items[1], _Token):
                    sysvars_write.add(node.items[1].text.upper())
                if hl in ("regapp", "xdsize", "xdroom", "px_set", "px_get") or hl.startswith("vla-getxdata"):
                    uses_xdata = True
                if hl.startswith(("vla-", "vlax-", "vlr-")):
                    uses_com = True
                if hl in ("open", "read-line", "write-line"):
                    uses_file_io = True
            for ch in node.items:
                walk(ch)

        for top in ast:
            walk(top)

        if "-3" in code:
            uses_xdata = True

        return {
            "ok": len(tok_errs) + len(parse_errs) == 0,
            "line_count": len(code.splitlines()),
            "commands": check["commands_found"],
            "helper_functions": check["functions_found"],
            "cad_commands_invoked": sorted(cad_commands),
            "sysvars_read": sorted(sysvars_read),
            "sysvars_modified": sorted(sysvars_write),
            "features": {
                "uses_activex_com": uses_com,
                "uses_xdata": uses_xdata,
                "uses_pipe3_draw_xdata": uses_pipe3_xdata,
                "uses_file_io": uses_file_io,
                "loop_count": loop_count,
            },
            "xdata_sync_status": check["xdata_sync_status"],
            "quality_summary": check["summary"],
            "warnings_count": len(check["warnings"]),
            "risk_warnings": check["risk_warnings"],
            "danger": check["danger"],
        }

    def refactor(self, code: str, apply_safe_fixes: bool = True) -> Dict[str, Any]:
        """De xuat va tu dong refactor an toan (gom setq trung, canh bao repeat/command trong loop/global)."""
        check = self.validator.check(code)
        if not check["ok"]:
            return {"ok": False, "error": "Ma con loi cu phap, chua the refactor.", "check": check}

        tokens, _ = _tokenize_lisp(code)
        ast, _ = _parse_ast(tokens)

        suggestions: List[Dict[str, Any]] = []
        merge_edits: List[Tuple[int, int, str]] = []

        def inspect_block(exprs: List[Any], in_loop: bool = False) -> None:
            i = 0
            while i < len(exprs):
                run_nodes: List[_ListNode] = []
                while (
                    i < len(exprs)
                    and isinstance(exprs[i], _ListNode)
                    and exprs[i].items
                    and isinstance(exprs[i].items[0], _Token)
                    and exprs[i].items[0].text.lower() == "setq"
                ):
                    run_nodes.append(exprs[i])
                    i += 1

                if len(run_nodes) >= 2:
                    suggestions.append({
                        "line": run_nodes[0].line,
                        "type": "MERGE_SETQ",
                        "message": f"Co {len(run_nodes)} lenh (setq ...) lien tiep, co the gom thanh 1 (setq ...) gon hon.",
                    })
                    if apply_safe_fixes:
                        line_start = code.rfind("\n", 0, run_nodes[0].start) + 1
                        indent = " " * (run_nodes[0].start - line_start)
                        parts = []
                        for rn in run_nodes:
                            inner = code[rn.items[0].end : rn.end - 1].strip()
                            if inner:
                                parts.append(inner)
                        merged = "(setq " + f"\n{indent}      ".join(parts) + ")"
                        merge_edits.append((run_nodes[0].start, run_nodes[-1].end, merged))
                else:
                    i += 1

            for expr in exprs:
                if not isinstance(expr, _ListNode) or not expr.items:
                    continue
                head = expr.items[0]
                if isinstance(head, _Token) and head.kind == "SYM":
                    hl = head.text.lower()
                    if hl == "repeat":
                        suggestions.append({
                            "line": head.line,
                            "type": "REPEAT_TO_FOREACH",
                            "message": "Phat hien (repeat ...). Neu duyet danh sach nen dung (foreach ...) de de doc hon.",
                        })
                    if in_loop and hl in _CMD_FUNCS:
                        suggestions.append({
                            "line": head.line,
                            "type": "COMMAND_IN_LOOP",
                            "message": f"Goi ({head.text} ...) ben trong vong lap se cham. Nen uu tien entmake/entmakex hoac entmod.",
                        })
                    child_in_loop = in_loop or hl in ("while", "repeat", "foreach")
                    inspect_block(expr.items[1:], in_loop=child_in_loop)
                else:
                    inspect_block(expr.items, in_loop=in_loop)

        inspect_block(ast)

        for w in check["warnings"]:
            if w["code"] in ("UNDECLARED_LOCAL", "MISSING_PIPE_XDATA", "LOCAL_USED_AS_FUNC"):
                suggestions.append({
                    "line": w["line"],
                    "type": w["code"],
                    "message": w["message"],
                })

        refactored_code = code
        if apply_safe_fixes and merge_edits:
            for s, e, rep in sorted(merge_edits, key=lambda x: x[0], reverse=True):
                refactored_code = refactored_code[:s] + rep + refactored_code[e:]

        return {
            "ok": True,
            "suggestions_count": len(suggestions),
            "suggestions": suggestions,
            "auto_fixes_applied": len(merge_edits) if apply_safe_fixes else 0,
            "refactored_code": refactored_code,
        }


# ============================================================================
# MODULE D: PROJECT MANAGER (Versioned Save + Scratch Test + Rollback + Package)
# ============================================================================

_INTERACTIVE_RUN_RE = re.compile(
    r"\(\s*(?:c:|getpoint|getdist|getreal|getint|getstring|getkword|"
    r"getangle|getcorner|entsel|nentsel|ssget)\b",
    re.IGNORECASE,
)


class ProjectManager:
    """Module D: Quan ly vong doi file LISP (versioning, changelog, test runner, rollback, package)."""

    def __init__(self, bridge: RuntimeBridge, validator: Validator) -> None:
        self.bridge = bridge
        self.validator = validator
        PROJECTS_DIR.mkdir(parents=True, exist_ok=True)
        DIST_DIR.mkdir(parents=True, exist_ok=True)

    @staticmethod
    def _project_dir(project_name: str) -> Path:
        return PROJECTS_DIR / _sanitize_ident(project_name, fallback="default_project")

    @staticmethod
    def _load_manifest(pdir: Path, project_name: str) -> Dict[str, Any]:
        mf = pdir / "manifest.json"
        if mf.exists():
            return json.loads(mf.read_text(encoding="utf-8"))
        return {
            "project": project_name,
            "created_at": _now_iso(),
            "latest_version": 0,
            "versions": [],
        }

    @staticmethod
    def _save_manifest(pdir: Path, manifest: Dict[str, Any]) -> None:
        (pdir / "manifest.json").write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def save(
        self,
        code: str,
        filename: str = "",
        path: str = "",
        project: str = "",
        change_note: str = "",
        overwrite: bool = False,
        allow_danger: bool = False,
        versioned: bool = True,
    ) -> Dict[str, Any]:
        check = self.validator.check(code)
        if not check["ok"]:
            return {
                "ok": False,
                "error": "Khong the luu vi ma con loi cu phap.",
                "check": check,
            }
        if check["has_danger"] and not allow_danger:
            return {
                "ok": False,
                "blocked_by_danger": True,
                "error": "Ma co muc danger. Can nguoi dung xac nhan ro rang (allow_danger=True).",
                "danger": check["danger"],
            }

        normalized = code.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")

        if path and path.strip():
            target = Path(path.strip())
            if target.suffix.lower() != ".lsp":
                target = target.with_suffix(".lsp")
            if _is_blocked_path(target):
                return {"ok": False, "error": f"Cam ghi file vao thu muc he thong: {target}"}
            target.parent.mkdir(parents=True, exist_ok=True)
            bak_path = None
            if target.exists():
                if not overwrite:
                    return {
                        "ok": False,
                        "exists": True,
                        "path": str(target.resolve()),
                        "error": f"File da ton tai: {target}. Dat overwrite=True de ghi de (co tao .bak).",
                    }
                bak = target.with_name(target.name + ".bak")
                shutil.copy2(target, bak)
                bak_path = str(bak.resolve())
            target.write_text(normalized, encoding="utf-8")
            return {
                "ok": True,
                "mode": "direct_path",
                "path": str(target.resolve()),
                "backup_path": bak_path,
                "commands_found": check["commands_found"],
                "xdata_sync_status": check["xdata_sync_status"],
                "warnings": check["warnings"],
                "risk_warnings": check["risk_warnings"],
            }

        base_name = _sanitize_ident(
            (filename or "").replace(".lsp", "")
            or (check["commands_found"][0] if check["commands_found"] else "CUSTOM_LISP"),
            fallback="CUSTOM_LISP",
        ).upper()
        proj_name = _sanitize_ident(project or base_name, fallback=base_name)
        pdir = self._project_dir(proj_name)
        pdir.mkdir(parents=True, exist_ok=True)

        manifest = self._load_manifest(pdir, proj_name)
        next_ver = int(manifest.get("latest_version", 0)) + 1

        latest_file = pdir / f"{base_name}.lsp"
        ver_file = pdir / f"{base_name}_v{next_ver}.lsp"

        bak_path = None
        if latest_file.exists():
            if not overwrite and not versioned:
                return {
                    "ok": False,
                    "exists": True,
                    "path": str(latest_file.resolve()),
                    "error": f"File da ton tai: {latest_file}.",
                }
            bak = latest_file.with_name(latest_file.name + ".bak")
            shutil.copy2(latest_file, bak)
            bak_path = str(bak.resolve())

        ver_file.write_text(normalized, encoding="utf-8")
        latest_file.write_text(normalized, encoding="utf-8")

        note = change_note.strip() or (
            f"Tao moi phien ban v{next_ver}" if next_ver == 1 else f"Cap nhat phien ban v{next_ver}"
        )
        ver_entry = {
            "version": next_ver,
            "file": ver_file.name,
            "path": str(ver_file.resolve()),
            "saved_at": _now_iso(),
            "change_note": note,
            "commands": check["commands_found"],
            "xdata_sync_status": check["xdata_sync_status"],
            "warnings_count": len(check["warnings"]),
            "risk_count": len(check["risk_warnings"]),
            "test_status": "untested",
            "test_badge": "⏳",
            "last_test_at": None,
            "last_test_note": "",
        }
        manifest["latest_version"] = next_ver
        manifest["latest_file"] = str(latest_file.resolve())
        manifest["base_name"] = base_name
        manifest["versions"].append(ver_entry)
        self._save_manifest(pdir, manifest)

        changelog = pdir / "CHANGELOG.md"
        cl_header = f"# Changelog — {proj_name}\n\n" if not changelog.exists() else ""
        cl_line = (
            f"## v{next_ver} ({ver_entry['saved_at']}) — `{ver_file.name}`\n"
            f"- Thay doi: {note}\n"
            f"- Lenh: {', '.join(check['commands_found']) or 'N/A'}\n"
            f"- Kiem tra tinh: {check['summary']}\n\n"
        )
        with changelog.open("a", encoding="utf-8") as fp:
            fp.write(cl_header + cl_line)

        return {
            "ok": True,
            "mode": "versioned_studio",
            "project": proj_name,
            "version": next_ver,
            "version_path": str(ver_file.resolve()),
            "path": str(latest_file.resolve()),
            "backup_path": bak_path,
            "changelog_path": str(changelog.resolve()),
            "commands_found": check["commands_found"],
            "xdata_sync_status": check["xdata_sync_status"],
            "warnings": check["warnings"],
            "risk_warnings": check["risk_warnings"],
        }

    @staticmethod
    def _build_runner_lisp(
        target_lsp: Path,
        out_json: Path,
        commands_to_verify: List[str],
        run_expr: str = "",
    ) -> str:
        target_s = _lisp_path_str(target_lsp)
        out_s = _lisp_path_str(out_json)
        verify_items = " ".join(f'"{c}"' for c in commands_to_verify)

        if run_expr.strip():
            run_block = f"""
      (setq _run_executed T)
      (setq _run_res (vl-catch-all-apply '(lambda () {run_expr.strip()})))
      (if (vl-catch-all-error-p _run_res)
        (setq _run_ok nil _run_err (vl-catch-all-error-message _run_res))
        (setq _run_ok T _run_val (vl-prin1-to-string _run_res))
      )
"""
        else:
            run_block = """
      (setq _run_executed nil _run_ok T _run_val "")
"""

        return f"""(vl-load-com)
(defun _cadai_jesc (s / out i ch code)
  (if (not (eq (type s) 'STR)) (setq s (vl-princ-to-string s)))
  (setq out "" i 1)
  (while (<= i (strlen s))
    (setq ch (substr s i 1) code (ascii ch))
    (cond
      ((= ch "\\\\") (setq out (strcat out "\\\\\\\\")))
      ((= ch "\\"") (setq out (strcat out "\\\\\\"")))
      ((= code 10) (setq out (strcat out "\\\\n")))
      ((= code 13) (setq out (strcat out "\\\\r")))
      ((= code 9)  (setq out (strcat out "\\\\t")))
      (T (setq out (strcat out ch)))
    )
    (setq i (1+ i))
  )
  out
)
(defun _cadai_run_test ( / _load_res _load_ok _load_err _load_val
                           _run_executed _run_ok _run_err _run_val
                           _verified _c _sym _vstr _fp)
  (setq _load_ok nil _load_err "" _load_val ""
        _run_executed nil _run_ok nil _run_err "" _run_val "" _verified '())
  (setq _load_res (vl-catch-all-apply 'load (list "{target_s}")))
  (if (vl-catch-all-error-p _load_res)
    (setq _load_ok nil _load_err (vl-catch-all-error-message _load_res))
    (progn
      (setq _load_ok T _load_val (vl-prin1-to-string _load_res))
      (foreach _c (list {verify_items})
        (setq _sym (read (strcat "c:" _c)))
        (if (and _sym (boundp _sym) (eval _sym))
          (setq _verified (append _verified (list _c)))
        )
      )
      {run_block}
    )
  )
  (setq _vstr "")
  (foreach _c _verified
    (if (> (strlen _vstr) 0) (setq _vstr (strcat _vstr ",")))
    (setq _vstr (strcat _vstr "\\"" (_cadai_jesc _c) "\\""))
  )
  (setq _fp (open "{out_s}" "w"))
  (if _fp
    (progn
      (write-line
        (strcat
          "{{"
          "\\"load_ok\\":" (if _load_ok "true" "false") ","
          "\\"load_result\\":\\"" (_cadai_jesc _load_val) "\\","
          "\\"load_error\\":\\"" (_cadai_jesc _load_err) "\\","
          "\\"verified_commands\\":[" _vstr "],"
          "\\"run_executed\\":" (if _run_executed "true" "false") ","
          "\\"run_ok\\":" (if _run_ok "true" "false") ","
          "\\"run_result\\":\\"" (_cadai_jesc _run_val) "\\","
          "\\"run_error\\":\\"" (_cadai_jesc _run_err) "\\""
          "}}"
        )
        _fp
      )
      (close _fp)
    )
  )
  (princ)
)
(_cadai_run_test)
(princ)
"""

    def _record_test_result(self, target_lsp: Path, passed: bool, note: str) -> None:
        pdir = target_lsp.parent
        mf = pdir / "manifest.json"
        if not mf.exists():
            return
        try:
            manifest = json.loads(mf.read_text(encoding="utf-8"))
            badge = "✅" if passed else "❌"
            status = "passed" if passed else "failed"
            matched = False
            for v in reversed(manifest.get("versions", [])):
                if v.get("file") == target_lsp.name or (
                    not matched and str(target_lsp.resolve()) == manifest.get("latest_file")
                ):
                    v["test_status"] = status
                    v["test_badge"] = badge
                    v["last_test_at"] = _now_iso()
                    v["last_test_note"] = note
                    matched = True
                    break
            self._save_manifest(pdir, manifest)
            with (pdir / "test_history.log").open("a", encoding="utf-8") as fp:
                fp.write(f"[{_now_iso()}] {badge} {target_lsp.name} — {note}\n")
        except Exception:
            pass

    def test(
        self,
        path: str,
        run: str = "",
        allow_danger: bool = False,
        timeout_sec: float = 15.0,
        target_cad: str = "auto",
    ) -> Dict[str, Any]:
        target = Path(path.strip())
        if not target.exists() or not target.is_file():
            return {"ok": False, "badge": "❌", "error": f"Khong tim thay file LISP: {path}"}

        code = target.read_text(encoding="utf-8", errors="replace")
        check = self.validator.check(code)
        if not check["ok"]:
            self._record_test_result(target, False, "Loi cu phap truoc khi nap")
            return {"ok": False, "badge": "❌", "error": "File LISP co loi cu phap.", "check": check}
        if check["has_danger"] and not allow_danger:
            return {
                "ok": False,
                "badge": "❌",
                "blocked_by_danger": True,
                "error": "File LISP chua muc danger. Khong nap khi chua co allow_danger=True.",
                "danger": check["danger"],
            }

        run_clean = (run or "").strip()
        if run_clean and _INTERACTIVE_RUN_RE.search(run_clean):
            return {
                "ok": False,
                "badge": "❌",
                "error": "Khong dung `run` cho lenh tuong tac (c:... / getpoint / entsel / ssget) vi se treo CAD.",
            }

        app, cad_name, _pid, err = self.bridge.connect(target_cad=target_cad)
        if err or app is None:
            return {"ok": False, "badge": "❌", "error": err}

        try:
            scratch, created_new, reused = self.bridge.ensure_scratch_document(app, cad_name)
        except Exception as ex:
            return {"ok": False, "badge": "❌", "error": f"Khong mo duoc ban ve nhap: {ex}"}

        if str(getattr(scratch, "FullName", "") or "") != "":
            return {
                "ok": False,
                "badge": "❌",
                "error": f"Tu choi nap vi ban ve active da co duong dan luu ({scratch.FullName}).",
            }

        tok = uuid.uuid4().hex[:10]
        tmp_dir = Path(tempfile.gettempdir())
        # Dat runner_lsp trong BASE_DIR (nam san trong TRUSTEDPATHS) de tranh hop thoai SECURELOAD cua AutoCAD
        runner_dir = (
            self.bridge.trusted_tmp_dir
            if (self.bridge.trusted_tmp_dir and self.bridge.trusted_tmp_dir.exists())
            else tmp_dir
        )
        runner_lsp = runner_dir / f"_cadai_studio_runner_{tok}.lsp"
        out_json = tmp_dir / f"cadai_studio_result_{tok}.json"

        try:
            runner_lsp.write_text(
                self._build_runner_lisp(target, out_json, check["commands_found"], run_clean),
                encoding="utf-8",
            )
            scratch.SendCommand(f'(load "{_lisp_path_str(runner_lsp)}")\n')

            deadline = time.time() + max(2.0, float(timeout_sec))
            payload: Optional[Dict[str, Any]] = None
            while time.time() < deadline:
                if out_json.exists() and out_json.stat().st_size > 0:
                    time.sleep(0.08)
                    raw = out_json.read_text(encoding="utf-8", errors="replace").strip()
                    if raw:
                        payload = json.loads(raw)
                        break
                time.sleep(0.15)

            if payload is None:
                self._record_test_result(target, False, f"Timeout {timeout_sec}s tren {cad_name}")
                return {
                    "ok": False,
                    "badge": "❌",
                    "cad_app": cad_name,
                    "test_doc_name": str(scratch.Name),
                    "error": f"Het thoi gian cho ({timeout_sec}s) khong nhan duoc phan hoi tu {cad_name}.",
                }

            passed = bool(payload.get("load_ok")) and (
                bool(payload.get("run_ok")) if run_clean else True
            )
            badge = "✅" if passed else "❌"
            note = (
                f"Load OK ({cad_name})" + (f" | run={payload.get('run_result')}" if run_clean else "")
                if passed
                else f"Fail: {payload.get('load_error') or payload.get('run_error')}"
            )
            self._record_test_result(target, passed, note)

            return {
                "ok": passed,
                "badge": badge,
                "cad_app": cad_name,
                "path": str(target.resolve()),
                "test_doc_name": str(scratch.Name),
                "created_scratch_doc": created_new,
                "reused_scratch_doc": reused,
                "load_ok": payload.get("load_ok"),
                "load_error": payload.get("load_error"),
                "verified_commands": payload.get("verified_commands", []),
                "run_executed": payload.get("run_executed", False),
                "run_ok": payload.get("run_ok"),
                "run_result": payload.get("run_result"),
                "run_error": payload.get("run_error"),
                "xdata_sync_status": check["xdata_sync_status"],
                "risk_warnings": check["risk_warnings"],
                "note": (
                    f"{badge} Da chay thu tren ban ve nhap '{scratch.Name}'. "
                    "Voi lenh can bam diem, hay go ten lenh trong ban ve nhap nay roi dong khong can luu."
                ),
            }
        except Exception as ex:
            self._record_test_result(target, False, f"Exception: {ex}")
            return {"ok": False, "badge": "❌", "error": f"Loi khi gui test sang CAD: {ex}"}
        finally:
            for f in (runner_lsp, out_json):
                try:
                    if f.exists():
                        f.unlink()
                except Exception:
                    pass

    def history(self, project: str = "") -> Dict[str, Any]:
        if not project.strip():
            projects = []
            for d in sorted(PROJECTS_DIR.iterdir()):
                mf = d / "manifest.json"
                if d.is_dir() and mf.exists():
                    m = json.loads(mf.read_text(encoding="utf-8"))
                    last_v = m["versions"][-1] if m.get("versions") else {}
                    projects.append({
                        "project": m.get("project", d.name),
                        "latest_version": m.get("latest_version", 0),
                        "latest_badge": last_v.get("test_badge", "⏳"),
                        "xdata_sync_status": last_v.get("xdata_sync_status", "not_applicable"),
                        "latest_file": m.get("latest_file"),
                    })
            return {"ok": True, "projects_count": len(projects), "projects": projects}

        pdir = self._project_dir(project)
        mf = pdir / "manifest.json"
        if not mf.exists():
            return {"ok": False, "error": f"Khong tim thay project '{project}'."}
        manifest = json.loads(mf.read_text(encoding="utf-8"))
        return {"ok": True, "manifest": manifest}

    def rollback(self, project: str, to_version: int = 0) -> Dict[str, Any]:
        pdir = self._project_dir(project)
        mf = pdir / "manifest.json"
        if not mf.exists():
            return {"ok": False, "error": f"Khong tim thay project '{project}'."}

        manifest = json.loads(mf.read_text(encoding="utf-8"))
        versions = manifest.get("versions", [])
        if len(versions) < 2 and to_version == 0:
            return {"ok": False, "error": "Chua co phien ban truoc de rollback."}

        target_ver = to_version if to_version > 0 else versions[-2]["version"]
        entry = next((v for v in versions if v["version"] == target_ver), None)
        if not entry:
            return {"ok": False, "error": f"Khong tim thay phien ban v{target_ver} trong project '{project}'."}

        src_file = pdir / entry["file"]
        latest_file = Path(manifest["latest_file"])
        if not src_file.exists():
            return {"ok": False, "error": f"File phien ban khong ton tai: {src_file}"}

        bak = latest_file.with_name(latest_file.name + ".before_rollback.bak")
        if latest_file.exists():
            shutil.copy2(latest_file, bak)
        shutil.copy2(src_file, latest_file)

        changelog = pdir / "CHANGELOG.md"
        with changelog.open("a", encoding="utf-8") as fp:
            fp.write(f"## Rollback ({_now_iso()}) -> quay ve `v{target_ver}` (`{entry['file']}`)\n\n")

        return {
            "ok": True,
            "project": project,
            "rolled_back_to": target_ver,
            "active_file": str(latest_file.resolve()),
            "backup_of_previous": str(bak.resolve()),
            "note": f"Da khoi phuc {latest_file.name} ve noi dung phien ban v{target_ver}.",
        }

    def package(self, project: str, include_only_passed: bool = False) -> Dict[str, Any]:
        """Dong goi du an thanh thu muc dist gom .lsp + load_all.lsp + README.md."""
        pdir = self._project_dir(project)
        mf = pdir / "manifest.json"
        if not mf.exists():
            return {"ok": False, "error": f"Khong tim thay project '{project}'."}

        manifest = json.loads(mf.read_text(encoding="utf-8"))
        latest_path = Path(manifest.get("latest_file", ""))
        if not latest_path.exists():
            return {"ok": False, "error": f"Khong tim thay file moi nhat cua project '{project}'."}

        last_v = manifest["versions"][-1] if manifest.get("versions") else {}
        if include_only_passed and last_v.get("test_status") != "passed":
            return {
                "ok": False,
                "error": (
                    f"Phien ban moi nhat v{last_v.get('version')} chua dat test "
                    f"(status={last_v.get('test_status')}). Hay test truoc hoac tat include_only_passed."
                ),
            }

        bundle_dir = DIST_DIR / f"{manifest['project']}_v{manifest['latest_version']}"
        bundle_dir.mkdir(parents=True, exist_ok=True)

        dst_lsp = bundle_dir / latest_path.name
        shutil.copy2(latest_path, dst_lsp)

        loader = bundle_dir / "load_all.lsp"
        loader.write_text(
            f";; Auto-loader cho goi {manifest['project']} v{manifest['latest_version']}\n"
            f"(load \"{latest_path.name}\")\n"
            f"(princ \"\\nDa nap goi {manifest['project']} v{manifest['latest_version']}.\")\n"
            "(princ)\n",
            encoding="utf-8",
        )

        cmds = ", ".join(last_v.get("commands", [])) or "N/A"
        readme = bundle_dir / "README.md"
        readme.write_text(
            f"# {manifest['project']} (v{manifest['latest_version']})\n\n"
            f"- **Ngay dong goi**: {_now_iso()}\n"
            f"- **Trang thai test**: {last_v.get('test_badge', '⏳')} `{last_v.get('test_status', 'untested')}`\n"
            f"- **Dong bo XDATA PIPE3_DRAW**: `{last_v.get('xdata_sync_status', 'not_applicable')}`\n"
            f"- **File chinh**: `{latest_path.name}`\n"
            f"- **Danh sach lenh**: `{cmds}`\n\n"
            "## Cach nap vao AutoCAD / ZWCAD\n"
            "1. Go lenh `APPLOAD`.\n"
            f"2. Chon file `{latest_path.name}` -> bam **Load**.\n"
            "3. Muon tu dong nap moi lan mo CAD: bam **Contents...** trong muc **Startup Suite** va them file nay vao.\n\n"
            "## Lich su phien ban\n"
            + "\n".join(
                f"- **v{v['version']}** ({v['saved_at']}) {v.get('test_badge', '⏳')} — {v['change_note']}"
                for v in manifest.get("versions", [])
            )
            + "\n",
            encoding="utf-8",
        )

        return {
            "ok": True,
            "bundle_dir": str(bundle_dir.resolve()),
            "files": [str(dst_lsp.resolve()), str(loader.resolve()), str(readme.resolve())],
            "commands": last_v.get("commands", []),
        }


# ============================================================================
# DANG KY TOAN BO AUTOLISP STUDIO VAO FASTMCP
# ============================================================================

def register_autolisp_studio(
    mcp: Any,
    bridge: Any = None,
    default_cad: str = "auto",
    trusted_tmp_dir: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Khoi tao va dang ky toan bo 5 module cua AutoLISP Studio vao FastMCP `mcp`.
    Giu nguyen ten 5 tool loi (info, get_selection, lisp_check, lisp_save, lisp_test)
    va bo sung cac tool Studio (kb_search, kb_save_snippet, lisp_compose,
    lisp_explain, lisp_refactor, lisp_guard, lisp_rollback, lisp_history, lisp_package).
    """
    rt = RuntimeBridge(
        external_bridge=bridge,
        default_cad=default_cad,
        trusted_tmp_dir=trusted_tmp_dir,
    )
    kb = KnowledgeBase(KB_DIR)
    validator = Validator()
    composer = Composer(kb=kb, bridge=rt, validator=validator)
    pm = ProjectManager(bridge=rt, validator=validator)

    # --- MODULE E: RUNTIME BRIDGE ---

    @mcp.tool()
    def info(target_cad: str = "auto") -> Dict[str, Any]:
        """Doc thong tin moi truong AutoCAD/ZWCAD dang mo + thong ke kho AutoLISP Studio."""
        env = rt.get_environment_info(target_cad=target_cad)
        env["studio"] = {
            "templates_count": len(kb.load_templates()),
            "snippets_count": len(kb.load_snippets()),
            "projects_count": pm.history().get("projects_count", 0),
        }
        return env

    @mcp.tool()
    def get_selection(
        limit: int = 50,
        include_xdata: bool = True,
        target_cad: str = "auto",
    ) -> Dict[str, Any]:
        """Doc doi tuong dang chon trong AutoCAD/ZWCAD + giai ma XDATA PIPE3_DRAW + goi y ssget."""
        return rt.get_selection(limit=limit, include_xdata=include_xdata, target_cad=target_cad)

    # --- MODULE A: KNOWLEDGE BASE ---

    @mcp.tool()
    def kb_search(query: str = "", top_k: int = 5) -> Dict[str, Any]:
        """Tim va goi y template + snippet AutoLISP phu hop (tu dong uu tien XDATA cho ong/fitting)."""
        return kb.search(query=query, top_k=top_k)

    @mcp.tool()
    def kb_save_snippet(
        snippet_id: str,
        title: str,
        code: str,
        description: str = "",
        tags: Optional[List[str]] = None,
        overwrite: bool = True,
    ) -> Dict[str, Any]:
        """Luu snippet tai su dung moi vao Knowledge Base sau khi hoan thanh lenh."""
        return kb.save_snippet(
            snippet_id=snippet_id,
            title=title,
            code=code,
            description=description,
            tags=tags,
            overwrite=overwrite,
        )

    # --- MODULE B: COMPOSER ---

    @mcp.tool()
    def lisp_compose(
        command_name: str,
        description: str,
        template_id: str = "",
        snippet_ids: Optional[List[str]] = None,
        use_selection_context: bool = True,
        force_pipe_xdata: bool = False,
        author: str = DEFAULT_AUTHOR,
        target_cad: str = "auto",
    ) -> Dict[str, Any]:
        """Sinh khung ma AutoLISP hoan chinh (tu dong bat ghi dong bo XDATA PIPE3_DRAW neu ve ong/fitting)."""
        return composer.compose(
            command_name=command_name,
            description=description,
            template_id=template_id,
            snippet_ids=snippet_ids,
            use_selection_context=use_selection_context,
            force_pipe_xdata=force_pipe_xdata,
            author=author,
            target_cad=target_cad,
        )

    @mcp.tool()
    def lisp_explain(code: str) -> Dict[str, Any]:
        """Phan tich AST va giai thich cau truc ma AutoLISP cu/nguoi khac viet."""
        return composer.explain(code=code)

    @mcp.tool()
    def lisp_refactor(code: str, apply_safe_fixes: bool = True) -> Dict[str, Any]:
        """De xuat va tu dong refactor an toan (gom setq trung, canh bao repeat/command trong loop/global)."""
        return composer.refactor(code=code, apply_safe_fixes=apply_safe_fixes)

    # --- MODULE C: VALIDATOR ---

    @mcp.tool()
    def lisp_check(code: str, require_pipe_xdata: bool = False) -> Dict[str, Any]:
        """Kiem tra tinh: ngoac, bien cuc bo, *error*, UNDO, OSMODE, ZWCAD, dong bo XDATA PIPE3_DRAW, rui ro va danger."""
        return validator.check(code=code, require_pipe_xdata=require_pipe_xdata)

    @mcp.tool()
    def lisp_guard(
        code: str,
        wrap_body_catch: bool = False,
        inject_pipe_xdata: bool = False,
    ) -> Dict[str, Any]:
        """Tu dong boc bao ve: (vl-load-com), *error*, UndoMark, OSMODE, (princ) va tuy chon chen ham XDATA PIPE3_DRAW."""
        return validator.auto_guard(
            code=code,
            wrap_body_catch=wrap_body_catch,
            inject_pipe_xdata=inject_pipe_xdata,
        )

    # --- MODULE D: PROJECT MANAGER ---

    @mcp.tool()
    def lisp_save(
        code: str,
        filename: str = "",
        path: str = "",
        project: str = "",
        change_note: str = "",
        overwrite: bool = False,
        allow_danger: bool = False,
        versioned: bool = True,
    ) -> Dict[str, Any]:
        """Luu file .lsp co version (CMD_v1.lsp, _v2.lsp...) + tu sinh CHANGELOG.md + .bak."""
        return pm.save(
            code=code,
            filename=filename,
            path=path,
            project=project,
            change_note=change_note,
            overwrite=overwrite,
            allow_danger=allow_danger,
            versioned=versioned,
        )

    @mcp.tool()
    def lisp_test(
        path: str,
        run: str = "",
        allow_danger: bool = False,
        timeout_sec: float = 15.0,
        target_cad: str = "auto",
    ) -> Dict[str, Any]:
        """Nap & chay thu file .lsp tren BAN VE NHAP trong (AutoCAD/ZWCAD) va ghi ket qua ✅/❌."""
        return pm.test(
            path=path,
            run=run,
            allow_danger=allow_danger,
            timeout_sec=timeout_sec,
            target_cad=target_cad,
        )

    @mcp.tool()
    def lisp_rollback(project: str, to_version: int = 0) -> Dict[str, Any]:
        """Quay ve phien ban truoc (hoac phien ban vN chi dinh) khi test that bai."""
        return pm.rollback(project=project, to_version=to_version)

    @mcp.tool()
    def lisp_history(project: str = "") -> Dict[str, Any]:
        """Xem danh sach project hoac lich su phien ban + trang thai test ✅/❌ cua 1 project."""
        return pm.history(project=project)

    @mcp.tool()
    def lisp_package(project: str, include_only_passed: bool = False) -> Dict[str, Any]:
        """Dong goi project thanh thu muc dist gom .lsp + load_all.lsp + README.md."""
        return pm.package(project=project, include_only_passed=include_only_passed)

    return {"runtime": rt, "kb": kb, "validator": validator, "composer": composer, "pm": pm}


if __name__ == "__main__":
    # Cho phep chay doc lap nhu 1 MCP server rieng neu can test nhanh
    try:
        from mcp.server.fastmcp import FastMCP
    except ImportError:
        raise SystemExit("Can cai dat goi `mcp` (FastMCP) de chay truc tiep server.")
    _mcp = FastMCP("autolisp-studio")
    register_autolisp_studio(_mcp)
    _mcp.run()
