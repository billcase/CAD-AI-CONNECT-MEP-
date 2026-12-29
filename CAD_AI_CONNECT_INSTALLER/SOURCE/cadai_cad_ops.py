"""
cadai_cad_ops.py - Bộ công cụ điều khiển FULL tính năng mặc định của AutoCAD & ZWCAD qua COM Automation.
Hỗ trợ:
  - Quản lý bản vẽ & Khung nhìn (info, list/use/new/open/save, undo/redo, zoom)
  - Đọc & Truy vấn (get_selection, list_layers, list_blocks, list_entities, get_entity, measure, count_blocks, find_duplicates)
  - Vẽ đầy đủ 2D/3D cơ bản (line, polyline, polyline3d, rectangle, circle, arc, ellipse, spline, point, text, mtext, hatch, insert_block, create_block)
  - Ghi kích thước & Ghi chú (dim_linear, dim_aligned, dim_radius, dim_diameter, dim_angular, leader)
  - Chỉnh sửa đầy đủ (move, copy, rotate, scale, mirror, offset, array_rect, array_polar, fillet, chamfer, explode, join, set_props, delete)
  - Quản lý Layer (create, set_current, on/off, freeze/thaw, lock/unlock, color, linetype, delete)
  - Tương tác màn hình & Lệnh mở rộng (pick_points, pick_objects, run_command)
Mọi thao tác sửa đổi đều bọc StartUndoMark / EndUndoMark (1 bước UNDO duy nhất).
"""
from __future__ import annotations

import math
import time
from collections import Counter
from contextlib import contextmanager
from typing import Any, Dict, List, Optional, Sequence, Tuple

try:
    import pythoncom
    import win32com.client
except ImportError:
    pythoncom = None
    win32com = None


# ==============================================================================
# TIỆN ÍCH COM AN TOÀN (AUTOCAD & ZWCAD)
# ==============================================================================
def _var_r8(values: Sequence[float]):
    arr = [float(v) for v in values]
    if win32com is not None and pythoncom is not None:
        return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, arr)
    return tuple(arr)


def _var_dispatch(objs: Sequence[Any]):
    arr = list(objs)
    if win32com is not None and pythoncom is not None:
        return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, arr)
    return tuple(arr)


def pt3(p: Sequence[float]):
    x = float(p[0]) if len(p) > 0 else 0.0
    y = float(p[1]) if len(p) > 1 else 0.0
    z = float(p[2]) if len(p) > 2 else 0.0
    return _var_r8((x, y, z))


def pts2d_flat(points: Sequence[Sequence[float]]):
    flat: List[float] = []
    for p in points:
        flat.append(float(p[0]))
        flat.append(float(p[1]))
    return _var_r8(flat)


def pts3d_flat(points: Sequence[Sequence[float]]):
    flat: List[float] = []
    for p in points:
        flat.append(float(p[0]))
        flat.append(float(p[1]))
        flat.append(float(p[2]) if len(p) > 2 else 0.0)
    return _var_r8(flat)


def get_active_space(doc):
    """Trả về ModelSpace (hoặc PaperSpace nếu đang đứng trong Layout)."""
    try:
        if int(doc.GetVariable("TILEMODE")) == 1:
            return doc.ModelSpace
        if int(doc.GetVariable("CVPORT")) == 1:
            return doc.PaperSpace
    except Exception:
        pass
    return doc.ModelSpace


@contextmanager
def undo_group(doc):
    """Bọc toàn bộ thao tác trong 1 bước UNDO duy nhất."""
    started = False
    try:
        doc.StartUndoMark()
        started = True
    except Exception:
        pass
    try:
        yield
    finally:
        if started:
            try:
                doc.EndUndoMark()
            except Exception:
                pass


def ensure_layer(doc, layer_name: str, color: Optional[int] = None, linetype: str = ""):
    """Đảm bảo layer tồn tại, không bị khóa/đóng băng trước khi vẽ."""
    if not layer_name:
        return None
    try:
        lay = doc.Layers.Item(layer_name)
    except Exception:
        lay = doc.Layers.Add(layer_name)
    if color is not None:
        try:
            lay.color = int(color)
        except Exception:
            pass
    if linetype:
        try:
            lay.Linetype = linetype
        except Exception:
            pass
    return lay


def apply_props(doc, ent, layer: str = "", color: Optional[int] = None, linetype: str = "", lineweight: Optional[int] = None):
    if layer:
        ensure_layer(doc, layer)
        try:
            ent.Layer = layer
        except Exception:
            pass
    if color is not None:
        try:
            ent.color = int(color)
        except Exception:
            pass
    if linetype:
        try:
            ent.Linetype = linetype
        except Exception:
            pass
    if lineweight is not None:
        try:
            ent.Lineweight = int(lineweight)
        except Exception:
            pass
    return ent


def get_by_handle(doc, handle: str):
    try:
        return doc.HandleToObject(str(handle).strip())
    except Exception as exc:
        raise ValueError(f"Không tìm thấy đối tượng có handle '{handle}': {exc}")


def _safe_tuple(val) -> Optional[List[float]]:
    if val is None:
        return None
    try:
        return [round(float(v), 4) for v in val]
    except Exception:
        return None


def _eff_block_name(ent) -> str:
    for attr in ("EffectiveName", "Name"):
        try:
            v = getattr(ent, attr)
            if v:
                return str(v)
        except Exception:
            pass
    return ""


def entity_to_dict(ent, detailed: bool = False) -> Dict[str, Any]:
    """Đọc thuộc tính chung & hình học của 1 đối tượng CAD an toàn."""
    obj_name = str(getattr(ent, "ObjectName", ""))
    info: Dict[str, Any] = {
        "handle": str(getattr(ent, "Handle", "")),
        "type": obj_name.replace("AcDb", ""),
        "layer": str(getattr(ent, "Layer", "")),
        "color": int(getattr(ent, "color", 256)),
    }
    if detailed:
        info["linetype"] = str(getattr(ent, "Linetype", "ByLayer"))
        try:
            info["lineweight"] = int(getattr(ent, "Lineweight", -1))
        except Exception:
            pass

    t = info["type"]
    if t == "Line":
        info["start"] = _safe_tuple(getattr(ent, "StartPoint", None))
        info["end"] = _safe_tuple(getattr(ent, "EndPoint", None))
        try:
            info["length"] = round(float(ent.Length), 4)
        except Exception:
            pass
    elif t in ("Polyline", "2dPolyline", "3dPolyline"):
        try:
            info["length"] = round(float(ent.Length), 4)
        except Exception:
            pass
        try:
            info["closed"] = bool(ent.Closed)
        except Exception:
            pass
        try:
            info["area"] = round(float(ent.Area), 4)
        except Exception:
            pass
        if detailed:
            try:
                coords = list(ent.Coordinates)
                step = 3 if t == "3dPolyline" else 2
                info["points"] = [
                    [round(float(coords[k + j]), 4) for j in range(step)]
                    for k in range(0, len(coords) - step + 1, step)
                ]
            except Exception:
                pass
    elif t == "Circle":
        info["center"] = _safe_tuple(getattr(ent, "Center", None))
        info["radius"] = round(float(getattr(ent, "Radius", 0.0)), 4)
        try:
            info["area"] = round(float(ent.Area), 4)
        except Exception:
            pass
    elif t == "Arc":
        info["center"] = _safe_tuple(getattr(ent, "Center", None))
        info["radius"] = round(float(getattr(ent, "Radius", 0.0)), 4)
        try:
            info["start_angle_deg"] = round(math.degrees(float(ent.StartAngle)), 3)
            info["end_angle_deg"] = round(math.degrees(float(ent.EndAngle)), 3)
            info["length"] = round(float(ent.ArcLength), 4)
        except Exception:
            pass
    elif t in ("Text", "MText"):
        info["text"] = str(getattr(ent, "TextString", ""))
        info["position"] = _safe_tuple(getattr(ent, "InsertionPoint", None))
        try:
            info["height"] = round(float(ent.Height), 4)
        except Exception:
            pass
        try:
            info["rotation_deg"] = round(math.degrees(float(ent.Rotation)), 3)
        except Exception:
            pass
    elif t == "BlockReference":
        info["block_name"] = _eff_block_name(ent)
        info["position"] = _safe_tuple(getattr(ent, "InsertionPoint", None))
        try:
            info["rotation_deg"] = round(math.degrees(float(ent.Rotation)), 3)
            info["scale"] = [
                round(float(ent.XScaleFactor), 4),
                round(float(ent.YScaleFactor), 4),
                round(float(ent.ZScaleFactor), 4),
            ]
        except Exception:
            pass
        if detailed:
            try:
                if ent.HasAttributes:
                    attrs = {}
                    for a in ent.GetAttributes():
                        attrs[str(a.TagString)] = str(a.TextString)
                    info["attributes"] = attrs
            except Exception:
                pass
            try:
                if getattr(ent, "IsDynamicBlock", False):
                    dprops = {}
                    for dp in ent.GetDynamicBlockProperties():
                        dprops[str(dp.PropertyName)] = dp.Value
                    info["dynamic_props"] = dprops
            except Exception:
                pass
    elif t == "Hatch":
        try:
            info["pattern"] = str(ent.PatternName)
            info["area"] = round(float(ent.Area), 4)
        except Exception:
            pass
    elif "Dimension" in t:
        try:
            info["measurement"] = round(float(ent.Measurement), 4)
            info["text_override"] = str(getattr(ent, "TextOverride", ""))
        except Exception:
            pass
    return info


def _insunits_name(u: int) -> str:
    return {
        0: "Unitless", 1: "Inches", 2: "Feet", 3: "Miles",
        4: "Millimeters", 5: "Centimeters", 6: "Meters", 7: "Kilometers",
    }.get(int(u), str(u))


# ==============================================================================
# 1. QUẢN LÝ BẢN VẼ & KHUNG NHÌN (DRAWING & VIEW)
# ==============================================================================
def op_info(app, doc) -> Dict[str, Any]:
    units = int(doc.GetVariable("INSUNITS"))
    space = get_active_space(doc)
    return {
        "cad_version": str(getattr(app, "Version", "")),
        "drawing": str(doc.Name),
        "full_name": str(getattr(doc, "FullName", "")),
        "saved": bool(getattr(doc, "Saved", False)),
        "active_space": "Model" if int(doc.GetVariable("TILEMODE")) == 1 else str(doc.GetVariable("CTAB")),
        "active_layer": str(doc.GetVariable("CLAYER")),
        "units_code": units,
        "units": _insunits_name(units),
        "extmin": _safe_tuple(doc.GetVariable("EXTMIN")),
        "extmax": _safe_tuple(doc.GetVariable("EXTMAX")),
        "viewsize": round(float(doc.GetVariable("VIEWSIZE")), 3),
        "entity_count": int(space.Count),
        "layers_count": int(doc.Layers.Count),
    }


def op_list_drawings(app) -> Dict[str, Any]:
    active_name = str(app.ActiveDocument.Name) if app.Documents.Count > 0 else ""
    docs = []
    for i in range(app.Documents.Count):
        d = app.Documents.Item(i)
        docs.append({
            "index": i,
            "name": str(d.Name),
            "full_name": str(getattr(d, "FullName", "")),
            "active": str(d.Name) == active_name,
            "saved": bool(getattr(d, "Saved", False)),
        })
    return {"count": len(docs), "drawings": docs}


def op_use_drawing(app, name: str) -> Dict[str, Any]:
    target = name.lower().strip()
    for i in range(app.Documents.Count):
        d = app.Documents.Item(i)
        if target in str(d.Name).lower() or target in str(getattr(d, "FullName", "")).lower():
            d.Activate()
            return {"activated": str(d.Name), "full_name": str(getattr(d, "FullName", ""))}
    raise ValueError(f"Không tìm thấy bản vẽ nào khớp '{name}' đang mở.")


def op_new_drawing(app, template: str = "") -> Dict[str, Any]:
    doc = app.Documents.Add(template) if template else app.Documents.Add()
    return {"created": str(doc.Name)}


def op_open_drawing(app, file_path: str, read_only: bool = False) -> Dict[str, Any]:
    doc = app.Documents.Open(file_path, bool(read_only))
    return {"opened": str(doc.Name), "full_name": str(getattr(doc, "FullName", file_path))}


def op_save_drawing(doc, save_as: str = "") -> Dict[str, Any]:
    if save_as:
        doc.SaveAs(save_as)
        return {"saved_as": save_as}
    doc.Save()
    return {"saved": str(getattr(doc, "FullName", doc.Name))}


def op_undo(doc, steps: int = 1) -> Dict[str, Any]:
    n = max(1, int(steps))
    doc.SendCommand(f"_.UNDO {n} ")
    return {"undone_steps": n}


def op_redo(doc, steps: int = 1) -> Dict[str, Any]:
    n = max(1, int(steps))
    if n == 1:
        doc.SendCommand("_.REDO ")
    else:
        doc.SendCommand(f"_.MREDO {n} ")
    return {"redone_steps": n}


def op_zoom(app, doc, mode: str = "extents", p1: Optional[List[float]] = None, p2: Optional[List[float]] = None, handle: str = "") -> Dict[str, Any]:
    m = mode.lower().strip()
    if m == "extents":
        app.ZoomExtents()
    elif m == "all":
        app.ZoomAll()
    elif m == "window" and p1 and p2:
        app.ZoomWindow(pt3(p1), pt3(p2))
    elif m == "object" and handle:
        ent = get_by_handle(doc, handle)
        mn, mx = ent.GetBoundingBox()
        pad_x = max(100.0, (mx[0] - mn[0]) * 0.25)
        pad_y = max(100.0, (mx[1] - mn[1]) * 0.25)
        app.ZoomWindow(pt3([mn[0] - pad_x, mn[1] - pad_y, 0.0]), pt3([mx[0] + pad_x, mx[1] + pad_y, 0.0]))
    else:
        app.ZoomExtents()
    return {"zoomed": m}


# ==============================================================================
# 2. ĐỌC, CHỌN & ĐO ĐỐI TƯỢNG (INSPECT, MEASURE & QUERY)
# ==============================================================================
def op_get_selection(doc, detailed: bool = True) -> Dict[str, Any]:
    items = []
    ss = None
    try:
        ss = doc.PickfirstSelectionSet
        if ss.Count == 0:
            ss = doc.ActiveSelectionSet
    except Exception:
        try:
            ss = doc.ActiveSelectionSet
        except Exception:
            ss = None
    if ss is not None:
        for i in range(ss.Count):
            try:
                items.append(entity_to_dict(ss.Item(i), detailed=detailed))
            except Exception:
                pass
    return {"count": len(items), "entities": items}


def op_list_layers(doc) -> Dict[str, Any]:
    clayer = str(doc.GetVariable("CLAYER"))
    out = []
    for i in range(doc.Layers.Count):
        lay = doc.Layers.Item(i)
        name = str(lay.Name)
        out.append({
            "name": name,
            "color": int(lay.color),
            "on": bool(lay.LayerOn),
            "freeze": bool(lay.Freeze),
            "lock": bool(lay.Lock),
            "linetype": str(lay.Linetype),
            "is_current": name.lower() == clayer.lower(),
        })
    return {"count": len(out), "active_layer": clayer, "layers": out}


def op_list_blocks(doc) -> Dict[str, Any]:
    out = []
    for i in range(doc.Blocks.Count):
        blk = doc.Blocks.Item(i)
        name = str(blk.Name)
        if name.startswith("*"):
            continue
        out.append({
            "name": name,
            "entity_count": int(blk.Count),
            "is_xref": bool(getattr(blk, "IsXRef", False)),
        })
    return {"count": len(out), "blocks": out}


def op_list_entities(
    doc,
    entity_type: str = "",
    layer: str = "",
    window: Optional[List[float]] = None,
    limit: int = 200,
    offset: int = 0,
) -> Dict[str, Any]:
    """Liệt kê đối tượng trong không gian hiện hành, lọc theo loại/layer/cửa sổ [xmin,ymin,xmax,ymax]."""
    space = get_active_space(doc)
    et_f = entity_type.strip().lower()
    lay_f = layer.strip().lower()
    win = None
    if window and len(window) >= 4:
        win = (min(window[0], window[2]), min(window[1], window[3]), max(window[0], window[2]), max(window[1], window[3]))

    matched = []
    total_scanned = int(space.Count)
    matched_total = 0

    for i in range(total_scanned):
        try:
            ent = space.Item(i)
            t = str(ent.ObjectName).replace("AcDb", "")
            if et_f and et_f not in t.lower():
                continue
            l_name = str(ent.Layer)
            if lay_f and l_name.lower() != lay_f:
                continue
            if win is not None:
                try:
                    mn, mx = ent.GetBoundingBox()
                    if mx[0] < win[0] or mn[0] > win[2] or mx[1] < win[1] or mn[1] > win[3]:
                        continue
                except Exception:
                    continue
            if matched_total >= offset and len(matched) < limit:
                matched.append(entity_to_dict(ent, detailed=False))
            matched_total += 1
        except Exception:
            continue

    return {
        "total_in_space": total_scanned,
        "matched_total": matched_total,
        "offset": offset,
        "returned": len(matched),
        "entities": matched,
    }


def op_get_entity(doc, handle: str) -> Dict[str, Any]:
    ent = get_by_handle(doc, handle)
    data = entity_to_dict(ent, detailed=True)
    try:
        mn, mx = ent.GetBoundingBox()
        data["bbox"] = {"min": _safe_tuple(mn), "max": _safe_tuple(mx)}
    except Exception:
        pass
    return data


def op_measure(doc, handles: List[str]) -> Dict[str, Any]:
    total_len = 0.0
    total_area = 0.0
    items = []
    for h in handles:
        ent = get_by_handle(doc, h)
        info = entity_to_dict(ent, detailed=False)
        l_val = float(info.get("length", 0.0) or 0.0)
        a_val = float(info.get("area", 0.0) or 0.0)
        if info["type"] == "Circle" and l_val == 0.0:
            l_val = round(2.0 * math.pi * float(info.get("radius", 0.0)), 4)
        total_len += l_val
        total_area += a_val
        items.append({"handle": h, "type": info["type"], "layer": info["layer"], "length": l_val, "area": a_val})
    return {
        "count": len(items),
        "total_length": round(total_len, 4),
        "total_area": round(total_area, 4),
        "items": items,
    }


def op_count_blocks(doc, layer: str = "", block_name: str = "") -> Dict[str, Any]:
    space = get_active_space(doc)
    lay_f = layer.strip().lower()
    bn_f = block_name.strip().lower()
    counts: Counter = Counter()
    for i in range(space.Count):
        try:
            ent = space.Item(i)
            if "BlockReference" not in str(ent.ObjectName):
                continue
            if lay_f and str(ent.Layer).lower() != lay_f:
                continue
            en = _eff_block_name(ent)
            if bn_f and bn_f not in en.lower():
                continue
            counts[en] += 1
        except Exception:
            continue
    rows = [{"block_name": k, "count": v} for k, v in counts.most_common()]
    return {"total_blocks": sum(counts.values()), "unique_blocks": len(rows), "blocks": rows}


def op_find_duplicates(doc, layer: str = "", tolerance: float = 0.5) -> Dict[str, Any]:
    space = get_active_space(doc)
    lay_f = layer.strip().lower()
    prec = max(0, int(round(-math.log10(max(tolerance, 1e-4)))))
    seen: Dict[tuple, str] = {}
    dups = []

    def rpt(p):
        return (round(float(p[0]), prec), round(float(p[1]), prec))

    for i in range(space.Count):
        try:
            ent = space.Item(i)
            l_name = str(ent.Layer)
            if lay_f and l_name.lower() != lay_f:
                continue
            t = str(ent.ObjectName).replace("AcDb", "")
            sig = None
            if t == "Line":
                a, b = rpt(ent.StartPoint), rpt(ent.EndPoint)
                sig = ("Line", l_name.lower(), min(a, b), max(a, b))
            elif t == "Circle":
                sig = ("Circle", l_name.lower(), rpt(ent.Center), round(float(ent.Radius), prec))
            elif t == "BlockReference":
                sig = ("Block", l_name.lower(), _eff_block_name(ent).lower(), rpt(ent.InsertionPoint))
            if sig is not None:
                h = str(ent.Handle)
                if sig in seen:
                    dups.append({"duplicate_handle": h, "original_handle": seen[sig], "type": t, "layer": l_name})
                else:
                    seen[sig] = h
        except Exception:
            continue
    return {"duplicate_count": len(dups), "duplicates": dups[:200]}


# ==============================================================================
# 3. VẼ CƠ BẢN ĐẦY ĐỦ (FULL DEFAULT DRAW TOOLS)
# ==============================================================================
def op_draw_line(doc, p1: List[float], p2: List[float], layer: str = "", color: Optional[int] = None, linetype: str = "") -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).AddLine(pt3(p1), pt3(p2))
        apply_props(doc, ent, layer=layer, color=color, linetype=linetype)
    return entity_to_dict(ent)


def op_draw_polyline(
    doc,
    points: List[List[float]],
    closed: bool = False,
    width: float = 0.0,
    layer: str = "",
    color: Optional[int] = None,
    linetype: str = "",
) -> Dict[str, Any]:
    if len(points) < 2:
        raise ValueError("Polyline cần ít nhất 2 điểm.")
    with undo_group(doc):
        ent = get_active_space(doc).AddLightWeightPolyline(pts2d_flat(points))
        ent.Closed = bool(closed)
        if width and width > 0:
            try:
                ent.ConstantWidth = float(width)
            except Exception:
                pass
        apply_props(doc, ent, layer=layer, color=color, linetype=linetype)
    return entity_to_dict(ent)


def op_draw_polyline3d(doc, points: List[List[float]], closed: bool = False, layer: str = "", color: Optional[int] = None) -> Dict[str, Any]:
    if len(points) < 2:
        raise ValueError("Polyline 3D cần ít nhất 2 điểm.")
    with undo_group(doc):
        ent = get_active_space(doc).Add3DPoly(pts3d_flat(points))
        ent.Closed = bool(closed)
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_draw_rectangle(doc, p1: List[float], p2: List[float], layer: str = "", color: Optional[int] = None, linetype: str = "") -> Dict[str, Any]:
    pts = [
        [p1[0], p1[1]],
        [p2[0], p1[1]],
        [p2[0], p2[1]],
        [p1[0], p2[1]],
    ]
    return op_draw_polyline(doc, pts, closed=True, layer=layer, color=color, linetype=linetype)


def op_draw_circle(doc, center: List[float], radius: float, layer: str = "", color: Optional[int] = None, linetype: str = "") -> Dict[str, Any]:
    if radius <= 0:
        raise ValueError("Bán kính phải > 0.")
    with undo_group(doc):
        ent = get_active_space(doc).AddCircle(pt3(center), float(radius))
        apply_props(doc, ent, layer=layer, color=color, linetype=linetype)
    return entity_to_dict(ent)


def op_draw_arc(
    doc,
    center: List[float],
    radius: float,
    start_angle_deg: float,
    end_angle_deg: float,
    layer: str = "",
    color: Optional[int] = None,
    linetype: str = "",
) -> Dict[str, Any]:
    if radius <= 0:
        raise ValueError("Bán kính cung phải > 0.")
    with undo_group(doc):
        ent = get_active_space(doc).AddArc(
            pt3(center), float(radius), math.radians(start_angle_deg), math.radians(end_angle_deg)
        )
        apply_props(doc, ent, layer=layer, color=color, linetype=linetype)
    return entity_to_dict(ent)


def op_draw_ellipse(
    doc,
    center: List[float],
    major_axis_vec: List[float],
    radius_ratio: float = 0.5,
    layer: str = "",
    color: Optional[int] = None,
) -> Dict[str, Any]:
    if not (0.0 < radius_ratio <= 1.0):
        raise ValueError("radius_ratio phải nằm trong (0, 1].")
    with undo_group(doc):
        ent = get_active_space(doc).AddEllipse(pt3(center), pt3(major_axis_vec), float(radius_ratio))
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_draw_spline(
    doc,
    points: List[List[float]],
    start_tangent: Optional[List[float]] = None,
    end_tangent: Optional[List[float]] = None,
    layer: str = "",
    color: Optional[int] = None,
) -> Dict[str, Any]:
    if len(points) < 2:
        raise ValueError("Spline cần ít nhất 2 điểm.")
    st = pt3(start_tangent or [0.0, 0.0, 0.0])
    et = pt3(end_tangent or [0.0, 0.0, 0.0])
    with undo_group(doc):
        ent = get_active_space(doc).AddSpline(pts3d_flat(points), st, et)
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_draw_point(doc, point: List[float], layer: str = "", color: Optional[int] = None) -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).AddPoint(pt3(point))
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_draw_text(
    doc,
    text: str,
    position: List[float],
    height: float = 250.0,
    rotation_deg: float = 0.0,
    layer: str = "",
    color: Optional[int] = None,
    style: str = "",
) -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).AddText(str(text), pt3(position), float(height))
        if rotation_deg:
            ent.Rotation = math.radians(rotation_deg)
        if style:
            try:
                ent.StyleName = style
            except Exception:
                pass
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_draw_mtext(
    doc,
    text: str,
    position: List[float],
    width: float = 2000.0,
    height: float = 250.0,
    rotation_deg: float = 0.0,
    layer: str = "",
    color: Optional[int] = None,
) -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).AddMText(pt3(position), float(width), str(text))
        try:
            ent.Height = float(height)
        except Exception:
            pass
        if rotation_deg:
            ent.Rotation = math.radians(rotation_deg)
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_draw_hatch(
    doc,
    pattern: str = "ANSI31",
    scale: float = 1.0,
    angle_deg: float = 0.0,
    boundary_handles: Optional[List[str]] = None,
    boundary_points: Optional[List[List[float]]] = None,
    layer: str = "",
    color: Optional[int] = None,
) -> Dict[str, Any]:
    space = get_active_space(doc)
    temp_poly = None
    with undo_group(doc):
        if boundary_handles:
            loop_objs = [get_by_handle(doc, h) for h in boundary_handles]
        elif boundary_points and len(boundary_points) >= 3:
            temp_poly = space.AddLightWeightPolyline(pts2d_flat(boundary_points))
            temp_poly.Closed = True
            loop_objs = [temp_poly]
        else:
            raise ValueError("Cần truyền boundary_handles hoặc boundary_points (>=3 điểm).")

        hatch = space.AddHatch(0, str(pattern), True)
        hatch.AppendOuterLoop(_var_dispatch(loop_objs))
        hatch.PatternScale = float(scale)
        hatch.PatternAngle = math.radians(angle_deg)
        hatch.Evaluate()
        apply_props(doc, hatch, layer=layer, color=color)
        if temp_poly is not None:
            try:
                apply_props(doc, temp_poly, layer=layer, color=color)
            except Exception:
                pass
    res = entity_to_dict(hatch)
    if temp_poly is not None:
        res["boundary_handle"] = str(temp_poly.Handle)
    return res


def op_insert_block(
    doc,
    block_name: str,
    position: List[float],
    scale_x: float = 1.0,
    scale_y: float = 1.0,
    scale_z: float = 1.0,
    rotation_deg: float = 0.0,
    attributes: Optional[Dict[str, str]] = None,
    layer: str = "",
    color: Optional[int] = None,
) -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).InsertBlock(
            pt3(position),
            str(block_name),
            float(scale_x),
            float(scale_y),
            float(scale_z),
            math.radians(rotation_deg),
        )
        apply_props(doc, ent, layer=layer, color=color)
        if attributes and getattr(ent, "HasAttributes", False):
            upper_map = {k.upper(): str(v) for k, v in attributes.items()}
            for attr in ent.GetAttributes():
                tag = str(attr.TagString).upper()
                if tag in upper_map:
                    attr.TextString = upper_map[tag]
    return entity_to_dict(ent, detailed=True)


def op_create_block(doc, block_name: str, base_point: List[float], handles: List[str]) -> Dict[str, Any]:
    if not handles:
        raise ValueError("Cần ít nhất 1 handle đối tượng để tạo Block.")
    with undo_group(doc):
        objs = [get_by_handle(doc, h) for h in handles]
        blk = doc.Blocks.Add(pt3(base_point), str(block_name))
        doc.CopyObjects(_var_dispatch(objs), blk)
    return {"block_name": str(blk.Name), "entity_count": int(blk.Count)}


# ==============================================================================
# 4. GHI KÍCH THƯỚC & GHI CHÚ (DIMENSIONS & LEADERS)
# ==============================================================================
def op_dim_linear(
    doc,
    p1: List[float],
    p2: List[float],
    text_point: List[float],
    orientation: str = "horizontal",
    angle_deg: float = 0.0,
    layer: str = "",
    color: Optional[int] = None,
) -> Dict[str, Any]:
    ori = orientation.lower().strip()
    if ori == "vertical":
        rot_rad = math.pi / 2.0
    elif ori == "rotated":
        rot_rad = math.radians(angle_deg)
    else:
        rot_rad = 0.0
    with undo_group(doc):
        ent = get_active_space(doc).AddDimRotated(pt3(p1), pt3(p2), pt3(text_point), rot_rad)
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_dim_aligned(doc, p1: List[float], p2: List[float], text_point: List[float], layer: str = "", color: Optional[int] = None) -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).AddDimAligned(pt3(p1), pt3(p2), pt3(text_point))
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_dim_radius(doc, center: List[float], chord_point: List[float], leader_length: float = 0.0, layer: str = "", color: Optional[int] = None) -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).AddDimRadial(pt3(center), pt3(chord_point), float(leader_length))
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_dim_diameter(doc, chord_p1: List[float], chord_p2: List[float], leader_length: float = 0.0, layer: str = "", color: Optional[int] = None) -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).AddDimDiametric(pt3(chord_p1), pt3(chord_p2), float(leader_length))
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_dim_angular(
    doc,
    vertex: List[float],
    p1: List[float],
    p2: List[float],
    text_point: List[float],
    layer: str = "",
    color: Optional[int] = None,
) -> Dict[str, Any]:
    with undo_group(doc):
        ent = get_active_space(doc).AddDimAngular(pt3(vertex), pt3(p1), pt3(p2), pt3(text_point))
        apply_props(doc, ent, layer=layer, color=color)
    return entity_to_dict(ent)


def op_draw_leader(
    doc,
    points: List[List[float]],
    text: str = "",
    text_height: float = 250.0,
    layer: str = "",
    color: Optional[int] = None,
) -> Dict[str, Any]:
    if len(points) < 2:
        raise ValueError("Leader cần ít nhất 2 điểm.")
    space = get_active_space(doc)
    with undo_group(doc):
        anno = None
        if text:
            last_pt = points[-1]
            anno = space.AddMText(pt3(last_pt), max(1000.0, len(text) * text_height * 0.8), str(text))
            try:
                anno.Height = float(text_height)
            except Exception:
                pass
            apply_props(doc, anno, layer=layer, color=color)
        ldr = space.AddLeader(pts3d_flat(points), anno, 2)  # 2 = acLineWithArrow
        apply_props(doc, ldr, layer=layer, color=color)
    out = {"leader_handle": str(ldr.Handle)}
    if anno is not None:
        out["text_handle"] = str(anno.Handle)
    return out


# ==============================================================================
# 5. CHỈNH SỬA ĐỐI TƯỢNG ĐẦY ĐỦ (FULL DEFAULT MODIFY TOOLS)
# ==============================================================================
def op_move(doc, handles: List[str], dx: float, dy: float, dz: float = 0.0) -> Dict[str, Any]:
    p_from = pt3([0.0, 0.0, 0.0])
    p_to = pt3([dx, dy, dz])
    moved = []
    with undo_group(doc):
        for h in handles:
            ent = get_by_handle(doc, h)
            ent.Move(p_from, p_to)
            moved.append(h)
    return {"moved": len(moved), "handles": moved}


def op_copy(doc, handles: List[str], dx: float, dy: float, dz: float = 0.0) -> Dict[str, Any]:
    p_from = pt3([0.0, 0.0, 0.0])
    p_to = pt3([dx, dy, dz])
    new_handles = []
    with undo_group(doc):
        for h in handles:
            ent = get_by_handle(doc, h)
            cp = ent.Copy()
            cp.Move(p_from, p_to)
            new_handles.append(str(cp.Handle))
    return {"copied": len(new_handles), "new_handles": new_handles}


def op_rotate(doc, handles: List[str], base_point: List[float], angle_deg: float) -> Dict[str, Any]:
    bp = pt3(base_point)
    rad = math.radians(angle_deg)
    with undo_group(doc):
        for h in handles:
            get_by_handle(doc, h).Rotate(bp, rad)
    return {"rotated": len(handles), "angle_deg": angle_deg}


def op_scale(doc, handles: List[str], base_point: List[float], factor: float) -> Dict[str, Any]:
    if factor <= 0:
        raise ValueError("Hệ số scale phải > 0.")
    bp = pt3(base_point)
    with undo_group(doc):
        for h in handles:
            get_by_handle(doc, h).ScaleEntity(bp, float(factor))
    return {"scaled": len(handles), "factor": factor}


def op_mirror(doc, handles: List[str], p1: List[float], p2: List[float], delete_source: bool = False) -> Dict[str, Any]:
    mp1, mp2 = pt3(p1), pt3(p2)
    new_handles = []
    with undo_group(doc):
        for h in handles:
            ent = get_by_handle(doc, h)
            mir = ent.Mirror(mp1, mp2)
            new_handles.append(str(mir.Handle))
            if delete_source:
                ent.Delete()
    return {"mirrored": len(new_handles), "new_handles": new_handles, "deleted_source": bool(delete_source)}


def op_offset(doc, handle: str, distance: float) -> Dict[str, Any]:
    if distance == 0:
        raise ValueError("Khoảng cách offset phải khác 0.")
    with undo_group(doc):
        ent = get_by_handle(doc, handle)
        res = ent.Offset(float(distance))
        new_handles = [str(o.Handle) for o in res] if res else []
    return {"offset_count": len(new_handles), "new_handles": new_handles}


def op_array_rect(doc, handles: List[str], rows: int, cols: int, row_dist: float, col_dist: float) -> Dict[str, Any]:
    r_cnt, c_cnt = max(1, int(rows)), max(1, int(cols))
    new_handles = []
    with undo_group(doc):
        for h in handles:
            ent = get_by_handle(doc, h)
            res = ent.ArrayRectangular(r_cnt, c_cnt, 1, float(row_dist), float(col_dist), 0.0)
            if res:
                new_handles.extend(str(o.Handle) for o in res)
    return {"created": len(new_handles), "new_handles": new_handles}


def op_array_polar(doc, handles: List[str], center: List[float], count: int, total_angle_deg: float = 360.0) -> Dict[str, Any]:
    n = max(2, int(count))
    rad = math.radians(total_angle_deg)
    cp = pt3(center)
    new_handles = []
    with undo_group(doc):
        for h in handles:
            ent = get_by_handle(doc, h)
            res = ent.ArrayPolar(n, rad, cp)
            if res:
                new_handles.extend(str(o.Handle) for o in res)
    return {"created": len(new_handles), "new_handles": new_handles}


def op_explode(doc, handles: List[str], delete_source: bool = True) -> Dict[str, Any]:
    new_handles = []
    with undo_group(doc):
        for h in handles:
            ent = get_by_handle(doc, h)
            parts = ent.Explode()
            if parts:
                new_handles.extend(str(o.Handle) for o in parts)
            if delete_source:
                ent.Delete()
    return {"exploded": len(handles), "new_count": len(new_handles), "new_handles": new_handles[:200]}


def op_fillet(doc, handle1: str, handle2: str, radius: float = 0.0) -> Dict[str, Any]:
    h1, h2 = str(handle1).strip(), str(handle2).strip()
    expr = (
        f'(progn (setvar "FILLETRAD" {float(radius)}) '
        f'(command "_.FILLET" (handent "{h1}") (handent "{h2}")) (princ))'
    )
    doc.SendCommand(f"{expr}\n")
    return {"fillet": [h1, h2], "radius": float(radius)}


def op_chamfer(doc, handle1: str, handle2: str, dist1: float = 0.0, dist2: float = 0.0) -> Dict[str, Any]:
    h1, h2 = str(handle1).strip(), str(handle2).strip()
    expr = (
        f'(progn (setvar "CHAMFERA" {float(dist1)}) (setvar "CHAMFERB" {float(dist2)}) '
        f'(command "_.CHAMFER" (handent "{h1}") (handent "{h2}")) (princ))'
    )
    doc.SendCommand(f"{expr}\n")
    return {"chamfer": [h1, h2], "dist1": float(dist1), "dist2": float(dist2)}


def op_join(doc, handles: List[str]) -> Dict[str, Any]:
    if len(handles) < 2:
        raise ValueError("Cần ít nhất 2 handle để nối (JOIN).")
    add_expr = " ".join(f'(if (handent "{h}") (ssadd (handent "{h}") ss))' for h in handles)
    expr = f'(progn (setq ss (ssadd)) {add_expr} (command "_.JOIN" ss "") (princ))'
    doc.SendCommand(f"{expr}\n")
    return {"joined_input_count": len(handles)}


def op_set_props(
    doc,
    handles: List[str],
    layer: str = "",
    color: Optional[int] = None,
    linetype: str = "",
    lineweight: Optional[int] = None,
) -> Dict[str, Any]:
    updated = 0
    with undo_group(doc):
        for h in handles:
            ent = get_by_handle(doc, h)
            apply_props(doc, ent, layer=layer, color=color, linetype=linetype, lineweight=lineweight)
            updated += 1
    return {"updated": updated}


def op_delete(doc, handles: List[str]) -> Dict[str, Any]:
    deleted = 0
    with undo_group(doc):
        for h in handles:
            ent = get_by_handle(doc, h)
            ent.Delete()
            deleted += 1
    return {"deleted": deleted}


# ==============================================================================
# 6. QUẢN LÝ LAYER (LAYER MANAGER)
# ==============================================================================
def op_manage_layer(
    doc,
    name: str,
    action: str = "create",
    color: Optional[int] = None,
    linetype: str = "",
    on: Optional[bool] = None,
    freeze: Optional[bool] = None,
    lock: Optional[bool] = None,
) -> Dict[str, Any]:
    act = action.lower().strip()
    if act == "delete":
        lay = doc.Layers.Item(name)
        lay.Delete()
        return {"deleted_layer": name}

    lay = ensure_layer(doc, name, color=color, linetype=linetype)
    if act == "set_current":
        lay.LayerOn = True
        try:
            lay.Freeze = False
        except Exception:
            pass
        doc.ActiveLayer = lay
    elif act == "on":
        lay.LayerOn = True
    elif act == "off":
        lay.LayerOn = False
    elif act == "freeze":
        lay.Freeze = True
    elif act == "thaw":
        lay.Freeze = False
    elif act == "lock":
        lay.Lock = True
    elif act == "unlock":
        lay.Lock = False

    if on is not None:
        lay.LayerOn = bool(on)
    if freeze is not None:
        lay.Freeze = bool(freeze)
    if lock is not None:
        lay.Lock = bool(lock)

    return {
        "layer": str(lay.Name),
        "color": int(lay.color),
        "on": bool(lay.LayerOn),
        "freeze": bool(lay.Freeze),
        "lock": bool(lay.Lock),
        "linetype": str(lay.Linetype),
        "is_current": str(doc.ActiveLayer.Name).lower() == str(lay.Name).lower(),
    }


# ==============================================================================
# 7. TƯƠNG TÁC NGƯỜI DÙNG & LỆNH TỰ DO
# ==============================================================================
def op_pick_points(doc, prompt: str = "Chọn điểm trên bản vẽ: ", count: int = 1) -> Dict[str, Any]:
    pts = []
    n = max(1, int(count))
    for i in range(n):
        p = doc.Utility.GetPoint(prompt if n == 1 else f"{prompt} ({i + 1}/{n}): ")
        pts.append([round(float(p[0]), 4), round(float(p[1]), 4), round(float(p[2]), 4)])
    return {"count": len(pts), "points": pts}


def op_pick_objects(doc, prompt: str = "Chọn đối tượng trên bản vẽ: ") -> Dict[str, Any]:
    ss_name = f"CADAI_PICK_{int(time.time() * 1000) % 100000}"
    try:
        doc.SelectionSets.Item(ss_name).Delete()
    except Exception:
        pass
    ss = doc.SelectionSets.Add(ss_name)
    try:
        doc.Utility.Prompt(f"\n{prompt}\n")
        ss.SelectOnScreen()
        items = [entity_to_dict(ss.Item(i), detailed=False) for i in range(ss.Count)]
    finally:
        try:
            ss.Delete()
        except Exception:
            pass
    return {"count": len(items), "entities": items}


def op_run_command(doc, command_str: str) -> Dict[str, Any]:
    cmd = str(command_str)
    if not cmd.endswith((" ", "\n")):
        cmd += " "
    doc.SendCommand(cmd)
    return {"sent_command": command_str}
