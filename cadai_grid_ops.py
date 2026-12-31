"""
cadai_grid_ops.py - Nhận diện hệ lưới trục kết cấu (Grid / Axis) và tính tọa độ vẽ theo trục cho Cad AI Connect.
Hỗ trợ AutoCAD & ZWCAD:
  1. Nhận diện từ Block ký hiệu trục có thuộc tính ATTRIB (VD: '축열기호' trên 'AA-AXIS-BUBL', 'GRID*', 'AXIS*', 'TRUC*').
  2. Nhận diện từ Vòng tròn (CIRCLE) + Chữ (TEXT/MTEXT) nằm bên trong vòng tròn.
  3. Fallback từ hàng/cột TEXT/MTEXT thẳng hàng trên các layer trục (*AXIS*, *GRID*, *TRUC*, *BUBL*).
  4. Tự động phân loại:
     - Trục X (vertical grid lines, VD: 1, 2, 3... xếp thành hàng ngang): xác định tọa độ X cố định, chiếu dọc theo phương Y.
     - Trục Y (horizontal grid lines, VD: K, J, I, H... xếp thành cột dọc): xác định tọa độ Y cố định, chiếu dọc theo phương X.
  5. Tính tọa độ chính xác theo yêu cầu thực tế của kỹ sư:
     VD: "từ trục 1 ra 500 về phía trục 2 và từ trục K 2000 về phía trục J"
     -> Tự xác định chiều từ 1->2 (+X) và từ K->J (-Y) rồi trả về [X, Y, Z] chính xác đến từng mm.
"""
from __future__ import annotations

import math
import re
import unicodedata
from collections import defaultdict
from typing import Any, Dict, List, Optional, Tuple


# Các từ ngắn không phải tên trục kết cấu
_NON_GRID_TOKENS = {
    "DN", "OK", "UP", "NO", "ST", "ND", "RD", "TH", "FL", "EL", "SL", "CL",
    "MM", "CM", "EA", "PC", "EQ", "ID", "OD", "IN", "TO", "OF", "ON", "OR",
    "AT", "BY", "DO", "SO", "VS", "DR", "WP", "VP", "SW", "RW", "CW", "HW",
    "CD", "FH", "SP", "VA", "AC", "DC", "HV", "LV", "MV", "TV", "PC", "WC",
    "TYP", "REF", "MAX", "MIN", "BOP", "COP", "FFL", "SSL", "TOS", "BOS",
    "PCS", "SET", "NOS", "AVG", "DIA", "RAD", "THK", "QTY", "ALL", "END",
    "TOP", "BOT", "MID", "EXT", "INT", "OLD", "NEW", "ADD", "DEL", "FIX",
    "PPR", "PVC", "SGP", "GAL", "BOX", "FAN", "AHU", "FCU", "VAV", "DDC",
    "CHW", "CWS", "CWR", "HWS", "HWR", "GAS", "AIR", "VAC", "PCCC", "HDPE",
}


def _strip_accents(s: str) -> str:
    s = str(s or "").replace("đ", "d").replace("Đ", "D")
    return "".join(
        ch for ch in unicodedata.normalize("NFD", s)
        if unicodedata.category(ch) != "Mn"
    )


def normalize_grid_label(raw: str) -> str:
    """Chuẩn hóa tên trục người dùng truyền vào: 'Trục 1' -> '1', 'axis K' -> 'K', ' 12 ' -> '12'."""
    s = _strip_accents(str(raw or "")).strip().upper()
    s = re.sub(r"^(?:TRUC|AXIS|GRID|LINE|T)\s*[-:.]?\s*", "", s)
    s = re.sub(r"\s+", "", s)
    return s


def is_valid_grid_label(text: str) -> bool:
    """Kiểm tra chuỗi có phải nhãn trục kết cấu hợp lệ (1..99, A..Z, AA, X1, Y2, 1A, 1', A') hay không."""
    s = str(text or "").strip().upper()
    if not s or len(s) > 5:
        return False
    if s in _NON_GRID_TOKENS:
        return False
    # Loại cỡ ống kiểu 15A, 32A, 65A, 100A hoặc D20, D110
    if re.match(r"^(?:15|20|25|32|40|50|65|80|100|125|150|200|250|300|350|400|500|600)A$", s):
        return False
    if re.match(r"^(?:DN|D|M)\d{1,3}$", s):
        return False
    # Chấp nhận: số (1..999, 1', 1/1), chữ cái (A..Z, AA..ZZ, A', A1, X1..X99, Y1..Y99), số+chữ nhỏ (1A, 2B)
    return bool(re.match(r"^(?:\d{1,3}(?:['\"]|/\d|[A-Z])?|[A-Z]{1,2}(?:['\"]|\d{1,2})?)$", s))


def _natural_label_key(lbl: str) -> Tuple[int, str, int, str]:
    m_num = re.match(r"^(\d+)(.*)$", lbl)
    if m_num:
        return (0, "", int(m_num.group(1)), m_num.group(2))
    m_al = re.match(r"^([A-Z]+)(\d*)(.*)$", lbl)
    if m_al:
        return (1, m_al.group(1), int(m_al.group(2)) if m_al.group(2) else 0, m_al.group(3))
    return (2, lbl, 0, "")


def _is_grid_layer(lay: str) -> bool:
    u = _strip_accents(lay).upper()
    return any(k in u for k in ("AXIS", "GRID", "TRUC", "BUBL", "BUBBLE", "COLUMN"))


def _cluster_1d(items: List[Dict[str, Any]], key: str, tol: float) -> List[List[Dict[str, Any]]]:
    """Gom các điểm có tọa độ `key` ('x' hoặc 'y') gần nhau trong phạm vi `tol`."""
    if not items:
        return []
    ordered = sorted(items, key=lambda d: d[key])
    clusters: List[List[Dict[str, Any]]] = [[ordered[0]]]
    for it in ordered[1:]:
        ref = clusters[-1][0][key]
        if abs(it[key] - ref) <= tol:
            clusters[-1].append(it)
        else:
            clusters.append([it])
    return clusters


def _snap_to_grid_line(
    coord_val: float,
    orientation: str,
    grid_lines: List[Dict[str, Any]],
    tol: float = 150.0,
) -> float:
    """Nếu có đường trục LINE dài nằm sát tọa độ trục (<= tol), bắt chính xác vào đường trục đó."""
    best_val = coord_val
    best_err = tol
    for ln in grid_lines:
        x1, y1, x2, y2 = float(ln["x1"]), float(ln["y1"]), float(ln["x2"]), float(ln["y2"])
        dx, dy = abs(x2 - x1), abs(y2 - y1)
        if orientation == "VERTICAL":
            if dy >= 1000.0 and dx <= max(5.0, dy * 0.005):
                lx = 0.5 * (x1 + x2)
                err = abs(lx - coord_val)
                if err < best_err:
                    best_err = err
                    best_val = lx
        else:
            if dx >= 1000.0 and dy <= max(5.0, dx * 0.005):
                ly = 0.5 * (y1 + y2)
                err = abs(ly - coord_val)
                if err < best_err:
                    best_err = err
                    best_val = ly
    return best_val


def _extract_collinear_axes(
    candidates: List[Dict[str, Any]],
    row_tol: float = 200.0,
    min_per_line: int = 2,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Từ danh sách điểm bubble ứng viên ({label, x, y, lay, src, rot, ...}), tách thành:
      - vertical_items (các điểm xếp thành hàng ngang cùng Y -> tạo trục đứng X = const)
      - horizontal_items (các điểm xếp thành cột dọc cùng X -> tạo trục ngang Y = const)
    """
    # Xét gom theo hàng ngang (cùng Y) và cột dọc (cùng X)
    y_clusters = [c for c in _cluster_1d(candidates, "y", row_tol) if len({it["label"] for it in c}) >= min_per_line]
    x_clusters = [c for c in _cluster_1d(candidates, "x", row_tol) if len({it["label"] for it in c}) >= min_per_line]

    # Tính điểm độ dài cụm lớn nhất mà mỗi ứng viên thuộc về theo mỗi phương
    y_score: Dict[int, int] = {}
    for cl in y_clusters:
        n_uniq = len({it["label"] for it in cl})
        for it in cl:
            y_score[id(it)] = max(y_score.get(id(it), 0), n_uniq)

    x_score: Dict[int, int] = {}
    for cl in x_clusters:
        n_uniq = len({it["label"] for it in cl})
        for it in cl:
            x_score[id(it)] = max(x_score.get(id(it), 0), n_uniq)

    v_axes_raw: List[Dict[str, Any]] = []
    h_axes_raw: List[Dict[str, Any]] = []

    for it in candidates:
        ys = y_score.get(id(it), 0)
        xs = x_score.get(id(it), 0)
        if ys == 0 and xs == 0:
            continue
        if ys > xs:
            v_axes_raw.append(it)
        elif xs > ys:
            h_axes_raw.append(it)
        else:
            # Hòa -> ưu tiên theo góc xoay block nếu có (0/180 -> trục đứng, 90/270 -> trục ngang)
            rot = abs(float(it.get("rot", 0.0))) % 180.0
            if 45.0 <= rot <= 135.0:
                h_axes_raw.append(it)
            else:
                v_axes_raw.append(it)

    return v_axes_raw, h_axes_raw


def detect_grids(raw: Dict[str, Any]) -> Dict[str, Any]:
    """
    Nhận diện hệ lưới trục kết cấu từ JSON xuất bởi `(cadai:scan-grids out_path scope_layer)`.
    Trả về:
      - x_axes: danh sách trục đứng (xác định X cố định, sắp xếp X tăng dần từ trái sang phải)
      - y_axes: danh sách trục ngang (xác định Y cố định, sắp xếp Y giảm dần từ trên xuống dưới như mặt bằng)
      - axes_map: tra cứu nhanh theo tên trục chuẩn hóa
    """
    grid_lines = raw.get("lines", [])
    v_cands: List[Dict[str, Any]] = []
    h_cands: List[Dict[str, Any]] = []
    detection_sources: List[str] = []

    # ------------------------------------------------------------------
    # NGUỒN 1 (ƯU TIÊN CAO NHẤT): Block ký hiệu trục có thuộc tính ATTRIB
    # ------------------------------------------------------------------
    attrib_blocks = raw.get("attrib_blocks", [])
    by_blk_group: Dict[Tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
    for b in attrib_blocks:
        attrs = b.get("attrs", [])
        lbl = ""
        for a in attrs:
            val = str(a.get("val", "")).strip()
            if is_valid_grid_label(val):
                lbl = val.upper()
                break
        if not lbl:
            continue
        bname = str(b.get("name", ""))
        lay = str(b.get("lay", "0"))
        by_blk_group[(bname, lay)].append({
            "label": lbl,
            "x": float(b["x"]),
            "y": float(b["y"]),
            "rot": float(b.get("rot", 0.0)),
            "lay": lay,
            "block": bname,
            "src": f"Block({bname})",
        })

    # Chọn các nhóm block tạo thành lưới trục rõ ràng (>= 2 nhãn khác nhau thẳng hàng)
    for (bname, lay), grp in by_blk_group.items():
        if len({g["label"] for g in grp}) < 2:
            continue
        v_raw, h_raw = _extract_collinear_axes(grp, row_tol=250.0, min_per_line=2)
        if v_raw or h_raw:
            v_cands.extend(v_raw)
            h_cands.extend(h_raw)
            src_tag = f"ATTRIB Block '{bname}' trên layer '{lay}'"
            if src_tag not in detection_sources:
                detection_sources.append(src_tag)

    # ------------------------------------------------------------------
    # NGUỒN 2: Vòng tròn (CIRCLE) + Chữ (TEXT/MTEXT) nằm bên trong vòng tròn
    # (chạy khi Nguồn 1 chưa đủ cả 2 phương X & Y, hoặc bản vẽ vẽ trục bằng Circle+Text)
    # ------------------------------------------------------------------
    if not v_cands or not h_cands:
        circles = raw.get("circles", [])
        texts = [
            t for t in raw.get("texts", [])
            if is_valid_grid_label(t.get("text", ""))
        ]
        circle_pairs: List[Dict[str, Any]] = []
        used_t = set()
        for ci in circles:
            r = float(ci.get("r", 0.0))
            if r < 10.0:
                continue
            cx, cy = float(ci["cx"]), float(ci["cy"])
            best_t = None
            best_d = r * 1.35
            for ti, t in enumerate(texts):
                if ti in used_t:
                    continue
                d = math.hypot(float(t["x"]) - cx, float(t["y"]) - cy)
                if d <= best_d:
                    best_d = d
                    best_t = (ti, t)
            if best_t is not None:
                ti, t = best_t
                used_t.add(ti)
                circle_pairs.append({
                    "label": str(t["text"]).strip().upper(),
                    "x": cx,
                    "y": cy,
                    "r": r,
                    "rot": 0.0,
                    "lay": str(ci.get("lay", t.get("lay", "0"))),
                    "src": "Circle+Text",
                })
        if len(circle_pairs) >= 2:
            # Gom theo bán kính vòng tròn tương đương (±20%)
            rad_groups: List[List[Dict[str, Any]]] = []
            for cp in sorted(circle_pairs, key=lambda d: d["r"]):
                if not rad_groups or abs(cp["r"] - rad_groups[-1][0]["r"]) > rad_groups[-1][0]["r"] * 0.25:
                    rad_groups.append([cp])
                else:
                    rad_groups[-1].append(cp)
            for rg in rad_groups:
                if len({g["label"] for g in rg}) < 2:
                    continue
                tol_r = max(250.0, rg[0]["r"] * 0.5)
                vr, hr = _extract_collinear_axes(rg, row_tol=tol_r, min_per_line=2)
                if vr and not v_cands:
                    v_cands.extend(vr)
                    detection_sources.append(f"Circle+Text (R≈{rg[0]['r']:.0f}, layer '{rg[0]['lay']}')")
                if hr and not h_cands:
                    h_cands.extend(hr)
                    if not any("Circle+Text" in s for s in detection_sources):
                        detection_sources.append(f"Circle+Text (R≈{rg[0]['r']:.0f}, layer '{rg[0]['lay']}')")

    # ------------------------------------------------------------------
    # NGUỒN 3 (FALLBACK): Hàng/cột TEXT thẳng hàng trên layer trục (*AXIS*, *GRID*, *TRUC*)
    # ------------------------------------------------------------------
    if not v_cands or not h_cands:
        grid_lay_texts = [
            {
                "label": str(t["text"]).strip().upper(),
                "x": float(t["x"]),
                "y": float(t["y"]),
                "rot": 0.0,
                "lay": str(t.get("lay", "0")),
                "src": f"Text({t.get('lay', '0')})",
            }
            for t in raw.get("texts", [])
            if _is_grid_layer(t.get("lay", "")) and is_valid_grid_label(t.get("text", ""))
        ]
        if len(grid_lay_texts) >= 3:
            vr, hr = _extract_collinear_axes(grid_lay_texts, row_tol=250.0, min_per_line=3)
            if vr and not v_cands:
                v_cands.extend(vr)
                detection_sources.append("Text thẳng hàng trên layer trục (X)")
            if hr and not h_cands:
                h_cands.extend(hr)
                detection_sources.append("Text thẳng hàng trên layer trục (Y)")

    # ------------------------------------------------------------------
    # HỢP NHẤT TRÙNG NHÃN (2 đầu trục trên/dưới hoặc trái/phải) & BẮT ĐƯỜNG TRỤC
    # ------------------------------------------------------------------
    def _merge_axes(items: List[Dict[str, Any]], orientation: str) -> List[Dict[str, Any]]:
        by_lbl: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        for it in items:
            by_lbl[it["label"]].append(it)
        out: List[Dict[str, Any]] = []
        for lbl, grp in by_lbl.items():
            if orientation == "VERTICAL":
                raw_coord = sum(g["x"] for g in grp) / len(grp)
                snapped = _snap_to_grid_line(raw_coord, "VERTICAL", grid_lines, tol=120.0)
                ys = [g["y"] for g in grp]
                out.append({
                    "label": lbl,
                    "orientation": "VERTICAL",
                    "coord_axis": "X",
                    "value": round(snapped, 2),
                    "bubble_count": len(grp),
                    "bubble_y_range": [round(min(ys), 2), round(max(ys), 2)],
                    "layer": grp[0]["lay"],
                    "source": grp[0]["src"],
                })
            else:
                raw_coord = sum(g["y"] for g in grp) / len(grp)
                snapped = _snap_to_grid_line(raw_coord, "HORIZONTAL", grid_lines, tol=120.0)
                xs = [g["x"] for g in grp]
                out.append({
                    "label": lbl,
                    "orientation": "HORIZONTAL",
                    "coord_axis": "Y",
                    "value": round(snapped, 2),
                    "bubble_count": len(grp),
                    "bubble_x_range": [round(min(xs), 2), round(max(xs), 2)],
                    "layer": grp[0]["lay"],
                    "source": grp[0]["src"],
                })
        if orientation == "VERTICAL":
            out.sort(key=lambda a: a["value"])  # trái -> phải (X tăng dần)
        else:
            out.sort(key=lambda a: a["value"], reverse=True)  # trên -> dưới (Y giảm dần, đúng chiều K->J->I->...->A)
        for i, ax in enumerate(out):
            if i + 1 < len(out):
                ax["next_axis"] = out[i + 1]["label"]
                ax["spacing_to_next"] = round(abs(out[i + 1]["value"] - ax["value"]), 2)
        return out

    x_axes = _merge_axes(v_cands, "VERTICAL")
    y_axes = _merge_axes(h_cands, "HORIZONTAL")

    # Cảnh báo nếu không nhận diện được
    warnings: List[str] = []
    if not x_axes:
        warnings.append("Chưa nhận diện được nhóm trục đứng (X-axes). Kiểm tra layer/block ký hiệu trục.")
    if not y_axes:
        warnings.append("Chưa nhận diện được nhóm trục ngang (Y-axes). Kiểm tra layer/block ký hiệu trục.")

    return {
        "meta": raw.get("meta", {}),
        "detection_sources": detection_sources,
        "x_axes_count": len(x_axes),
        "y_axes_count": len(y_axes),
        "x_axes": x_axes,
        "y_axes": y_axes,
        "x_span_total": round(abs(x_axes[-1]["value"] - x_axes[0]["value"]), 2) if len(x_axes) >= 2 else 0.0,
        "y_span_total": round(abs(y_axes[0]["value"] - y_axes[-1]["value"]), 2) if len(y_axes) >= 2 else 0.0,
        "warnings": warnings,
    }


def _resolve_axis_offset(
    axis_val: float,
    offset: float,
    toward: str,
    same_dir_axes: Dict[str, float],
    coord_axis: str,
) -> Tuple[float, str]:
    """
    Tính tọa độ dịch chuyển từ `axis_val` một khoảng `offset` theo hướng `toward`:
      - `toward` có thể là tên 1 trục khác cùng phương (VD: '2', 'J') -> tự tính dấu hướng (+1 hoặc -1)!
      - hoặc từ khóa hướng: '+', '-', 'phai'/'right', 'trai'/'left', 'len'/'up'/'tren', 'xuong'/'down'/'duoi'.
      - nếu `toward` trống: cộng trực tiếp `axis_val + offset`.
    """
    off = float(offset or 0.0)
    if abs(off) < 1e-9:
        return round(axis_val, 3), "đúng tim trục"

    tw_raw = _strip_accents(str(toward or "")).strip().upper()
    if not tw_raw:
        res = round(axis_val + off, 3)
        return res, f"{axis_val:.2f} {off:+.2f} = {res:.2f}"

    # 1. Kiểm tra từ khóa hướng tường minh
    pos_kw = {"+", "POS", "RIGHT", "PHAI", "EAST", "DONG"} if coord_axis == "X" else {"+", "POS", "UP", "LEN", "TREN", "NORTH", "BAC"}
    neg_kw = {"-", "NEG", "LEFT", "TRAI", "WEST", "TAY"} if coord_axis == "X" else {"-", "NEG", "DOWN", "XUONG", "DUOI", "SOUTH", "NAM"}
    if tw_raw in pos_kw:
        res = round(axis_val + abs(off), 3)
        return res, f"+{abs(off):.1f} ({toward}) -> {res:.2f}"
    if tw_raw in neg_kw:
        res = round(axis_val - abs(off), 3)
        return res, f"-{abs(off):.1f} ({toward}) -> {res:.2f}"

    # 2. Kiểm tra tên trục mục tiêu
    tw_lbl = normalize_grid_label(toward)
    if tw_lbl in same_dir_axes:
        target_val = same_dir_axes[tw_lbl]
        if abs(target_val - axis_val) < 1e-6:
            raise ValueError(f"Trục hướng tới '{tw_lbl}' trùng vị trí với trục gốc.")
        sgn = 1.0 if target_val > axis_val else -1.0
        res = round(axis_val + sgn * abs(off), 3)
        dir_str = f"+{coord_axis}" if sgn > 0 else f"-{coord_axis}"
        return res, f"về phía trục {tw_lbl} ({dir_str} {abs(off):.1f}mm) -> {res:.2f}"

    avail = ", ".join(same_dir_axes.keys())
    raise ValueError(f"Không tìm thấy trục hướng tới '{toward}' trong nhóm trục {coord_axis} (hiện có: {avail}).")


def resolve_grid_point(
    grids: Dict[str, Any],
    x_axis: str,
    y_axis: str,
    x_offset: float = 0.0,
    x_toward: str = "",
    y_offset: float = 0.0,
    y_toward: str = "",
    z: float = 0.0,
) -> Dict[str, Any]:
    """
    Tính tọa độ [X, Y, Z] chính xác từ giao 2 trục kết cấu + khoảng cách dịch chuyển về phía trục lân cận.
    Tự động hoán đổi thông minh nếu người dùng/AI truyền ngược thứ tự x_axis và y_axis!
    """
    x_map = {a["label"].upper(): float(a["value"]) for a in grids.get("x_axes", [])}
    y_map = {a["label"].upper(): float(a["value"]) for a in grids.get("y_axes", [])}

    ax1 = normalize_grid_label(x_axis)
    ax2 = normalize_grid_label(y_axis)

    # Tự nhận diện đúng phương kể cả khi truyền ngược (VD: x_axis="K", y_axis="1")
    if ax1 in x_map and ax2 in y_map:
        rx_lbl, rx_off, rx_tw = ax1, x_offset, x_toward
        ry_lbl, ry_off, ry_tw = ax2, y_offset, y_toward
    elif ax1 in y_map and ax2 in x_map:
        rx_lbl, rx_off, rx_tw = ax2, y_offset, y_toward
        ry_lbl, ry_off, ry_tw = ax1, x_offset, x_toward
    else:
        missing = []
        if ax1 not in x_map and ax1 not in y_map:
            missing.append(f"'{x_axis}'")
        if ax2 not in x_map and ax2 not in y_map:
            missing.append(f"'{y_axis}'")
        if not missing:
            raise ValueError(
                f"Cả hai trục '{ax1}' và '{ax2}' đều nằm cùng một phương (không giao nhau). "
                f"Trục X: {list(x_map.keys())} | Trục Y: {list(y_map.keys())}"
            )
        raise ValueError(
            f"Không tìm thấy trục {', '.join(missing)}. "
            f"Trục đứng (X): {list(x_map.keys())} | Trục ngang (Y): {list(y_map.keys())}"
        )

    x_val, x_note = _resolve_axis_offset(x_map[rx_lbl], rx_off, rx_tw, x_map, "X")
    y_val, y_note = _resolve_axis_offset(y_map[ry_lbl], ry_off, ry_tw, y_map, "Y")
    z_val = round(float(z or 0.0), 3)

    return {
        "point": [x_val, y_val, z_val],
        "point_2d": [x_val, y_val],
        "x": x_val,
        "y": y_val,
        "z": z_val,
        "x_axis": rx_lbl,
        "x_base": x_map[rx_lbl],
        "x_detail": x_note,
        "y_axis": ry_lbl,
        "y_base": y_map[ry_lbl],
        "y_detail": y_note,
    }


def resolve_grid_path(
    grids: Dict[str, Any],
    waypoints: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Chuyển danh sách nhiều điểm theo hệ trục thành mảng tọa độ [[x1,y1], [x2,y2], ...] để vẽ ống/máng/polyline.
    Mỗi waypoint hỗ trợ:
      - Đầy đủ 2 trục: {"x_axis": "1", "x_offset": 500, "x_toward": "2", "y_axis": "K", "y_offset": 2000, "y_toward": "J"}
      - Hoặc dạng tự do axis1/axis2: {"axis1": "1", "offset1": 500, "toward1": "2", "axis2": "K", "offset2": 2000, "toward2": "J"}
      - Điểm tiếp theo chỉ đổi 1 trục (tự giữ trục còn lại của điểm trước): {"x_axis": "5", "x_offset": 0} hoặc {"y_axis": "H"}
      - Dịch tương đối từ điểm trước: {"dx": 3000, "dy": 0}
      - Tọa độ tuyệt đối trực tiếp: {"x": 1000, "y": 2000}
    """
    if not waypoints:
        raise ValueError("Danh sách waypoints trống.")

    x_map = {a["label"].upper(): float(a["value"]) for a in grids.get("x_axes", [])}
    y_map = {a["label"].upper(): float(a["value"]) for a in grids.get("y_axes", [])}

    resolved_pts: List[List[float]] = []
    details: List[Dict[str, Any]] = []
    prev_x: Optional[float] = None
    prev_y: Optional[float] = None

    for idx, wp in enumerate(waypoints, 1):
        # Cho phép dùng axis1/axis2 thay cho x_axis/y_axis
        xa = wp.get("x_axis") or wp.get("axis1") or ""
        xo = float(wp.get("x_offset", wp.get("offset1", 0.0)) or 0.0)
        xt = wp.get("x_toward") or wp.get("toward1") or ""
        ya = wp.get("y_axis") or wp.get("axis2") or ""
        yo = float(wp.get("y_offset", wp.get("offset2", 0.0)) or 0.0)
        yt = wp.get("y_toward") or wp.get("toward2") or ""

        if xa and ya:
            rp = resolve_grid_point(grids, xa, ya, xo, xt, yo, yt)
            cx, cy = rp["x"], rp["y"]
            note = f"Trục {rp['x_axis']} ({rp['x_detail']}), Trục {rp['y_axis']} ({rp['y_detail']})"
        elif xa or ya:
            # Chỉ truyền 1 trục -> tự nhận diện trục đó là X hay Y, giữ nguyên tọa độ kia từ điểm trước
            single_lbl = normalize_grid_label(xa or ya)
            single_off = xo if xa else yo
            single_tw = xt if xa else yt
            if single_lbl in x_map:
                if prev_y is None and wp.get("y") is None:
                    raise ValueError(f"Điểm #{idx} chỉ có trục X '{single_lbl}' nhưng chưa có tọa độ Y trước đó.")
                cx, x_nt = _resolve_axis_offset(x_map[single_lbl], single_off, single_tw, x_map, "X")
                cy = float(wp["y"]) if wp.get("y") is not None else float(prev_y)
                note = f"Trục {single_lbl} ({x_nt}), giữ Y={cy:.2f}"
            elif single_lbl in y_map:
                if prev_x is None and wp.get("x") is None:
                    raise ValueError(f"Điểm #{idx} chỉ có trục Y '{single_lbl}' nhưng chưa có tọa độ X trước đó.")
                cy, y_nt = _resolve_axis_offset(y_map[single_lbl], single_off, single_tw, y_map, "Y")
                cx = float(wp["x"]) if wp.get("x") is not None else float(prev_x)
                note = f"Giữ X={cx:.2f}, Trục {single_lbl} ({y_nt})"
            else:
                raise ValueError(f"Điểm #{idx}: không tìm thấy trục '{single_lbl}'.")
        elif "dx" in wp or "dy" in wp:
            if prev_x is None or prev_y is None:
                raise ValueError(f"Điểm #{idx} dùng dịch tương đối dx/dy nhưng chưa có điểm gốc trước đó.")
            dx = float(wp.get("dx", 0.0) or 0.0)
            dy = float(wp.get("dy", 0.0) or 0.0)
            cx, cy = round(prev_x + dx, 3), round(prev_y + dy, 3)
            note = f"Dịch tương đối ({dx:+.1f}, {dy:+.1f}) -> ({cx:.2f}, {cy:.2f})"
        elif "x" in wp and "y" in wp:
            cx, cy = round(float(wp["x"]), 3), round(float(wp["y"]), 3)
            note = f"Tọa độ trực tiếp ({cx:.2f}, {cy:.2f})"
        else:
            raise ValueError(f"Điểm #{idx} không hợp lệ: {wp}")

        prev_x, prev_y = cx, cy
        resolved_pts.append([cx, cy])
        details.append({"index": idx, "point": [cx, cy], "detail": note})

    total_len = sum(
        math.hypot(resolved_pts[i + 1][0] - resolved_pts[i][0], resolved_pts[i + 1][1] - resolved_pts[i][1])
        for i in range(len(resolved_pts) - 1)
    )
    return {
        "count": len(resolved_pts),
        "points": resolved_pts,
        "total_length_mm": round(total_len, 2),
        "details": details,
    }
