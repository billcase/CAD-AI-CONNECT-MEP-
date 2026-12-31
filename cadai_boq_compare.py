"""
cadai_boq_compare.py - Đọc bản BOQ đang mở trên Microsoft Excel (hoặc file .xlsx/.csv)
và so sánh tự động với khối lượng CAD AI Connect bóc từ bản vẽ.
"""
from __future__ import annotations

import csv
import os
import re
import unicodedata
from collections import defaultdict
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import pythoncom
    import win32com.client
except ImportError:
    pythoncom = None
    win32com = None


def _strip_accents(s: str) -> str:
    s = str(s or "").replace("đ", "d").replace("Đ", "D")
    return "".join(
        ch for ch in unicodedata.normalize("NFD", s)
        if unicodedata.category(ch) != "Mn"
    )


def _norm_header(s: Any) -> str:
    return re.sub(r"\s+", " ", _strip_accents(str(s or "")).upper()).strip()


def _parse_number(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return None
    # Loại bỏ ký tự phân cách hàng nghìn nếu có (VD: 1,234.56 hoặc 1.234,56)
    s_clean = re.sub(r"[^\d.,+-]", "", s)
    if not s_clean:
        return None
    if "," in s_clean and "." in s_clean:
        if s_clean.rfind(",") > s_clean.rfind("."):
            s_clean = s_clean.replace(".", "").replace(",", ".")
        else:
            s_clean = s_clean.replace(",", "")
    elif "," in s_clean:
        # Nếu chỉ có 1 dấu phẩy và sau nó có 1-2 chữ số -> thập phân, ngược lại hàng nghìn
        parts = s_clean.split(",")
        if len(parts) == 2 and len(parts[1]) in (1, 2):
            s_clean = s_clean.replace(",", ".")
        else:
            s_clean = s_clean.replace(",", "")
    try:
        return float(s_clean)
    except ValueError:
        return None


def _normalize_size_token(text: str) -> str:
    """Chuẩn hóa kích thước từ chuỗi mô tả hoặc ô size về dạng đồng nhất để so khớp."""
    u = re.sub(r"[_/\\]+", " ", _strip_accents(text).upper())
    # Bỏ các con số góc 90/45 đi kèm cút/Y để tránh nhận nhầm 90 là DN90
    u_clean = re.sub(r"\b(?:CUT|ELB|ELBOW|Y|CHAC\s*Y|CONG|CO)\s*(?:90|45)\s*(?:DO)?\b", " ", u)
    # 1. Dạng ghép 2 size: DN65x32, D110x60, 65x32A, W500xW300
    m_pair = re.search(r"\b(DN|D|W)?\s*(\d{2,4})\s*[X*]\s*(DN|D|W)?\s*(\d{2,4})\s*A?\b", u_clean)
    if m_pair:
        pfx = m_pair.group(1) or m_pair.group(3) or "DN"
        n1, n2 = int(m_pair.group(2)), int(m_pair.group(4))
        if pfx == "W":
            return f"W{n1}xW{n2}" if n1 != n2 else f"W{n1}"
        if n1 == n2:
            return f"{pfx}{n1}"
        return f"{pfx}{max(n1, n2)}x{min(n1, n2)}"

    # 2. Dạng 1 size: DN100, D110, W500, 65A, Ø60
    m_w = re.search(r"\bW\s*[-:]?\s*(\d{2,4})\b", u_clean)
    if m_w:
        return f"W{int(m_w.group(1))}"
    m_dn = re.search(r"\bDN\s*[-:]?\s*(\d{2,4})\b", u_clean)
    if m_dn:
        return f"DN{int(m_dn.group(1))}"
    m_a = re.search(r"(?<![A-Z0-9])(\d{2,3})\s*A\b", u_clean)
    if m_a:
        return f"DN{int(m_a.group(1))}"
    m_d = re.search(r"\b(?:D|PHI|OD)\s*[-:]?\s*(\d{2,4})\b", u_clean)
    if m_d:
        val = int(m_d.group(1))
        if 15 <= val <= 1000:
            return f"D{val}"
    m_ty = re.search(r"\bM(\d{1,2})\b", u_clean)
    if m_ty:
        return f"M{int(m_ty.group(1))}"
    return ""


def _classify_item_category(desc: str) -> str:
    """Phân loại hạng mục MEP chi tiết (gồm đầy đủ 15+ loại van & khớp nối) từ mô tả tiếng Việt / tiếng Anh."""
    u = _norm_header(desc)
    if not u:
        return "OTHER"
    if any(k in u for k in ("KEP REN", "NIPPLE", "MANG SONG", "SOCKET")):
        return "NIPPLE"
    if any(k in u for k in ("SUCTION DIFFUSER", "KHOP LOC HUT", "LOC HUT")):
        return "SUCTION_DIFFUSER"
    if any(k in u for k in ("WATER HAMMER", "BUA NUOC", "CHONG BUA NUOC", "GIAM CHAN BUA NUOC")):
        return "WATER_HAMMER"
    if any(k in u for k in ("EXPANSION JOINT", "KHOP GIAN NO", "GIAN NO")):
        return "EXPANSION_JOINT"
    if any(k in u for k in ("FLEXIBLE", "FLEX JOINT", "KHOP NOI MEM", "KHOP CHONG RUNG", "CHONG RUNG")):
        if "RUBBER" in u or "CAO SU" in u: return "FLEX_JOINT_RUBBER"
        if "METAL" in u or "KIM LOAI" in u or "INOX" in u: return "FLEX_JOINT_METAL"
        if "VIBRATION" in u or "CHONG RUNG" in u: return "FLEX_JOINT_VIBRATION"
        if "F.J.B" in u or "FJB" in u: return "FLEX_JOINT_FJB"
        return "FLEX_JOINT"
    if any(k in u for k in ("Y STRAINER", "Y-STRAINER", "Y LOC", "LOC Y", "STRAINER")):
        if any(k in u for k in ("SCREW", "REN", "THREAD")): return "Y_STRAINER_SCREW"
        if any(k in u for k in ("FLANGE", "BICH")): return "Y_STRAINER_FLANGE"
        return "Y_STRAINER"
    if any(k in u for k in ("PRESSURE REDUCING", "VAN GIAM AP", "PRV")):
        return "VALVE_PRV"
    if any(k in u for k in ("RELIEF VALVE", "VAN XA AP", "VAN AN TOAN", "SAFETY VALVE")):
        return "VALVE_RELIEF"
    if any(k in u for k in ("SOLENOID", "VAN DIEN TU")):
        return "VALVE_SOLENOID"
    if any(k in u for k in ("2 WAY", "2-WAY", "TWO WAY", "VAN 2 NGA", "VAN DIEU KHIEN 2 NGA")):
        return "VALVE_2WAY"
    if any(k in u for k in ("FLOW VALVE", "FLOW CONTROL", "VAN LUU LUONG", "VAN CAN BANG")):
        return "VALVE_FLOW"
    if any(k in u for k in ("BUTTERFLY", "VAN BUOM")):
        if "GEAR" in u or "TAY QUAY" in u: return "VALVE_BUTTERFLY_GEAR"
        if "LEVER" in u or "TAY GAT" in u: return "VALVE_BUTTERFLY_LEVER"
        return "VALVE_BUTTERFLY"
    if any(k in u for k in ("CHECK VALVE", "VAN 1 CHIEU", "VAN MOT CHIEU")):
        if any(k in u for k in ("SCREW", "REN", "THREAD")): return "VALVE_CHECK_SCREW"
        if any(k in u for k in ("FLANGE", "BICH")): return "VALVE_CHECK_FLANGE"
        return "VALVE_CHECK"
    if any(k in u for k in ("GLOBE VALVE", "VAN CAU", "VAN HOI")):
        return "VALVE_GLOBE"
    if any(k in u for k in ("GATE VALVE", "VAN CONG", "VAN CUA")):
        return "VALVE_GATE"
    if any(k in u for k in ("BALL VALVE", "VAN BI")):
        return "VALVE_BALL"
    if any(k in u for k in ("VAN XA", "VAN KHOA", "VAN ", "VALVE")):
        return "VALVE"
    if any(k in u for k in ("MAT BICH", "BICH ", "FLANGE", "FLG")):
        return "FLANGE"
    if any(k in u for k in ("CHAC Y", "Y45", "Y 45", "CHECH BA")):
        return "Y45"
    if any(k in u for k in ("CON THU", "BAU GIAM", "GIAM ", "REDUCER")):
        return "REDUCER"
    if any(k in u for k in ("CHU THAP", "CROSS", "THAP ")):
        return "CROSS"
    if any(k in u for k in ("CUT 45", "CO 45", "LOI 45", "ELBOW 45", "ELBOW45", "CUT45")):
        return "ELBOW45"
    if any(k in u for k in ("CUT LEN", "ELBOW UP", "ELBOWUP")):
        return "ELBOWUP"
    if any(k in u for k in ("CUT XUONG", "ELBOW DOWN", "ELBOWDOWN")):
        return "ELBOWDOWN"
    if any(k in u for k in ("CUT 90", "CUT90", "CO 90", "ELBOW 90", "ELBOW90", "CUT ", "ELBOW")):
        return "ELBOW90"
    if any(k in u for k in ("NAP BIT", "NUT BIT", "CAP", "PLUG")):
        return "CAP"
    if re.search(r"\b(?:TE|TEE)\b", u):
        return "TEE"
    if any(k in u for k in ("HOP CHIA", "BOX_")):
        return "BOX"
    if any(k in u for k in ("THANG CAP", "MANG CAP", "MANG DIEN", "THANG/MANG", "LADDER", "TRAY", "TRUNK")):
        return "TRAY"
    if any(k in u for k in ("CONDUIT", "LUON DAY")):
        return "CONDUIT"
    if any(k in u for k in ("TY REN", "THREADED ROD")):
        return "ROD"
    if any(k in u for k in ("NO DAN", "ANCHOR")):
        return "ANCHOR"
    if any(k in u for k in ("GIA DO", "CUM TREO", "SUPPORT", "THEP HINH")):
        return "SUPPORT"
    if re.search(r"\b(?:ONG|PIPE)\b", u):
        return "PIPE"
    return "OTHER"


def _normalize_unit_and_qty(unit_str: str, qty: float) -> Tuple[str, float]:
    """Chuẩn hóa đơn vị về m hoặc Cái (tự quy đổi mm -> m)."""
    u = _norm_header(unit_str)
    if u in ("MM", "MILIMET", "MILLIMETER", "MILLIMETERS"):
        return "m", round(qty / 1000.0, 3)
    if u in ("CM",):
        return "m", round(qty / 100.0, 3)
    if u in ("M", "MD", "MET", "METRE", "METER", "METERS"):
        return "m", round(qty, 3)
    if u in ("BO", "SET", "SETS"):
        return "Bộ", round(qty, 2)
    if u in ("CAI", "CHIEC", "PCS", "EA", "EACH", "NOS", "NO", "PC"):
        return "Cái", round(qty, 2)
    return (str(unit_str).strip() or "Cái"), round(qty, 2)


def canonical_match_key(cat: str, size_str: str) -> Tuple[str, str]:
    """Khóa so khớp bất biến DN/D số học để ghép mượt giữa 'DN65' và 'D65' hoặc '65A'."""
    sz = _normalize_size_token(size_str)
    # Với ống thép vs nhựa, giữ nguyên tiền tố nếu có; nếu thiếu chuẩn hóa về số
    return (cat, sz)


# ==============================================================================
# ĐỌC BẢN BOQ TỪ MICROSOFT EXCEL ĐANG MỞ (COM) HOẶC TỪ FILE .XLSX / .CSV
# ==============================================================================
def _extract_rows_from_grid(grid: List[List[Any]], sheet_name: str = "") -> List[Dict[str, Any]]:
    """Tự động nhận diện hàng tiêu đề và trích xuất danh sách hạng mục BOQ từ mảng 2D."""
    header_row_idx = -1
    col_map: Dict[str, int] = {}

    desc_keys = ("MO TA", "TEN VAT TU", "HANG MUC", "VAT TU", "DESCRIPTION", "ITEM", "NOI DUNG", "TEN HANG MUC")
    size_keys = ("KICH THUOC", "SIZE", "QUY CACH", "DUONG KINH", "SPEC")
    unit_keys = ("DON VI", "DVT", "DV", "UNIT", "UOM")
    qty_keys = ("KL BAN VE", "KHOI LUONG", "SO LUONG", "SL / C.DAI", "SL/C.DAI", "QTY", "QUANTITY", "KL", "SL")

    for r_idx, row in enumerate(grid[:30]):
        found: Dict[str, int] = {}
        for c_idx, cell in enumerate(row):
            h = _norm_header(cell)
            if not h:
                continue
            if "desc" not in found and any(k in h for k in desc_keys) and "CHI TIET" not in h:
                found["desc"] = c_idx
            elif "size" not in found and any(k in h for k in size_keys):
                found["size"] = c_idx
            elif "unit" not in found and any(h == k or k in h for k in unit_keys):
                found["unit"] = c_idx
            elif "qty" not in found and any(k in h for k in qty_keys) and "DAT HANG" not in h:
                found["qty"] = c_idx
        if "desc" in found and "qty" in found:
            header_row_idx = r_idx
            col_map = found
            break

    if header_row_idx < 0:
        return []

    items: List[Dict[str, Any]] = []
    for r_idx in range(header_row_idx + 1, len(grid)):
        row = grid[r_idx]
        if not row or col_map["desc"] >= len(row) or col_map["qty"] >= len(row):
            continue
        desc = str(row[col_map["desc"]] or "").strip()
        if not desc:
            continue
        u_desc = _norm_header(desc)
        if any(skip in u_desc for skip in ("TONG CONG", "TOTAL", "CANH BAO", "GHI CHU")):
            continue
        qty_raw = _parse_number(row[col_map["qty"]])
        if qty_raw is None:
            continue
        size_raw = str(row[col_map["size"]] or "").strip() if ("size" in col_map and col_map["size"] < len(row)) else ""
        unit_raw = str(row[col_map["unit"]] or "").strip() if ("unit" in col_map and col_map["unit"] < len(row)) else ""

        combined = f"{desc} {size_raw}".strip()
        cat = _classify_item_category(combined)
        norm_sz = _normalize_size_token(size_raw) or _normalize_size_token(desc)
        unit_norm, qty_norm = _normalize_unit_and_qty(unit_raw, qty_raw)

        items.append({
            "sheet": sheet_name,
            "row": r_idx + 1,
            "raw_desc": desc,
            "raw_size": size_raw,
            "raw_unit": unit_raw,
            "raw_qty": qty_raw,
            "cat": cat,
            "norm_size": norm_sz,
            "unit": unit_norm,
            "qty": qty_norm,
        })
    return items


def read_open_excel_boq(sheet_name: str = "") -> Dict[str, Any]:
    """Đọc trực tiếp bản BOQ đang mở trên Microsoft Excel qua Windows COM."""
    if win32com is None:
        raise RuntimeError("Thiếu pywin32 để đọc Excel đang mở.")
    pythoncom.CoInitialize()
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
    except Exception as exc:
        raise RuntimeError(f"Không tìm thấy Microsoft Excel đang mở trên máy ({exc}).")

    if excel.Workbooks.Count == 0:
        raise RuntimeError("Microsoft Excel đang mở nhưng chưa mở file BOQ nào.")

    wb = excel.ActiveWorkbook
    wb_name = str(wb.Name)
    wb_path = str(getattr(wb, "FullName", wb_name))

    sheets_to_read = []
    if sheet_name:
        sheets_to_read.append(wb.Worksheets(sheet_name))
    else:
        for i in range(1, wb.Worksheets.Count + 1):
            ws = wb.Worksheets(i)
            sn = str(ws.Name)
            if _norm_header(sn) in ("DINH_MUC", "CANH_BAO_LOI", "SO_SANH_BOQ"):
                continue
            sheets_to_read.append(ws)

    all_items: List[Dict[str, Any]] = []
    sheet_names: List[str] = []
    for ws in sheets_to_read:
        sn = str(ws.Name)
        sheet_names.append(sn)
        used = ws.UsedRange
        vals = used.Value
        if not vals:
            continue
        if not isinstance(vals, tuple):
            grid = [[vals]]
        elif vals and not isinstance(vals[0], tuple):
            grid = [list(vals)]
        else:
            grid = [list(r) for r in vals]
        all_items.extend(_extract_rows_from_grid(grid, sheet_name=sn))

    return {
        "source_type": "ACTIVE_EXCEL",
        "workbook": wb_name,
        "path": wb_path,
        "sheets_scanned": sheet_names,
        "items_count": len(all_items),
        "items": all_items,
    }


def read_file_boq(file_path: str, sheet_name: str = "") -> Dict[str, Any]:
    """Đọc bản BOQ đối chiếu từ file .xlsx hoặc .csv trên ổ đĩa."""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Không tìm thấy file BOQ đối chiếu: {file_path}")

    ext = os.path.splitext(file_path)[1].lower()
    all_items: List[Dict[str, Any]] = []
    sheet_names: List[str] = []

    if ext == ".csv":
        with open(file_path, "r", encoding="utf-8-sig", errors="replace") as f:
            grid = list(csv.reader(f))
        sheet_names = ["CSV"]
        all_items = _extract_rows_from_grid(grid, sheet_name="CSV")
    else:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        targets = [sheet_name] if sheet_name else [
            sn for sn in wb.sheetnames
            if _norm_header(sn) not in ("DINH_MUC", "CANH_BAO_LOI", "SO_SANH_BOQ", "TONG_HOP")
        ]
        for sn in targets:
            if sn not in wb.sheetnames:
                continue
            sheet_names.append(sn)
            ws = wb[sn]
            grid = [list(r) for r in ws.iter_rows(values_only=True)]
            all_items.extend(_extract_rows_from_grid(grid, sheet_name=sn))
        wb.close()

    return {
        "source_type": "FILE",
        "workbook": os.path.basename(file_path),
        "path": os.path.abspath(file_path),
        "sheets_scanned": sheet_names,
        "items_count": len(all_items),
        "items": all_items,
    }


def load_reference_boq(compare_source: str, sheet_name: str = "") -> Dict[str, Any]:
    """
    compare_source:
      - 'ACTIVE_EXCEL' / 'OPEN_EXCEL' -> đọc trực tiếp file BOQ đang mở trên Microsoft Excel
      - đường dẫn file .xlsx / .csv   -> đọc file trên đĩa
    """
    src = (compare_source or "").strip()
    if src.upper() in ("ACTIVE_EXCEL", "OPEN_EXCEL", "EXCEL"):
        return read_open_excel_boq(sheet_name=sheet_name)
    return read_file_boq(src, sheet_name=sheet_name)


# ==============================================================================
# SO SÁNH BOQ (CAD AI vs BOQ ĐỐI CHIẾU)
# ==============================================================================
CAT_LABELS_VI: Dict[str, str] = {
    "PIPE": "Ống",
    "TRAY": "Thang/Máng cáp",
    "CONDUIT": "Ống luồn dây điện",
    "ELBOW90": "Cút 90°",
    "ELBOW45": "Cút 45°",
    "ELBOWUP": "Cút lên (Up)",
    "ELBOWDOWN": "Cút xuống (Down)",
    "TEE": "Tê",
    "Y45": "Chạc Y 45°",
    "CROSS": "Chữ thập",
    "REDUCER": "Côn thu",
    "VALVE": "Van",
    "VALVE_BALL": "Van bi (Ball Valve)",
    "VALVE_GATE": "Van cổng (Gate Valve)",
    "VALVE_GLOBE": "Van cầu (Globe Valve)",
    "VALVE_BUTTERFLY": "Van bướm (Butterfly Valve)",
    "VALVE_BUTTERFLY_GEAR": "Van bướm tay quay (Gear)",
    "VALVE_BUTTERFLY_LEVER": "Van bướm tay gạt (Lever)",
    "VALVE_CHECK": "Van 1 chiều (Check Valve)",
    "VALVE_CHECK_SCREW": "Van 1 chiều nối ren",
    "VALVE_CHECK_FLANGE": "Van 1 chiều mặt bích",
    "VALVE_SOLENOID": "Van điện từ (Solenoid)",
    "VALVE_2WAY": "Van điều khiển 2 ngả (2-Way)",
    "VALVE_RELIEF": "Van xả áp (Relief Valve)",
    "VALVE_PRV": "Van giảm áp (PRV)",
    "VALVE_FLOW": "Van lưu lượng (Flow Valve)",
    "Y_STRAINER": "Y lọc (Y-Strainer)",
    "Y_STRAINER_SCREW": "Y lọc nối ren",
    "Y_STRAINER_FLANGE": "Y lọc mặt bích",
    "FLEX_JOINT": "Khớp nối mềm (Flexible)",
    "FLEX_JOINT_RUBBER": "Khớp nối mềm cao su",
    "FLEX_JOINT_METAL": "Khớp nối mềm kim loại",
    "FLEX_JOINT_VIBRATION": "Khớp chống rung (Vibration)",
    "FLEX_JOINT_FJB": "Khớp nối mềm F.J.B",
    "EXPANSION_JOINT": "Khớp giãn nở (Expansion)",
    "SUCTION_DIFFUSER": "Khớp lọc hút (Suction Diffuser)",
    "WATER_HAMMER": "Chống búa nước (Water Hammer)",
    "NIPPLE": "Kép ren (Nipple)",
    "FLANGE": "Mặt bích",
    "CAP": "Nắp bịt / Nút bịt",
    "BOX": "Hộp chia điện",
    "SUPPORT": "Giá đỡ / Cùm treo",
    "ROD": "Ty ren",
    "ANCHOR": "Nở đạn",
    "OTHER": "Vật tư khác",
}


def flatten_cad_boq_for_compare(cad_items: List[Dict[str, Any]]) -> Dict[Tuple[str, str], Dict[str, Any]]:
    """Gom các dòng CAD AI về từ điển chuẩn hóa theo khóa (cat, norm_size)."""
    agg: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for it in cad_items:
        cat = it["cat"]
        nsz = _normalize_size_token(it["size"]) or str(it["size"]).strip().upper()
        key = (cat, nsz)
        if key not in agg:
            agg[key] = {
                "cat": cat,
                "label": it.get("label") or CAT_LABELS_VI.get(cat, cat),
                "size": nsz,
                "unit": it["unit"],
                "qty": 0.0,
                "notes": [],
            }
        agg[key]["qty"] += float(it["qty"])
        if it.get("note") and it["note"] not in agg[key]["notes"]:
            agg[key]["notes"].append(it["note"])
    for v in agg.values():
        v["qty"] = round(v["qty"], 3 if v["unit"] == "m" else 2)
    return agg


def compare_boq_datasets(
    cad_items: List[Dict[str, Any]],
    ref_boq: Dict[str, Any],
    tolerance_pct: float = 2.0,
) -> Dict[str, Any]:
    """So sánh danh sách hạng mục từ CAD AI với bản BOQ đối chiếu (Excel đang mở hoặc file)."""
    cad_map = flatten_cad_boq_for_compare(cad_items)

    ref_map: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for it in ref_boq.get("items", []):
        cat = it["cat"]
        nsz = it["norm_size"] or _normalize_size_token(it["raw_desc"]) or it["raw_desc"].upper()
        key = (cat, nsz)
        if key not in ref_map:
            ref_map[key] = {
                "cat": cat,
                "size": nsz,
                "unit": it["unit"],
                "qty": 0.0,
                "raw_descs": [],
            }
        ref_map[key]["qty"] += float(it["qty"])
        tag = f"{it['raw_desc']} ({it['sheet']}!R{it['row']})" if it.get("sheet") else it["raw_desc"]
        if tag not in ref_map[key]["raw_descs"]:
            ref_map[key]["raw_descs"].append(tag)

    # Thử ghép linh hoạt DNxx <-> Dxx nếu cùng category và cùng con số kích thước
    def _num_sig(sz: str) -> str:
        return re.sub(r"^(?:DN|D)", "", sz)

    matched_ref_keys = set()
    rows: List[Dict[str, Any]] = []
    stats = {"matched": 0, "higher": 0, "lower": 0, "cad_only": 0, "ref_only": 0}

    cat_order = [
        "PIPE", "TRAY", "CONDUIT", "TEE", "Y45", "CROSS", "ELBOW90", "ELBOW45",
        "ELBOWUP", "ELBOWDOWN", "REDUCER",
        "VALVE_BALL", "VALVE_GATE", "VALVE_GLOBE",
        "VALVE_BUTTERFLY_GEAR", "VALVE_BUTTERFLY_LEVER", "VALVE_BUTTERFLY",
        "VALVE_CHECK_SCREW", "VALVE_CHECK_FLANGE", "VALVE_CHECK",
        "VALVE_SOLENOID", "VALVE_2WAY", "VALVE_RELIEF", "VALVE_PRV", "VALVE_FLOW", "VALVE",
        "Y_STRAINER_SCREW", "Y_STRAINER_FLANGE", "Y_STRAINER",
        "FLEX_JOINT_RUBBER", "FLEX_JOINT_METAL", "FLEX_JOINT_VIBRATION", "FLEX_JOINT_FJB", "FLEX_JOINT",
        "EXPANSION_JOINT", "SUCTION_DIFFUSER", "WATER_HAMMER",
        "NIPPLE", "FLANGE", "CAP", "BOX", "SUPPORT", "ROD", "ANCHOR", "OTHER",
    ]
    def _sort_key(k: Tuple[str, str]):
        c_idx = cat_order.index(k[0]) if k[0] in cat_order else 99
        m = re.search(r"(\d+)", k[1])
        return (c_idx, int(m.group(1)) if m else 9999, k[1])

    for c_key in sorted(cad_map.keys(), key=_sort_key):
        c_val = cad_map[c_key]
        r_key = c_key if c_key in ref_map else None
        def _cat_family(cat_code: str) -> str:
            if cat_code.startswith("VALVE_BUTTERFLY"): return "VALVE_BUTTERFLY"
            if cat_code.startswith("VALVE_CHECK"): return "VALVE_CHECK"
            if cat_code.startswith("Y_STRAINER"): return "Y_STRAINER"
            if cat_code.startswith("FLEX_JOINT"): return "FLEX_JOINT"
            if cat_code.startswith("VALVE"): return "VALVE"
            return cat_code

        if r_key is None:
            sig = _num_sig(c_key[1])
            for cand in ref_map:
                if cand not in matched_ref_keys and cand[0] == c_key[0] and _num_sig(cand[1]) == sig:
                    r_key = cand
                    break
        if r_key is None:
            sig = _num_sig(c_key[1])
            fam_c = _cat_family(c_key[0])
            for cand in ref_map:
                if cand not in matched_ref_keys and _num_sig(cand[1]) == sig:
                    fam_r = _cat_family(cand[0])
                    if fam_c == fam_r or (cand[0] == "VALVE" and c_key[0].startswith("VALVE")) or (c_key[0] == "VALVE" and cand[0].startswith("VALVE")):
                        r_key = cand
                        break

        if r_key is not None:
            matched_ref_keys.add(r_key)
            r_val = ref_map[r_key]
            q_cad = round(c_val["qty"], 3 if c_val["unit"] == "m" else 2)
            q_ref = round(r_val["qty"], 3 if c_val["unit"] == "m" else 2)
            diff = round(q_cad - q_ref, 3)
            pct = (diff / q_ref * 100.0) if q_ref != 0 else (0.0 if q_cad == 0 else 100.0)
            if abs(pct) <= tolerance_pct or abs(diff) < 1e-6:
                status = "Khớp"
                stats["matched"] += 1
            elif diff > 0:
                status = "CAD lớn hơn (Phát sinh)"
                stats["higher"] += 1
            else:
                status = "CAD nhỏ hơn (Thiếu)"
                stats["lower"] += 1
            rows.append({
                "cat": c_val["cat"],
                "label": c_val["label"],
                "size": c_val["size"],
                "unit": c_val["unit"],
                "cad_qty": q_cad,
                "ref_qty": q_ref,
                "diff": diff,
                "pct": round(pct, 2),
                "status": status,
                "ref_desc": "; ".join(r_val["raw_descs"][:3]),
                "note": "; ".join(c_val["notes"]),
            })
        else:
            q_cad = round(c_val["qty"], 3 if c_val["unit"] == "m" else 2)
            stats["cad_only"] += 1
            rows.append({
                "cat": c_val["cat"],
                "label": c_val["label"],
                "size": c_val["size"],
                "unit": c_val["unit"],
                "cad_qty": q_cad,
                "ref_qty": 0.0,
                "diff": q_cad,
                "pct": 100.0,
                "status": "Chỉ có trên CAD",
                "ref_desc": "(Không có trong BOQ đối chiếu)",
                "note": "; ".join(c_val["notes"]),
            })

    # Các mục chỉ có trong BOQ đối chiếu (không tìm thấy trên bản vẽ CAD)
    for r_key in sorted(ref_map.keys(), key=_sort_key):
        if r_key in matched_ref_keys:
            continue
        r_val = ref_map[r_key]
        q_ref = round(r_val["qty"], 3 if r_val["unit"] == "m" else 2)
        stats["ref_only"] += 1
        rows.append({
            "cat": r_val["cat"],
            "label": CAT_LABELS_VI.get(r_val["cat"], r_val["cat"]),
            "size": r_val["size"],
            "unit": r_val["unit"],
            "cad_qty": 0.0,
            "ref_qty": q_ref,
            "diff": round(-q_ref, 3),
            "pct": -100.0,
            "status": "Chỉ có trong BOQ (Thiếu trên CAD)",
            "ref_desc": "; ".join(r_val["raw_descs"][:3]),
            "note": "Cần kiểm tra trên bản vẽ CAD",
        })

    return {
        "ref_workbook": ref_boq.get("workbook", ""),
        "ref_path": ref_boq.get("path", ""),
        "ref_source_type": ref_boq.get("source_type", ""),
        "tolerance_pct": tolerance_pct,
        "stats": stats,
        "rows": rows,
    }


# ==============================================================================
# GHI SHEET 'So_Sanh_BOQ' CÓ CÔNG THỨC ĐỘNG & TÔ MÀU TRẠNG THÁI VÀO EXCEL
# ==============================================================================
_THIN = Side(border_style="thin", color="D0D7DE")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
_OK_FILL = PatternFill("solid", fgColor="E2EFDA")
_HIGH_FILL = PatternFill("solid", fgColor="FFF2CC")
_LOW_FILL = PatternFill("solid", fgColor="FCE4D6")
_NEW_FILL = PatternFill("solid", fgColor="DDEBF7")
_HDR_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F4E78")
_BODY_FONT = Font(name="Calibri", size=10)
_BOLD_FONT = Font(name="Calibri", size=10, bold=True)


def write_comparison_sheet(wb: openpyxl.Workbook, cmp_result: Dict[str, Any]) -> None:
    """Thêm sheet So_Sanh_BOQ ngay sau Tong_Hop với công thức chênh lệch động."""
    ws = wb.create_sheet("So_Sanh_BOQ", 1)
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "STT", "Hạng mục", "Kích thước", "ĐVT",
        "KL CAD AI", "KL BOQ đối chiếu", "Chênh lệch (CAD - BOQ)",
        "% Chênh lệch", "Trạng thái", "Dòng tương ứng trong BOQ đối chiếu", "Ghi chú"
    ]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    c_t = ws.cell(1, 1, f"BẢNG SO SÁNH KHỐI LƯỢNG: CAD AI vs [{cmp_result.get('ref_workbook', '')}]")
    c_t.font = _TITLE_FONT
    c_t.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    st = cmp_result["stats"]
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    c_sub = ws.cell(
        2, 1,
        f"Nguồn đối chiếu: {cmp_result.get('ref_path', '')} | Dung sai khớp: ±{cmp_result.get('tolerance_pct', 2.0)}% | "
        f"Khớp: {st['matched']} | Tăng: {st['higher']} | Thiếu/Giảm: {st['lower']} | Chỉ có trên CAD: {st['cad_only']} | Chỉ có trong BOQ: {st['ref_only']}"
    )
    c_sub.font = _BOLD_FONT
    ws.row_dimensions[2].height = 22

    for ci, h in enumerate(headers, 1):
        cell = ws.cell(4, ci, h)
        cell.font = _HDR_FONT
        cell.fill = _HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER
    ws.row_dimensions[4].height = 26

    tol_dec = float(cmp_result.get("tolerance_pct", 2.0)) / 100.0
    for idx, row in enumerate(cmp_result["rows"], 1):
        r = 4 + idx
        f_diff = f"=ROUND(E{r}-F{r},3)"
        f_pct = f"=IF(F{r}=0,IF(E{r}=0,0,1),(E{r}-F{r})/F{r})"
        f_status = (
            f'=IF(AND(E{r}>0,F{r}=0),"Chỉ có trên CAD",'
            f'IF(AND(E{r}=0,F{r}>0),"Chỉ có trong BOQ (Thiếu trên CAD)",'
            f'IF(ABS(H{r})<={tol_dec},"Khớp",'
            f'IF(G{r}>0,"CAD lớn hơn (Phát sinh)","CAD nhỏ hơn (Thiếu)"))))'
        )
        vals = [
            idx, row["label"], row["size"], row["unit"],
            row["cad_qty"], row["ref_qty"], f_diff, f_pct, f_status,
            row["ref_desc"], row["note"],
        ]
        status_str = row["status"]
        if status_str == "Khớp":
            r_fill = _OK_FILL
        elif "lớn hơn" in status_str:
            r_fill = _HIGH_FILL
        elif "Chỉ có trên CAD" in status_str:
            r_fill = _NEW_FILL
        else:
            r_fill = _LOW_FILL

        for ci, v in enumerate(vals, 1):
            c = ws.cell(r, ci, v)
            c.font = _BODY_FONT
            c.border = _BORDER
            c.fill = r_fill
            if ci in (5, 6, 7):
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif ci == 8:
                c.number_format = "+0.0%;-0.0%;0.0%"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (1, 4):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r].height = 20

    widths = [6, 22, 14, 8, 14, 16, 18, 14, 28, 36, 30]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A5"
