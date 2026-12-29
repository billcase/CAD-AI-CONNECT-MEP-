"""
cadai_mep_engine.py - Động cơ BOQ & Giá đỡ MEP cho Cad AI Connect
Hỗ trợ 2 chế độ bóc tách đầy đủ:
  1. Bản vẽ chuẩn XDATA (5 hệ: PIPE3_DRAW, T4_TRAY, PIPE1_DRAW, ISO_DRAW, BILL_CONDUIT)
  2. Bản vẽ thường KHÔNG XDATA / KHÔNG MLINE / KHÔNG Block (ống 1 nét, 2 nét, 3 nét):
     - Tự gộp cặp/bộ 3 nét song song chống đếm trùng chiều dài và đo bề rộng OD -> DN/D
     - Tự đọc nhãn Text/MText và tên Layer (kích thước, vật liệu, cao độ) rồi lan truyền theo tuyến
     - Tự nhận diện 14 loại phụ kiện chuẩn (cút 90/45, tê, Y45, côn thu, van bi, cút lên/xuống,
       2 cút, tê+cút above/below, tê+ống đứng, nắp bịt) theo hình học & ký hiệu fitting mẫu
  3. Tính giá đỡ (support) theo cao độ đáy sàn trên do người dùng nhập (H_sàn - Z_ống + dự phòng)
     và xuất Excel BOQ công thức động.
"""
from __future__ import annotations

import json
import math
import os
import re
from collections import defaultdict, deque
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from cadai_boq_compare import (
    compare_boq_datasets,
    load_reference_boq,
    write_comparison_sheet,
)


# ==============================================================================
# BẢNG QUY ĐỔI ĐƯỜNG KÍNH NGOÀI (OD) -> KÍCH THƯỚC DANH NGHĨA (DN / D)
# ==============================================================================
STEEL_OD_TO_DN: List[Tuple[float, int]] = [
    (21.7, 15), (21.3, 15),
    (27.2, 20), (26.9, 20),
    (34.0, 25), (33.7, 25),
    (42.7, 32), (42.4, 32),
    (48.6, 40), (48.3, 40),
    (60.5, 50), (60.3, 50),
    (76.3, 65), (76.1, 65),
    (89.1, 80), (88.9, 80),
    (114.3, 100),
    (139.8, 125), (141.3, 125),
    (165.2, 150), (168.3, 150),
    (216.3, 200), (219.1, 200),
    (267.4, 250), (273.0, 250),
    (318.5, 300), (323.9, 300),
    (355.6, 350),
    (406.4, 400),
    (457.2, 450),
    (508.0, 500),
    (558.8, 550),
    (609.6, 600),
]

PLASTIC_OD_SIZES: Dict[str, List[int]] = {
    "PVC":  [21, 27, 34, 42, 48, 60, 75, 90, 110, 125, 140, 160, 180, 200, 225, 250, 280, 315, 355, 400],
    "PPR":  [20, 25, 32, 40, 50, 63, 75, 90, 110, 125, 140, 160, 180, 200],
    "HDPE": [20, 25, 32, 40, 50, 63, 75, 90, 110, 125, 140, 160, 180, 200, 225, 250, 280, 315, 355, 400, 450, 500, 560, 630],
}


def extract_size_num(size_str: Any) -> int:
    """Trích số kích thước đầu tiên: 'DN100x50' -> 100, 'D110' -> 110, '50A' -> 50."""
    if isinstance(size_str, (int, float)):
        return int(round(size_str))
    m = re.search(r"(\d+)", str(size_str or ""))
    return int(m.group(1)) if m else 50


def map_pipe_material_key(grp_or_sys: str, mat: str = "") -> str:
    """Chuẩn hóa nhóm vật liệu về 4 bảng tra chuẩn: STEEL / PVC / PPR / HDPE."""
    s = f"{grp_or_sys} {mat}".upper()
    if "HDPE" in s:
        return "HDPE"
    if "PPR" in s:
        return "PPR"
    if "PVC" in s or "UPVC" in s or "CPVC" in s or "PLASTIC" in s or "NHUA" in s or "NHỰA" in s:
        return "PVC"
    return "STEEL"


def od_to_nominal_size(od_mm: float, mat_key: str = "STEEL") -> Optional[str]:
    """Quy đổi bề rộng đo được (mm) từ ống 2/3 nét sang DN (thép) hoặc D (nhựa)."""
    if od_mm < 15.0 or od_mm > 650.0:
        return None
    mk = map_pipe_material_key(mat_key)
    tol = max(2.5, od_mm * 0.06)
    if mk == "STEEL":
        best_dn = None
        best_err = 1e9
        for od_std, dn in STEEL_OD_TO_DN:
            err = abs(od_mm - od_std)
            if err < best_err:
                best_err = err
                best_dn = dn
        if best_dn is not None and best_err <= tol:
            return f"DN{best_dn}"
        for std_dn in (15, 20, 25, 32, 40, 50, 65, 80, 100, 125, 150, 200, 250, 300, 350, 400, 450, 500, 600):
            if abs(od_mm - std_dn) <= max(1.5, std_dn * 0.03):
                return f"DN{std_dn}"
        return f"OD{int(round(od_mm))}"
    else:
        sizes = PLASTIC_OD_SIZES.get(mk, PLASTIC_OD_SIZES["PVC"])
        best_d = min(sizes, key=lambda d: abs(od_mm - d))
        if abs(od_mm - best_d) <= tol:
            return f"D{best_d}"
        return f"D{int(round(od_mm))}"


def load_norms(norms_path: Optional[str] = None) -> Dict[str, Any]:
    if not norms_path:
        norms_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "mep_norms.json")
    with open(norms_path, "r", encoding="utf-8") as f:
        return json.load(f)


def pick_pipe_norm(norms: Dict[str, Any], mat_key: str, dn: int) -> Dict[str, Any]:
    table = norms["pipe_supports"].get(mat_key) or norms["pipe_supports"]["STEEL"]
    for row in table:
        if dn <= row["max_dn"]:
            return row
    return table[-1]


def pick_tray_norm(norms: Dict[str, Any], width_mm: int) -> Dict[str, Any]:
    table = norms["tray_supports"]
    for row in table:
        if width_mm <= row["max_w_mm"]:
            return row
    return table[-1]


def calc_rod_length_m(
    z_mm: float,
    ceiling_z_mm: float,
    allowance_mm: float,
    min_rod_mm: float,
    default_pipe_z_mm: Optional[float] = None,
) -> Tuple[float, str]:
    """
    Tính chiều dài 1 thanh ty ren (m) từ cao độ ống Z (XDATA hoặc Text) lên đáy sàn trên (H_sàn).
    - Nếu ống có cao độ Z > 0: L_ty = max(min_rod, H_sàn - Z_ống + dự phòng)
    - Nếu ống chưa có cao độ Z (<= 0):
        + Nếu người dùng có nhập cao độ ống mặc định (default_pipe_z_mm > 0): dùng H_sàn - Z_mặc_định + dự phòng
        + Ngược lại: tạm tính 1.2m và gắn cảnh báo rõ ràng.
    """
    if z_mm > 0:
        diff = ceiling_z_mm - z_mm + allowance_mm
        if diff < min_rod_mm:
            return round(min_rod_mm / 1000.0, 3), f"Z_ống={int(z_mm)}mm sát sàn trên -> lấy min {int(min_rod_mm)}mm"
        return round(diff / 1000.0, 3), f"H_sàn({int(ceiling_z_mm)}) - Z_ống({int(z_mm)}) + {int(allowance_mm)}mm"

    if default_pipe_z_mm is not None and default_pipe_z_mm > 0:
        diff = ceiling_z_mm - default_pipe_z_mm + allowance_mm
        eff = max(min_rod_mm, diff)
        return round(eff / 1000.0, 3), f"Chưa có Z XDATA -> dùng Z_mặc định({int(default_pipe_z_mm)}mm): H_sàn({int(ceiling_z_mm)}) - {int(default_pipe_z_mm)} + {int(allowance_mm)}"

    return 1.2, "Chưa có cao độ ống Z (tạm tính ty 1.2m - cần nhập Z_mặc định)"


# ==============================================================================
# PHÂN TÍCH BẢN VẼ THÔ KHÔNG XDATA / KHÔNG MLINE / KHÔNG BLOCK (1, 2, 3 NÉT)
# ==============================================================================
def _pt_dist(p1: Tuple[float, float], p2: Tuple[float, float]) -> float:
    return math.hypot(p2[0] - p1[0], p2[1] - p1[1])


def _angle_deg(p1: Tuple[float, float], p2: Tuple[float, float]) -> float:
    return math.degrees(math.atan2(p2[1] - p1[1], p2[0] - p1[0])) % 360.0


def _ang_diff_180(a: float, b: float) -> float:
    d = abs((a % 180.0) - (b % 180.0))
    return min(d, 180.0 - d)


def _ang_diff_360(a: float, b: float) -> float:
    d = abs((a % 360.0) - (b % 360.0))
    return min(d, 360.0 - d)


def _pt_to_seg_dist(
    p: Tuple[float, float],
    a: Tuple[float, float],
    b: Tuple[float, float],
) -> Tuple[float, float, Tuple[float, float]]:
    """Trả về (khoảng cách ngắn nhất, tham số t trong [0,1], điểm chiếu)."""
    vx, vy = b[0] - a[0], b[1] - a[1]
    c2 = vx * vx + vy * vy
    if c2 < 1e-9:
        return _pt_dist(p, a), 0.0, a
    t = ((p[0] - a[0]) * vx + (p[1] - a[1]) * vy) / c2
    tc = max(0.0, min(1.0, t))
    proj = (a[0] + tc * vx, a[1] + tc * vy)
    return _pt_dist(p, proj), tc, proj


def _seg_intersect(
    a1: Tuple[float, float], a2: Tuple[float, float],
    b1: Tuple[float, float], b2: Tuple[float, float],
) -> Optional[Tuple[float, float, float, float]]:
    """Trả về (ix, iy, t_a, t_b) nếu 2 đoạn cắt nhau thực sự."""
    dax, day = a2[0] - a1[0], a2[1] - a1[1]
    dbx, dby = b2[0] - b1[0], b2[1] - b1[1]
    denom = dax * dby - day * dbx
    if abs(denom) < 1e-9:
        return None
    rx, ry = b1[0] - a1[0], b1[1] - a1[1]
    ta = (rx * dby - ry * dbx) / denom
    tb = (rx * day - ry * dax) / denom
    if 0.05 <= ta <= 0.95 and 0.05 <= tb <= 0.95:
        return (a1[0] + ta * dax, a1[1] + ta * day, ta, tb)
    return None


def parse_pipe_label(text: str) -> Dict[str, Any]:
    """
    Trích xuất thông tin ống từ chuỗi Text/MText hoặc tên Layer (hỗ trợ cả dấu '_' và '-'):
      - size: 'DN100', 'D110', '50A'...
      - material: 'STEEL' | 'PVC' | 'PPR' | 'HDPE' | None
      - label: mã hệ ('PCCC', 'CWS', 'HWS', 'CHW', 'DR', 'WP', 'VP', 'TPCWS'...)
      - z_mm: cao độ ống (mm) nếu có ghi (VD: 'H=+3.2m', 'Z=3400', 'BOP +3.500')
    """
    s = (text or "").strip()
    # Chuẩn hóa dấu '_' và '/' thành khoảng trắng để regex \b hoạt động chuẩn trên tên Layer (VD: THOAT_PVC, PCCC_DN100)
    u = re.sub(r"[_/\\]+", " ", s.upper())
    info: Dict[str, Any] = {"size": None, "material": None, "label": "", "z_mm": None}

    # 1. Vật liệu (hỗ trợ GALV = thép tráng kẽm, SGP, GI, INOX, PVC, PPR, HDPE)
    if re.search(r"\bHDPE\b", u):
        info["material"] = "HDPE"
    elif re.search(r"\bPPR\b", u):
        info["material"] = "PPR"
    elif re.search(r"\b(?:U?PVC|CPVC|NHUA|NHỰA)\b", u):
        info["material"] = "PVC"
    elif re.search(r"\b(?:STEEL|THEP|THÉP|GALV|GALVANIZED|INOX|SS304|SS316|SGP|GI|BLACK\s*STEEL)\b", u):
        info["material"] = "STEEL"

    # 2. Nhãn hệ thống phổ biến MEP (hỗ trợ CHWR S / CHWR R / CHWS / CHWR / PCCC / DR...)
    m_chwr = re.search(r"\b(CHW[SR]?)\s+(S|R)\b", u)
    m_sys = re.search(
        r"\b(PCCC|SPK?|FH|CHW[SR]?|CW[SR]?|HW[SR]?|TPCWS|DR|WP|VP|SW|RW|CD|GAS|AIR|VAC)\b",
        u,
    )
    if m_chwr:
        info["label"] = f"{m_chwr.group(1)}_{m_chwr.group(2)}"
        if not info["material"]:
            info["material"] = "STEEL"
    elif m_sys:
        info["label"] = m_sys.group(1)
        if not info["material"]:
            if m_sys.group(1) in ("PCCC", "SP", "SPK", "FH", "CHW", "CHWS", "CHWR", "CWR"):
                info["material"] = "STEEL"
            elif m_sys.group(1) in ("DR", "WP", "VP", "SW", "RW"):
                info["material"] = "PVC"

    # 3. Kích thước ống (hỗ trợ DN100, 65A, 65A_A1X, Ø60, D110, d48-DR)
    m_dn = re.search(r"\bDN\s*[-:]?\s*(\d{2,4})\b", u)
    m_a = re.search(r"(?<![A-Z0-9])(\d{2,3})\s*A\b", u)
    m_phi = re.search(r"(?:%%C|[ØΦФø])\s*(\d{2,4}(?:\.\d+)?)", s.upper())
    m_in = re.search(r'(?<![\d./])(\d[ -]\d/\d|\d/\d|\d{1,2})\s*(?:"|”|INCH\b)', s.upper())
    m_d = re.search(r"(?<![A-Z0-9])D\s*[-:]?\s*(\d{2,4})(?![A-Z0-9])", u)
    if m_dn:
        info["size"] = f"DN{int(m_dn.group(1))}"
        if not info["material"]:
            info["material"] = "STEEL"
    elif m_a:
        info["size"] = f"DN{int(m_a.group(1))}"
        if not info["material"]:
            info["material"] = "STEEL"
    elif m_phi:
        raw_v = float(m_phi.group(1))
        val = int(round(raw_v))
        if info["material"] in ("PVC", "PPR", "HDPE"):
            info["size"] = f"D{val}"
        else:  # Ø114.3 / Ø60.5 là đường kính ngoài ống thép -> quy về DN
            dn = next((d for od, d in STEEL_OD_TO_DN if abs(raw_v - od) <= 0.5), val)
            info["size"] = f"DN{dn}"
    elif m_d:
        val = int(m_d.group(1))
        if 15 <= val <= 1000:
            info["size"] = f"D{val}"

    if not info["size"] and m_in:
        inch = {"1/2": 15, "3/4": 20, "1": 25, "1 1/4": 32, "1 1/2": 40, "2": 50, "2 1/2": 65,
                "3": 80, "4": 100, "5": 125, "6": 150, "8": 200, "10": 250, "12": 300}
        dn = inch.get(m_in.group(1).replace("-", " "))
        if dn:
            info["size"] = f"DN{dn}"
            info["material"] = info["material"] or "STEEL"

    # 4. Cao độ ống (H=+3.2m, Z=3400, EL+3.500, BOP=FL+3200, BOP=FL+3400, COP=FFL+3500)
    m_z = re.search(
        r"(?<![A-Z0-9])(?:BOP|COP|CL|EL|H|Z|FFL|FL(?=\s*[=:+])|CĐ|CAO ĐỘ)\s*[=:]?\s*(?:FFL|FL|SSL|SL)?\s*([+-]?\d+(?:\.\d+)?)\s*(MM|M)?\b",
        u,
    )
    if m_z:
        zv = float(m_z.group(1))
        unit_z = (m_z.group(2) or "").upper()
        if unit_z == "MM":
            info["z_mm"] = zv
        elif unit_z == "M" or (abs(zv) < 50.0 and zv != 0.0):
            info["z_mm"] = zv * 1000.0
        else:
            info["z_mm"] = zv

    return info


def parse_legacy_block_name(bname: str) -> Optional[Tuple[str, str, str]]:
    """
    Nhận diện các block phụ kiện/van/mặt bích/giá đỡ/thiết bị (có hoặc không có XDATA):
      - Van: 'BA32E', 'BA15E', 'BG65P', 'ba15p', 'Stop Globe Valve-20(Side)', 'gate_valve_50A'
      - Mặt bích: 'FLG_40A10K_SIDE_RF_BOLT', 'FLANGE_PVC_D110'
      - Giá đỡ đã vẽ: 'support', 'support-chanel', 'HANGER_*'
      - Thiết bị: 'DDC_B_1', 'AHU*', 'FCU*', 'PUMP*'
      - Phụ kiện cũ: '(ELB-S)_15A', '(45elb)_15A', '(TEE-F)_15x15A', '(RED-F)_20x15A', '(cap)_25A'
    Trả về (material, category, size_str) hoặc None.
    """
    u = (bname or "").upper().strip()
    if not u or u.startswith("*"):
        return None

    # Thiết bị & giá đỡ vẽ sẵn (tách riêng, không đếm vào phụ kiện ống)
    if re.search(r"^SUPPORT|SUPPORT[-_]|HANGER", u):
        return ("STEEL", "SUPPORT_DRAWN", bname)
    if re.search(r"^DDC[_-]|^AHU|^FCU|^PUMP|^CHILLER|^VAV|^FAN[_-]", u):
        return ("STEEL", "EQUIPMENT", bname)

    mat = "STEEL"
    if "HDPE" in u:
        mat = "HDPE"
    elif "PPR" in u:
        mat = "PPR"
    elif "PVC" in u:
        mat = "PVC"

    full_u = u
    u = re.sub(r"STEEL", "", u)  # "red_steel_65x40A" không được hiểu là TEE
    cat = None
    if re.search(r"VALVE|VAL_|GATE|GLOBE|BALL|BUTTERFLY|^BA\d+[A-Z]?$|^BG\d+[A-Z]?$|^BF\d+[A-Z]?$", u):
        cat = "VALVE"
    elif re.search(r"FLANGE|^FLG[_-]|_FLG_", u):
        cat = "FLANGE"
    elif re.search(r"NIPPLE|KEP[-_]?REN", u):
        cat = "NIPPLE"
    elif re.search(r"45.*ELB|ELB.*45|CUT45", u):
        cat = "ELBOW45"
    elif re.search(r"ELB|ELBOW|CUT90", u):
        cat = "ELBOW90"
    elif re.search(r"Y45|_Y_", u):
        cat = "Y45"
    elif re.search(r"TEE", u):
        cat = "TEE"
    elif re.search(r"RED|CONTHU", u):
        cat = "REDUCER"
    elif re.search(r"CAP|PLUG|ENDCAP", u):
        cat = "CAP"
    if not cat:
        return None

    m_pair = re.search(r"(\d{2,4})\s*[Xx]\s*(\d{2,4})", u)
    if m_pair:
        p1, p2 = int(m_pair.group(1)), int(m_pair.group(2))
        pfx = "DN" if mat == "STEEL" else "D"
        sz = f"{pfx}{p1}x{p2}" if p1 != p2 else f"{pfx}{p1}"
    else:
        cleaned = re.sub(r"(?:ELB|ELBOW|CUT|UP|DN|Y|TOPX|BOTTOMX)\s*(?:90|45)", "", u)
        cleaned = re.sub(r"\d+K\b", "", cleaned)  # Bỏ 10K / 16K áp suất mặt bích
        m_one = re.search(r"(\d{2,4})", cleaned)
        if m_one:
            pfx = "DN" if mat == "STEEL" else "D"
            sz = f"{pfx}{int(m_one.group(1))}"
        else:
            sz = bname
    return (mat, cat, sz)


def is_threaded_valve(block_or_size: str, dn: int, max_threaded_dn: int = 50) -> bool:
    """Xác định van nối ren nằm giữa ống (cần 2 kép ren / nipple)."""
    u = str(block_or_size or "").upper()
    if re.search(r"FLG|FLANGE|WAFER|LUG|^BG\d+P$|^BF\d+", u):
        return False
    if re.search(r"^BA\d+[EP]?$|THREAD|REN|SCREW", u):
        return dn <= max_threaded_dn
    return dn <= max_threaded_dn


_NON_PIPE_LAYER = re.compile(
    r"^DEFPOINTS$|^DIM|TEXT|GHI.?CHU|GHI.?CHÚ|KHUNG|FRAME|TITLE|TABLE|BẢNG|^BANG|AXIS|GRID|^TRUC|TRỤC|WALL|TUONG|TƯỜNG|HATCH|^ARCH?$|^A-"
)
_PIPE_LAYER = re.compile(r"PIPE|PIPING|ONG|ỐNG|PCCC|CHW|CWS|HWS|DRAIN|THOAT|THOÁT|CAP.?NUOC|SPRINKLER")


def _canon_pair(size: str) -> str:
    """'DN32x100' -> 'DN100x32' (cỡ lớn đứng trước), 'DN50x50' -> 'DN50'."""
    m = re.match(r"^(DN|D)(\d+)[xX](?:DN|D)?(\d+)$", str(size))
    if not m:
        return size
    a, b = int(m.group(2)), int(m.group(3))
    return f"{m.group(1)}{a}" if a == b else f"{m.group(1)}{max(a, b)}x{min(a, b)}"


def analyze_raw_drawing(
    raw: Dict[str, Any],
    pipe_style: str = "AUTO",
    material_hint: str = "AUTO",
    scale_factor: float = 1.0,
) -> Dict[str, Any]:
    """
    Phân tích bản vẽ thô (không XDATA, không MLINE, không Block) trả về cấu trúc BOQ tương thích
    100% với calculate_supports() và export_boq_excel().
      - pipe_style: 'AUTO' | '1LINE' | '2LINE' | '3LINE'
      - material_hint: 'AUTO' | 'STEEL' | 'PVC' | 'PPR' | 'HDPE'
      - scale_factor: hệ số quy đổi đơn vị vẽ sang mm (mặc định 1.0 nếu vẽ mm; 1000.0 nếu vẽ m).
    """
    sf = float(scale_factor) if scale_factor and scale_factor > 0 else 1.0
    style_u = (pipe_style or "AUTO").upper()
    mat_hint_u = (material_hint or "AUTO").upper()
    default_mat = mat_hint_u if mat_hint_u in ("STEEL", "PVC", "PPR", "HDPE") else "STEEL"

    # 1. Nạp hình học đã nhân scale_factor
    segs: List[Dict[str, Any]] = []
    for idx, ln in enumerate(raw.get("lines", [])):
        p1 = (float(ln["x1"]) * sf, float(ln["y1"]) * sf)
        p2 = (float(ln["x2"]) * sf, float(ln["y2"]) * sf)
        length = _pt_dist(p1, p2)
        if length < 1.0:
            continue
        ang = _angle_deg(p1, p2)
        segs.append({
            "idx": idx,
            "h": ln.get("h", ""),
            "lay": ln.get("lay", "0"),
            "lt": str(ln.get("lt", "Continuous")).upper(),
            "col": int(ln.get("col", 7)),
            "p1": p1,
            "p2": p2,
            "mid": ((p1[0] + p2[0]) * 0.5, (p1[1] + p2[1]) * 0.5),
            "len": length,
            "ang": ang,
            "ang180": ang % 180.0,
        })

    # 1B. Loại nét khung/bảng/kích thước. Luôn ghi cảnh báo, không bỏ âm thầm.
    ml_layers = {m.get("lay", "0") for m in raw.get("mlines", [])}
    pipe_layers = set(ml_layers)
    for s_ in segs:
        lay_ = s_["lay"]
        info_ = parse_pipe_label(lay_)
        if not _NON_PIPE_LAYER.search(lay_.upper()) and (info_["size"] or info_["label"] or _PIPE_LAYER.search(lay_.upper())):
            pipe_layers.add(lay_)
    skipped: Dict[Tuple[str, str], List[float]] = defaultdict(lambda: [0, 0.0])
    kept_segs = []
    for s_ in segs:
        lay_ = s_["lay"]
        reason = ""
        if lay_ not in ml_layers and _NON_PIPE_LAYER.search(lay_.upper()):
            reason = "layer khung/ghi chú/kiến trúc"
        elif ml_layers and lay_ not in pipe_layers:
            reason = "layer không phải layer ống"
        elif lay_ in ml_layers and 35.0 <= s_["len"] < 500.0:
            reason = "nét ngắn (ký hiệu) trên layer đã vẽ ống bằng MLINE"
        if reason:
            skipped[(lay_, reason)][0] += 1
            skipped[(lay_, reason)][1] += s_["len"]
            if not reason.startswith("nét ngắn"):
                continue
            s_["symbol_only"] = True
        kept_segs.append(s_)
    segs = kept_segs

    arcs = [
        {
            "h": a.get("h", ""),
            "lay": a.get("lay", "0"),
            "c": (float(a["cx"]) * sf, float(a["cy"]) * sf),
            "r": float(a["r"]) * sf,
            "a1": float(a["a1"]) % 360.0,
            "a2": float(a["a2"]) % 360.0,
            "sweep": (float(a["a2"]) - float(a["a1"])) % 360.0,
        }
        for a in raw.get("arcs", [])
    ]
    circles = [
        {
            "h": c.get("h", ""),
            "lay": c.get("lay", "0"),
            "c": (float(c["cx"]) * sf, float(c["cy"]) * sf),
            "r": float(c["r"]) * sf,
        }
        for c in raw.get("circles", [])
    ]
    texts = []
    for t in raw.get("texts", []):
        parsed = parse_pipe_label(t.get("text", ""))
        if parsed["size"] or parsed["material"] or parsed["z_mm"] is not None or parsed["label"]:
            texts.append({
                "h": t.get("h", ""),
                "lay": t.get("lay", "0"),
                "p": (float(t["x"]) * sf, float(t["y"]) * sf),
                "rot": float(t.get("rot", 0.0)),
                "th": float(t.get("th", 100.0)) * sf,
                "raw_text": t.get("text", ""),
                **parsed,
            })

    # 2. Nhận diện ký hiệu VAN (bowtie = 2 đoạn ngắn chéo nhau cắt tại trung điểm) trước khi gom ống
    used_seg_ids = set()
    detected_valves: List[Dict[str, Any]] = []
    short_segs = [s for s in segs if 8.0 <= s["len"] <= 400.0]
    for i in range(len(short_segs)):
        si = short_segs[i]
        if si["idx"] in used_seg_ids:
            continue
        for j in range(i + 1, len(short_segs)):
            sj = short_segs[j]
            if sj["idx"] in used_seg_ids or si["lay"] != sj["lay"]:
                continue
            if abs(si["len"] - sj["len"]) > max(5.0, 0.25 * max(si["len"], sj["len"])):
                continue
            ad = _ang_diff_180(si["ang180"], sj["ang180"])
            if 20.0 <= ad <= 85.0:
                inter = _seg_intersect(si["p1"], si["p2"], sj["p1"], sj["p2"])
                if inter and 0.35 <= inter[2] <= 0.65 and 0.35 <= inter[3] <= 0.65:
                    used_seg_ids.add(si["idx"])
                    used_seg_ids.add(sj["idx"])
                    v_pt = (inter[0], inter[1])
                    v_rad = si["len"] * 0.8
                    for sk in short_segs:
                        if sk["idx"] not in used_seg_ids and sk["lay"] == si["lay"]:
                            if _pt_dist(sk["mid"], v_pt) <= v_rad and sk["len"] <= si["len"] * 1.1:
                                used_seg_ids.add(sk["idx"])
                    detected_valves.append({"p": v_pt, "lay": si["lay"]})
                    break

    # 3. Gom cụm ống MLINE (không XDATA) + 3 nét & 2 nét song song (CHỐNG ĐẾM TRÙNG CHIỀU DÀI)
    pipe_runs: List[Dict[str, Any]] = []

    # 3A. Nạp MLINE không có XDATA (nếu bản vẽ vẽ ống 3 nét bằng MLINE thường)
    for ml in raw.get("mlines", []):
        p1 = (float(ml["x1"]) * sf, float(ml["y1"]) * sf)
        p2 = (float(ml["x2"]) * sf, float(ml["y2"]) * sf)
        length = _pt_dist(p1, p2)
        if length < 1.0:
            continue
        od_val = round(abs(float(ml.get("scale", 0.0))) * sf, 1)
        ang = _angle_deg(p1, p2)
        pipe_runs.append({
            "id": len(pipe_runs),
            "p1": p1,
            "p2": p2,
            "mid": ((p1[0] + p2[0]) * 0.5, (p1[1] + p2[1]) * 0.5),
            "len": length,
            "ang": ang,
            "ang180": ang % 180.0,
            "lay": ml.get("lay", "0"),
            "col": int(ml.get("col", 7)),
            "handles": [ml.get("h", "")],
            "draw_mode": "MLINE-3NET",
            "measured_od": od_val if od_val >= 15.0 else None,
            "size": None,
            "material": None,
            "label": "",
            "z_mm": 0.0,
            "size_source": "",
        })

    def _is_centerline(seg: Dict[str, Any]) -> bool:
        lt = seg["lt"]
        return any(k in lt for k in ("CENTER", "DASH", "PHANTOM", "DOT", "ACAD_ISO"))

    def _project_interval(seg: Dict[str, Any], ux: float, uy: float) -> Tuple[float, float, float]:
        t1 = seg["p1"][0] * ux + seg["p1"][1] * uy
        t2 = seg["p2"][0] * ux + seg["p2"][1] * uy
        nx, ny = -uy, ux
        perp = seg["mid"][0] * nx + seg["mid"][1] * ny
        return min(t1, t2), max(t1, t2), perp

    cand_segs = [s for s in segs if s["idx"] not in used_seg_ids and s["len"] >= 35.0 and not s.get("symbol_only")]
    cand_segs.sort(key=lambda s: -s["len"])

    if style_u in ("AUTO", "2LINE", "3LINE"):
        for i in range(len(cand_segs)):
            s1 = cand_segs[i]
            if s1["idx"] in used_seg_ids:
                continue
            rad = math.radians(s1["ang180"])
            ux, uy = math.cos(rad), math.sin(rad)
            a1, b1, perp1 = _project_interval(s1, ux, uy)

            mates = []
            for j in range(len(cand_segs)):
                if i == j:
                    continue
                s2 = cand_segs[j]
                if s2["idx"] in used_seg_ids:
                    continue
                if _ang_diff_180(s1["ang180"], s2["ang180"]) > 2.0:
                    continue
                a2, b2, perp2 = _project_interval(s2, ux, uy)
                ov = min(b1, b2) - max(a1, a2)
                min_l = min(s1["len"], s2["len"])
                if ov < max(25.0, 0.55 * min_l):
                    continue
                w = abs(perp2 - perp1)
                if 15.0 <= w <= 650.0:
                    mates.append((w, perp2, a2, b2, s2))

            if not mates:
                continue

            # Ưu tiên bộ 3 nét: s1 + s_outer (khoảng cách W) + s_mid (ở giữa W/2)
            best_triple = None
            if style_u in ("AUTO", "3LINE"):
                for w_out, perp_out, a_o, b_o, s_out in sorted(mates, key=lambda x: x[0]):
                    if abs(s1["len"] - s_out["len"]) > max(80.0, 0.35 * max(s1["len"], s_out["len"])):
                        continue
                    mid_perp = 0.5 * (perp1 + perp_out)
                    tol_mid = max(2.0, 0.08 * w_out)
                    for w_m, perp_m, a_m, b_m, s_mid in mates:
                        if s_mid["idx"] == s_out["idx"]:
                            continue
                        if abs(perp_m - mid_perp) <= tol_mid:
                            score = (0 if _is_centerline(s_mid) else 1, abs(perp_m - mid_perp))
                            if best_triple is None or score < best_triple[0]:
                                best_triple = (score, w_out, s_out, s_mid, mid_perp)
                    if best_triple is not None:
                        break

            if best_triple is not None:
                _, w_out, s_out, s_mid, _ = best_triple
                used_seg_ids.update((s1["idx"], s_out["idx"], s_mid["idx"]))
                pipe_runs.append({
                    "id": len(pipe_runs),
                    "p1": s_mid["p1"],
                    "p2": s_mid["p2"],
                    "mid": s_mid["mid"],
                    "len": s_mid["len"],
                    "ang": s_mid["ang"],
                    "ang180": s_mid["ang180"],
                    "lay": s1["lay"],
                    "handles": [s1["h"], s_out["h"], s_mid["h"]],
                    "draw_mode": "3-NET",
                    "measured_od": round(w_out, 1),
                    "size": None,
                    "material": None,
                    "label": "",
                    "z_mm": 0.0,
                    "size_source": "",
                })
                continue

            # Cặp 2 nét song song
            if style_u in ("AUTO", "2LINE"):
                best_pair = None
                for w_out, perp_out, a_o, b_o, s_out in sorted(mates, key=lambda x: x[0]):
                    if s_out["lay"] != s1["lay"]:
                        continue
                    if _is_centerline(s1) != _is_centerline(s_out):
                        continue
                    if abs(s1["len"] - s_out["len"]) > max(60.0, 0.25 * max(s1["len"], s_out["len"])):
                        continue
                    if style_u == "AUTO":
                        all_ods = [x[0] for x in STEEL_OD_TO_DN] + PLASTIC_OD_SIZES["PVC"] + PLASTIC_OD_SIZES["PPR"]
                        if min(abs(w_out - od) for od in all_ods) > max(3.0, 0.06 * w_out):
                            continue
                    best_pair = (w_out, perp_out, a_o, b_o, s_out)
                    break

                if best_pair is not None:
                    w_out, perp_out, a_o, b_o, s_out = best_pair
                    used_seg_ids.update((s1["idx"], s_out["idx"]))
                    t_start = max(a1, a_o)
                    t_end = min(b1, b_o)
                    if t_end - t_start < 0.8 * max(s1["len"], s_out["len"]):
                        t_start = 0.5 * (a1 + a_o)
                        t_end = 0.5 * (b1 + b_o)
                    nx, ny = -uy, ux
                    perp_c = 0.5 * (perp1 + perp_out)
                    cp1 = (t_start * ux + perp_c * nx, t_start * uy + perp_c * ny)
                    cp2 = (t_end * ux + perp_c * nx, t_end * uy + perp_c * ny)
                    pipe_runs.append({
                        "id": len(pipe_runs),
                        "p1": cp1,
                        "p2": cp2,
                        "mid": ((cp1[0] + cp2[0]) * 0.5, (cp1[1] + cp2[1]) * 0.5),
                        "len": _pt_dist(cp1, cp2),
                        "ang": _angle_deg(cp1, cp2),
                        "ang180": _angle_deg(cp1, cp2) % 180.0,
                        "lay": s1["lay"],
                        "handles": [s1["h"], s_out["h"]],
                        "draw_mode": "2-NET",
                        "measured_od": round(w_out, 1),
                        "size": None,
                        "material": None,
                        "label": "",
                        "z_mm": 0.0,
                        "size_source": "",
                    })

    # 4. Các đoạn còn lại -> ống 1 nét
    multi_runs = [r for r in pipe_runs if r["measured_od"]]
    for s in cand_segs:
        if s["idx"] in used_seg_ids:
            continue
        par = [r for r in multi_runs if _ang_diff_180(s["ang180"], r["ang180"]) <= 2.0]
        if par and all(
            any(_pt_to_seg_dist(p, r["p1"], r["p2"])[0] <= r["measured_od"] * 1.0 for r in par)
            for p in (s["p1"], s["mid"], s["p2"])
        ):
            continue
        pipe_runs.append({
            "id": len(pipe_runs),
            "p1": s["p1"],
            "p2": s["p2"],
            "mid": s["mid"],
            "len": s["len"],
            "ang": s["ang"],
            "ang180": s["ang180"],
            "lay": s["lay"],
            "handles": [s["h"]],
            "draw_mode": "1-NET",
            "measured_od": None,
            "size": None,
            "material": None,
            "label": "",
            "z_mm": 0.0,
            "size_source": "",
        })

    # 5. Khớp nhãn Text/MText vào tuyến ống gần nhất
    for t in texts:
        best_run = None
        best_score = 1e9
        max_dist = max(800.0, t["th"] * 6.0)
        for r in pipe_runs:
            d, tc, _ = _pt_to_seg_dist(t["p"], r["p1"], r["p2"])
            # Nhãn thoát nước không được gán vào ống đo ra cỡ khác (VD 'd48-DR' cạnh ống CHW DN65)
            if t["label"] in ("DR", "WP", "VP", "SW", "RW") and t["size"] and r["measured_od"]:
                if extract_size_num(t["size"]) != extract_size_num(od_to_nominal_size(r["measured_od"], t["material"] or "PVC")):
                    continue
            if d > max_dist:
                continue
            ang_pen = 0.0 if _ang_diff_180(t["rot"], r["ang180"]) <= 15.0 else 150.0
            score = d + ang_pen
            if score < best_score:
                best_score = score
                best_run = r
        if best_run is not None:
            if t["size"] and not best_run["size"]:
                best_run["size"] = t["size"]
                best_run["size_source"] = f"Nhãn Text ({t['raw_text']})"
            if t["material"] and not best_run["material"]:
                best_run["material"] = t["material"]
            if t["label"] and not best_run["label"]:
                best_run["label"] = t["label"]
            if t["z_mm"] is not None and best_run["z_mm"] == 0.0:
                best_run["z_mm"] = float(t["z_mm"])

    # 6. Lan truyền nhãn dọc các đoạn ống nối liền mạch (không vượt qua điểm đổi bề rộng 2/3 nét)
    adj: Dict[int, List[int]] = defaultdict(list)
    for i in range(len(pipe_runs)):
        ri = pipe_runs[i]
        tol_i = max(25.0, (ri["measured_od"] or 30.0) * 1.2)
        for j in range(i + 1, len(pipe_runs)):
            rj = pipe_runs[j]
            if ri["lay"] != rj["lay"]:
                continue
            if ri["measured_od"] and rj["measured_od"]:
                if abs(ri["measured_od"] - rj["measured_od"]) > max(8.0, 0.15 * max(ri["measured_od"], rj["measured_od"])):
                    continue
            tol = max(tol_i, (rj["measured_od"] or 30.0) * 1.2)
            connected = False
            for ep in (ri["p1"], ri["p2"]):
                d, _, _ = _pt_to_seg_dist(ep, rj["p1"], rj["p2"])
                if d <= tol:
                    connected = True
                    break
            if not connected:
                for ep in (rj["p1"], rj["p2"]):
                    d, _, _ = _pt_to_seg_dist(ep, ri["p1"], ri["p2"])
                    if d <= tol:
                        connected = True
                        break
            if connected:
                adj[i].append(j)
                adj[j].append(i)

    q = deque([r["id"] for r in pipe_runs if r["size"]])
    while q:
        u_id = q.popleft()
        ru = pipe_runs[u_id]
        for v_id in adj[u_id]:
            rv = pipe_runs[v_id]
            changed = False
            # Ống đã đo được bề rộng không nhận size/vật liệu lan từ nét không đo được
            if rv["measured_od"] and not ru["measured_od"]:
                continue
            if not rv["size"] and ru["size"]:
                rv["size"] = ru["size"]
                rv["size_source"] = f"Lan truyền từ tuyến nối ({ru['size']})"
                changed = True
            if not rv["material"] and ru["material"]:
                rv["material"] = ru["material"]
                changed = True
            if not rv["label"] and ru["label"]:
                rv["label"] = ru["label"]
            if rv["z_mm"] == 0.0 and ru["z_mm"] > 0.0:
                rv["z_mm"] = ru["z_mm"]
            if changed:
                q.append(v_id)

    # 7. Bổ sung kích thước & vật liệu theo ưu tiên: Tên Layer -> Đo bề rộng 2/3 nét -> Cảnh báo thiếu
    warnings: List[Dict[str, Any]] = []
    for r in pipe_runs:
        lay_info = parse_pipe_label(r["lay"])
        if not r["material"]:
            r["material"] = lay_info["material"] or default_mat
        if not r["label"]:
            r["label"] = lay_info["label"] or ""
        if r["z_mm"] == 0.0 and lay_info["z_mm"] is not None:
            r["z_mm"] = float(lay_info["z_mm"])
        if not r["size"]:
            if lay_info["size"]:
                r["size"] = lay_info["size"]
                r["size_source"] = f"Tên Layer ({r['lay']})"
            elif r["measured_od"]:
                r["size"] = od_to_nominal_size(r["measured_od"], r["material"])
                r["size_source"] = f"Đo bề rộng {r['draw_mode']} (W={r['measured_od']}mm)"
            else:
                r["size"] = "CHUA_RO_SIZE"
                r["size_source"] = "Chưa xác định (cần kiểm tra)"
                warnings.append({
                    "code": "RAW_PIPE_UNKNOWN_SIZE",
                    "handle": r["handles"][0] if r["handles"] else "",
                    "layer": r["lay"],
                    "detail": f"Ống {r['draw_mode']} không có nhãn/không đo được bề rộng",
                    "length_mm": round(r["len"], 1),
                })

    for r in pipe_runs:
        if not r["measured_od"]:
            continue
        by_w = od_to_nominal_size(r["measured_od"], r["material"])
        if not by_w or by_w.startswith("OD"):
            continue
        std = [o for o, _ in STEEL_OD_TO_DN] if map_pipe_material_key(r["material"]) == "STEEL" else PLASTIC_OD_SIZES[map_pipe_material_key(r["material"])]
        if min(abs(r["measured_od"] - o) for o in std) > 1.0:
            continue
        if r["size"] != by_w and r["size_source"].startswith(("Nhãn Text", "Tên Layer")):
            warnings.append({
                "code": "RAW_SIZE_CONFLICT",
                "handle": r["handles"][0] if r["handles"] else "",
                "layer": r["lay"],
                "detail": f"Nhãn ghi {r['size']} nhưng bề rộng {r['measured_od']}mm là {by_w} -> lấy theo bề rộng",
                "length_mm": round(r["len"], 1),
            })
        r["size"] = by_w
        r["size_source"] = f"Đo bề rộng {r['draw_mode']} (W={r['measured_od']}mm)"
    for (lay_, reason), (cnt, total) in sorted(skipped.items()):
        warnings.append({
            "code": "RAW_LINES_SKIPPED",
            "handle": "",
            "layer": lay_,
            "detail": f"Không tính {cnt} nét: {reason}",
            "length_mm": round(total, 1),
        })

    z_by_size: Dict[str, set] = defaultdict(set)
    for r in pipe_runs:
        if r["z_mm"] > 0:
            z_by_size[r["size"]].add(r["z_mm"])
    inferred: Dict[Tuple[str, float], float] = defaultdict(float)
    for r in pipe_runs:
        zs = z_by_size.get(r["size"], set())
        if r["z_mm"] == 0.0 and r["size"] != "CHUA_RO_SIZE" and r["measured_od"] and len(zs) == 1:
            r["z_mm"] = next(iter(zs))
            inferred[(r["size"], r["z_mm"])] += r["len"]
    for (sz_, z_), total in sorted(inferred.items()):
        warnings.append({
            "code": "RAW_Z_INFERRED", "handle": "", "layer": "",
            "detail": f"{sz_} không ghi cao độ, lấy Z={int(z_)}mm theo các đoạn cùng cỡ (cần kiểm tra)",
            "length_mm": round(total, 1),
        })

    # 8. Nhận diện PHỤ KIỆN KHÔNG BLOCK (theo 14 ký hiệu trong fitting mẫu.dxf)
    raw_fittings: Dict[Tuple[str, str, str, str, str], int] = defaultdict(int)

    def _nearest_run(pt: Tuple[float, float], lay: str = "", max_r: float = 350.0) -> Optional[Dict[str, Any]]:
        best = None
        bd = max_r
        for r in pipe_runs:
            if lay and r["lay"] != lay:
                continue
            d, _, _ = _pt_to_seg_dist(pt, r["p1"], r["p2"])
            if d < bd:
                bd = d
                best = r
        return best

    # 8A. Block thường không XDATA
    block_nodes: List[Tuple[float, float]] = []
    far_blocks: Dict[str, int] = defaultdict(int)
    elbow_spots: List[List[Any]] = []  # [điểm, cỡ, đã ghép với tê]
    for blk in raw.get("blocks", []):
        pb = parse_legacy_block_name(blk.get("name", ""))
        if pb and pb[1] == "ELBOW90" and "x" in blk:
            elbow_spots.append([(float(blk["x"]) * sf, float(blk["y"]) * sf), extract_size_num(pb[2]), False])
    joint_blocks: List[Tuple[Tuple[float, float], int, int]] = []
    for blk in raw.get("blocks", []):
        name = blk.get("name", "")
        parsed_b = parse_legacy_block_name(name)
        if not parsed_b:
            if name and not name.startswith("*"):
                far_blocks[f"{name} (không nhận dạng được tên)"] += 1
            continue
        b_mat, b_cat, b_sz = parsed_b
        lay_b = blk.get("lay", "0")
        if b_cat not in ("EQUIPMENT", "SUPPORT_DRAWN") and "x" in blk and pipe_runs:
            pt = (float(blk["x"]) * sf, float(blk["y"]) * sf)
            if min(_pt_to_seg_dist(pt, r["p1"], r["p2"])[0] for r in pipe_runs) > 1500.0:
                far_blocks[f"{name} (cách tuyến ống > 1,5m)"] += 1
                continue
            block_nodes.append(pt)
        b_sz = _canon_pair(b_sz)
        m_j = re.match(r"^(?:DN|D)(\d+)x(\d+)$", b_sz)
        if m_j and b_cat in ("TEE", "REDUCER", "Y45") and "x" in blk:
            joint_blocks.append(((float(blk["x"]) * sf, float(blk["y"]) * sf), int(m_j.group(1)), int(m_j.group(2))))
        src = f"Block ({name})"
        raw_fittings[(b_mat, b_cat, b_sz, lay_b, src)] += 1
        if b_cat == "TEE" and re.search(r"TEE[-_ ]?(UP|DOWN)", name.upper()):
            m_br = re.match(r"^(DN|D)(\d+)(?:x(\d+))?$", b_sz)
            br_sz = f"{m_br.group(1)}{m_br.group(3) or m_br.group(2)}" if m_br else b_sz
            # Cút đã vẽ chồng đúng vị trí tê thì không cộng thêm
            if "x" in blk:
                pt_t = (float(blk["x"]) * sf, float(blk["y"]) * sf)
                drawn = next((e for e in elbow_spots if not e[2] and e[1] == extract_size_num(br_sz) and _pt_dist(e[0], pt_t) <= 50.0), None)
                if drawn:
                    drawn[2] = True
                    continue
            raw_fittings[(b_mat, "ELBOW90", br_sz, lay_b, f"Cút đi kèm Tê up/down ({name})")] += 1
    for name, cnt in sorted(far_blocks.items()):
        warnings.append({"code": "RAW_BLOCK_NOT_COUNTED", "handle": "", "layer": "", "detail": f"{cnt} block {name}", "length_mm": 0})

    # 8B. Van bi / Van khóa từ ký hiệu bowtie
    for v in detected_valves:
        if any(_pt_dist(v["p"], bp) <= 400.0 for bp in block_nodes):
            continue
        nr = _nearest_run(v["p"], v["lay"], max_r=300.0) or _nearest_run(v["p"], "", max_r=300.0)
        v_mat = nr["material"] if nr else default_mat
        v_sz = nr["size"] if nr else "CHUA_RO_SIZE"
        raw_fittings[(v_mat, "VALVE", v_sz, v["lay"], "Ký hiệu Van (bowtie)")] += 1

    # 8C. Phụ kiện chuyển cao độ từ ký hiệu CIRCLE & cụm ARC đồng tâm
    handled_nodes: List[Tuple[float, float]] = []

    def _mark_node_handled(pt: Tuple[float, float]):
        handled_nodes.append(pt)

    def _is_node_handled(pt: Tuple[float, float], tol: float = 60.0) -> bool:
        return any(_pt_dist(pt, hp) <= tol for hp in handled_nodes) or any(
            _pt_dist(pt, bp) <= max(tol, 400.0) for bp in block_nodes
        )

    arc_used = set()
    for i, a1 in enumerate(arcs):
        if i in arc_used:
            continue
        group = [a1]
        arc_used.add(i)
        for j in range(i + 1, len(arcs)):
            if j in arc_used:
                continue
            a2 = arcs[j]
            if _pt_dist(a1["c"], a2["c"]) <= 3.0 and a1["lay"] == a2["lay"]:
                group.append(a2)
                arc_used.add(j)

        c_pt = a1["c"]
        if _is_node_handled(c_pt):
            continue
        radii = sorted(set(round(g["r"], 1) for g in group))
        if len(radii) >= 2:
            w_arc = radii[-1] - radii[0]
            avg_sweep = sum(g["sweep"] for g in group) / len(group)
            if 15.0 <= w_arc <= 650.0 and (75.0 <= avg_sweep <= 105.0 or 35.0 <= avg_sweep <= 55.0):
                nr = _nearest_run(c_pt, a1["lay"], max_r=radii[-1] + 250.0)
                f_mat = nr["material"] if nr else default_mat
                f_sz = (nr["size"] if nr and nr["size"] != "CHUA_RO_SIZE" else None) or od_to_nominal_size(w_arc, f_mat) or f"OD{int(round(w_arc))}"
                cat = "ELBOW90" if avg_sweep >= 65.0 else "ELBOW45"
                raw_fittings[(f_mat, cat, f_sz, a1["lay"], f"Cặp cung ARC {int(round(avg_sweep))}° (W={w_arc:.1f}mm)")] += 1
                _mark_node_handled(c_pt)
                continue

        tot_sweep = sum(g["sweep"] for g in group)
        if 160.0 <= tot_sweep <= 300.0 and a1["r"] <= 350.0:
            nr = _nearest_run(c_pt, a1["lay"], max_r=a1["r"] * 3.0 + 100.0)
            f_mat = nr["material"] if nr else default_mat
            f_sz = nr["size"] if nr else (od_to_nominal_size(a1["r"] * 2.0, f_mat) or "CHUA_RO_SIZE")
            touch_end = 0
            touch_mid = 0
            for r in pipe_runs:
                d, tc, _ = _pt_to_seg_dist(c_pt, r["p1"], r["p2"])
                if d <= max(a1["r"] * 2.0, 40.0):
                    if tc <= 0.1 or tc >= 0.9:
                        touch_end += 1
                    else:
                        touch_mid += 1
            if len(group) >= 2 or (touch_mid >= 1 and touch_end >= 1):
                raw_fittings[(f_mat, "TEE", f_sz, a1["lay"], "Ký hiệu Tê+Cút chuyển cao độ")] += 1
                raw_fittings[(f_mat, "ELBOW90", f_sz, a1["lay"], "Ký hiệu Tê+Cút chuyển cao độ")] += 1
            elif touch_end >= 2:
                raw_fittings[(f_mat, "ELBOW90", f_sz, a1["lay"], "Ký hiệu 2 Cút / Cút chuyển cao độ")] += 2
            else:
                raw_fittings[(f_mat, "ELBOW90", f_sz, a1["lay"], "Ký hiệu Cút xuống cuối tuyến")] += 1
            _mark_node_handled(c_pt)

    for ci in circles:
        if ci["r"] > 350.0 or ci["r"] < 3.0:
            continue
        c_pt = ci["c"]
        if _is_node_handled(c_pt, tol=max(ci["r"] * 2.0, 30.0)):
            continue
        nr = _nearest_run(c_pt, ci["lay"], max_r=ci["r"] * 3.0 + 100.0)
        if not nr:
            continue
        f_mat = nr["material"]
        f_sz = nr["size"] if nr["size"] != "CHUA_RO_SIZE" else (od_to_nominal_size(ci["r"] * 2.0, f_mat) or "CHUA_RO_SIZE")
        _, tc, _ = _pt_to_seg_dist(c_pt, nr["p1"], nr["p2"])
        if 0.12 < tc < 0.88:
            raw_fittings[(f_mat, "TEE", f_sz, ci["lay"], "Ký hiệu Tê + ống đứng (CIRCLE)")] += 1
        else:
            raw_fittings[(f_mat, "ELBOW90", f_sz, ci["lay"], "Ký hiệu Cút lên cuối tuyến (CIRCLE)")] += 1
        _mark_node_handled(c_pt)

    # 8D. Phụ kiện mặt bằng tại nút giao giữa các tuyến ống
    for i in range(len(pipe_runs)):
        ri = pipe_runs[i]
        tol_i = max(25.0, (ri["measured_od"] or 30.0) * 1.1)
        for j in range(i + 1, len(pipe_runs)):
            rj = pipe_runs[j]
            if ri["lay"] != rj["lay"]:
                continue
            tol = max(tol_i, (rj["measured_od"] or 30.0) * 1.1)

            ee_pt = None
            dir_i = dir_j = 0.0
            for pi_end, pi_other in ((ri["p1"], ri["p2"]), (ri["p2"], ri["p1"])):
                for pj_end, pj_other in ((rj["p1"], rj["p2"]), (rj["p2"], rj["p1"])):
                    if _pt_dist(pi_end, pj_end) <= tol:
                        ee_pt = ((pi_end[0] + pj_end[0]) * 0.5, (pi_end[1] + pj_end[1]) * 0.5)
                        dir_i = _angle_deg(pi_end, pi_other)
                        dir_j = _angle_deg(pj_end, pj_other)
                        break
                if ee_pt:
                    break

            if ee_pt:
                if _is_node_handled(ee_pt, tol=max(tol * 1.5, 60.0)):
                    continue
                ang_between = _ang_diff_360(dir_i, dir_j)
                f_mat = ri["material"]
                s1, s2 = ri["size"], rj["size"]
                n1, n2 = extract_size_num(s1), extract_size_num(s2)
                big_sz = s1 if n1 >= n2 else s2
                small_n = min(n1, n2)

                if 75.0 <= ang_between <= 105.0:
                    raw_fittings[(f_mat, "ELBOW90", big_sz, ri["lay"], "Nút rẽ 90° giữa 2 tuyến")] += 1
                    if s1 != s2 and s1 != "CHUA_RO_SIZE" and s2 != "CHUA_RO_SIZE":
                        raw_fittings[(f_mat, "REDUCER", f"{big_sz}x{small_n}", ri["lay"], "Đổi cỡ tại nút rẽ")] += 1
                    _mark_node_handled(ee_pt)
                elif 120.0 <= ang_between <= 150.0:
                    raw_fittings[(f_mat, "ELBOW45", big_sz, ri["lay"], "Nút rẽ 45° giữa 2 tuyến")] += 1
                    if s1 != s2 and s1 != "CHUA_RO_SIZE" and s2 != "CHUA_RO_SIZE":
                        raw_fittings[(f_mat, "REDUCER", f"{big_sz}x{small_n}", ri["lay"], "Đổi cỡ tại nút rẽ")] += 1
                    _mark_node_handled(ee_pt)
                elif ang_between >= 165.0 and s1 != s2 and s1 != "CHUA_RO_SIZE" and s2 != "CHUA_RO_SIZE":
                    raw_fittings[(f_mat, "REDUCER", f"{big_sz}x{small_n}", ri["lay"], "Đổi cỡ thẳng hàng")] += 1
                    _mark_node_handled(ee_pt)
                continue

            for r_br, r_mn in ((ri, rj), (rj, ri)):
                hit_t = None
                br_dir = 0.0
                for ep, other in ((r_br["p1"], r_br["p2"]), (r_br["p2"], r_br["p1"])):
                    d, tc, proj = _pt_to_seg_dist(ep, r_mn["p1"], r_mn["p2"])
                    if d <= tol and 0.08 < tc < 0.92:
                        hit_t = proj
                        br_dir = _angle_deg(ep, other)
                        break
                if hit_t and not _is_node_handled(hit_t, tol=max(tol * 1.5, 60.0)):
                    ad = _ang_diff_180(br_dir, r_mn["ang180"])
                    s_mn, s_br = r_mn["size"], r_br["size"]
                    n_br = extract_size_num(s_br)
                    tee_sz = s_mn if s_mn == s_br else f"{s_mn}x{n_br}"
                    if 75.0 <= ad <= 105.0:
                        raw_fittings[(r_mn["material"], "TEE", tee_sz, r_mn["lay"], "Nút rẽ nhánh 90° (Tê)")] += 1
                        _mark_node_handled(hit_t)
                    elif 30.0 <= ad <= 60.0:
                        raw_fittings[(r_mn["material"], "Y45", tee_sz, r_mn["lay"], "Nút rẽ nhánh 45° (Chạc Y)")] += 1
                        _mark_node_handled(hit_t)

    # 8E. Tự tính ống đứng phát sinh do chênh cao độ (VD: DN100 ở BOP=FL+3400 nối xuống DN65 ở BOP=FL+3200 -> +200mm cộng vào ỐNG NHÁNH / CỠ NHỎ HƠN DN65)
    raw_risers_agg: Dict[Tuple[str, str, str], float] = defaultdict(float)
    riser_checked = set()
    riser_cands: List[Tuple[Tuple[int, int], Dict[str, Any], float]] = []
    for i in range(len(pipe_runs)):
        ri = pipe_runs[i]
        if ri["z_mm"] <= 0:
            continue
        for j in range(i + 1, len(pipe_runs)):
            rj = pipe_runs[j]
            if rj["z_mm"] <= 0 or abs(ri["z_mm"] - rj["z_mm"]) < 10.0:
                continue
            # Chỉ tính khi 2 tuyến thực sự nối nhau (đầu chạm đầu hoặc đầu chạm thân)
            tol = max(80.0, (ri["measured_od"] or 40.0) * 1.8, (rj["measured_od"] or 40.0) * 1.8)
            touch = False
            branch_run = None
            # Kiểm tra đầu ri chạm thân rj -> ri là nhánh rẽ
            for ep in (ri["p1"], ri["p2"]):
                d_ij, tc_ij, _ = _pt_to_seg_dist(ep, rj["p1"], rj["p2"])
                if d_ij <= tol:
                    touch = True
                    if 0.05 < tc_ij < 0.95:
                        branch_run = ri
                    break
            # Kiểm tra đầu rj chạm thân ri -> rj là nhánh rẽ
            if not touch or branch_run is None:
                for ep in (rj["p1"], rj["p2"]):
                    d_ji, tc_ji, _ = _pt_to_seg_dist(ep, ri["p1"], ri["p2"])
                    if d_ji <= tol:
                        touch = True
                        if 0.05 < tc_ji < 0.95 and branch_run is None:
                            branch_run = rj
                        break
            if touch:
                # Quy tắc chuẩn MEP: khoảng chênh cao độ cộng vào ống nhánh (nếu rẽ Tê) hoặc ống có cỡ nhỏ hơn (VD: DN100 -> DN65 cộng vào DN65)
                if branch_run is None:
                    branch_run = ri if extract_size_num(ri["size"]) <= extract_size_num(rj["size"]) else rj
                pair_sig = (
                    min(ri["size"], rj["size"]),
                    max(ri["size"], rj["size"]),
                    int(round(min(ri["z_mm"], rj["z_mm"]))),
                    int(round(max(ri["z_mm"], rj["z_mm"]))),
                    branch_run["size"],
                )
                if pair_sig not in riser_checked:
                    riser_checked.add(pair_sig)
                    n_i, n_j = extract_size_num(ri["size"]), extract_size_num(rj["size"])
                    riser_cands.append(((max(n_i, n_j), min(n_i, n_j)), branch_run, abs(ri["z_mm"] - rj["z_mm"])))

    if joint_blocks:
        # Có tê/côn thu dạng block: chênh cao độ tính tại đúng mối nối, cộng vào cỡ nhỏ, mỗi cặp Z một lần
        done_z = set()
        for pt_j, big, small in joint_blocks:
            near = {}
            for n_ in (big, small):
                cand = [(_pt_to_seg_dist(pt_j, r["p1"], r["p2"])[0], r) for r in pipe_runs if extract_size_num(r["size"]) == n_ and r["z_mm"] > 0]
                if cand:
                    d_, r_ = min(cand, key=lambda c: c[0])
                    if d_ <= 800.0:
                        near[n_] = r_
            if len(near) == 2:
                dh = abs(near[big]["z_mm"] - near[small]["z_mm"])
                if dh >= 10.0 and (big, small, dh) not in done_z:
                    done_z.add((big, small, dh))
                    br = near[small]
                    raw_risers_agg[(br["material"], br["size"], br["lay"])] += dh
    else:
        for _pair, br, dh in riser_cands:
            raw_risers_agg[(br["material"], br["size"], br["lay"])] += dh

    # 9. Đóng gói kết quả tương thích cấu trúc BOQ chuẩn
    pipe_agg: Dict[Tuple[str, str, str, str, int, str, str], float] = defaultdict(float)
    for r in pipe_runs:
        key = (r["material"], r["size"], r["lay"], r["draw_mode"], int(round(r["z_mm"])), r["label"], r["size_source"])
        pipe_agg[key] += r["len"]

    raw_pipes_out = []
    for (mat, sz, lay, dmode, z_mm, lbl, src), l_mm in sorted(pipe_agg.items(), key=lambda x: (x[0][0], extract_size_num(x[0][1]))):
        raw_pipes_out.append({
            "sys": mat,
            "size": sz,
            "layer": lay,
            "draw_mode": dmode,
            "z_mm": z_mm,
            "label": lbl,
            "size_source": src,
            "length_mm": round(l_mm, 1),
        })

    raw_fittings_out = []
    for (mat, cat, sz, lay, src), qty in sorted(raw_fittings.items(), key=lambda x: (x[0][0], x[0][1], extract_size_num(x[0][2]))):
        raw_fittings_out.append({
            "sys": mat,
            "cat": cat,
            "dir": "",
            "size": sz,
            "layer": lay,
            "source": src,
            "qty": qty,
        })

    return {
        "meta": {
            **raw.get("meta", {}),
            "mode": "RAW_NO_XDATA",
            "pipe_style": style_u,
            "material_hint": mat_hint_u,
            "scale_factor": sf,
            "runs_detected": len(pipe_runs),
            "texts_matched": len(texts),
        },
        "pipe3": {"pipes": [], "risers": [], "fittings": []},
        "t4_tray": {"straights": [], "risers": [], "fittings": []},
        "ong1": {"pipes": [], "risers": [], "fittings": []},
        "iso": {"pipes": [], "fittings": []},
        "conduit": {"pipes": [], "boxes": []},
        "raw_pipes": {
            "pipes": raw_pipes_out,
            "risers": [
                {"sys": k[0], "size": k[1], "layer": k[2], "length_mm": round(v, 1)}
                for k, v in sorted(raw_risers_agg.items())
            ],
            "fittings": raw_fittings_out,
        },
        "warnings": warnings,
    }


# ==============================================================================
# TÍNH GIÁ ĐỠ (SUPPORT) THEO CAO ĐỘ ĐÁY SÀN TRÊN DO NGƯỜI DÙNG NHẬP
# ==============================================================================
def calculate_supports(
    boq: Dict[str, Any],
    norms: Dict[str, Any],
    ceiling_z_mm: Optional[float] = None,
    default_pipe_z_mm: Optional[float] = None,
) -> Dict[str, Any]:
    """
    Tính toàn bộ giá đỡ, ty ren, thanh V/U, nở đạn, cùm treo từ dữ liệu JSON (cả XDATA lẫn bản vẽ thô).
    Giá đỡ treo bắt từ cao độ đáy sàn trên (ceiling_z_mm) xuống cao độ ống (Z_ống).
    """
    defs = norms["defaults"]
    slab_z = float(ceiling_z_mm if ceiling_z_mm is not None else defs["ceiling_slab_z_mm"])
    def_pipe_z = float(default_pipe_z_mm) if default_pipe_z_mm is not None else None
    allow = float(defs["rod_extra_allowance_mm"])
    min_rod = float(defs["min_rod_length_mm"])
    riser_sp = float(defs["riser_clamp_spacing_m"])
    fit_extra = float(defs.get("fitting_extra_support_factor", 1.0))

    support_rows: List[Dict[str, Any]] = []
    mat_totals: Dict[Tuple[str, str], float] = defaultdict(float)

    def add_mat(name: str, unit: str, qty: float):
        if qty > 0:
            mat_totals[(name, unit)] += qty

    def _add_pipe_support_group(
        source_label: str,
        sys_name: str,
        mat_key: str,
        size_str: str,
        layer: str,
        len_m: float,
        z_mm: float,
        extra_fit_cnt: int,
    ):
        dn = extract_size_num(size_str)
        norm = pick_pipe_norm(norms, mat_key, dn)
        sp = float(norm["spacing_m"])
        base_sets = math.ceil(len_m / sp) if len_m > 0 else 0
        extra_sets = int(round(extra_fit_cnt * fit_extra))
        total_sets = base_sets + extra_sets
        rod_len_m, z_note = calc_rod_length_m(z_mm, slab_z, allow, min_rod, default_pipe_z_mm=def_pipe_z)
        total_rod_m = total_sets * int(norm["rods_per_set"]) * rod_len_m
        anchors = total_sets * int(norm["rods_per_set"])
        bar_m = 0.0
        if norm.get("steel_bar"):
            bar_len_m = (dn + float(norm.get("bar_extra_mm", 150))) / 1000.0
            bar_m = total_sets * bar_len_m
            add_mat(f"Thép hình {norm['steel_bar']} (giá đỡ ống)", "m", bar_m)

        add_mat(f"{norm['hanger_type']} {size_str}", "Bộ", total_sets)
        add_mat(f"Ty ren {norm['rod_size']}", "m", total_rod_m)
        add_mat(norm["anchor"], "Cái", anchors)
        add_mat(f"Êcu + Long đen {norm['rod_size']}", "Bộ", anchors * 2)

        support_rows.append({
            "source": source_label,
            "system": sys_name,
            "size": size_str,
            "layer": layer,
            "length_m": round(len_m, 2),
            "z_mm": int(z_mm),
            "spacing_m": sp,
            "base_sets": base_sets,
            "extra_sets": extra_sets,
            "total_sets": total_sets,
            "hanger_type": norm["hanger_type"],
            "rod_size": norm["rod_size"],
            "rods_per_set": int(norm["rods_per_set"]),
            "rod_len_each_m": rod_len_m,
            "total_rod_m": round(total_rod_m, 2),
            "steel_bar": norm.get("steel_bar", "-"),
            "steel_bar_m": round(bar_m, 2),
            "anchor_qty": anchors,
            "note": z_note,
        })

    # --- 1. Giá đỡ cho Ống 3 nét (PIPE3_DRAW) ---
    p3_fit_count = defaultdict(int)
    for f in boq.get("pipe3", {}).get("fittings", []):
        if f.get("cat") in ("TEE", "ELBOW90", "Y"):
            p3_fit_count[(f["sys"], extract_size_num(f.get("size")))] += int(f.get("qty", 0))

    for p in boq.get("pipe3", {}).get("pipes", []):
        sys_name = p["sys"]
        dn = extract_size_num(p["size"])
        _add_pipe_support_group(
            "Ống 3 nét", sys_name, map_pipe_material_key(sys_name),
            p["size"], p.get("layer", ""), float(p["length_mm"]) / 1000.0,
            float(p.get("z_mm", 0.0)), p3_fit_count.pop((sys_name, dn), 0),
        )

    for r in boq.get("pipe3", {}).get("risers", []):
        len_m = float(r["length_mm"]) / 1000.0
        sets = math.ceil(len_m / riser_sp) if len_m > 0 else 0
        add_mat(f"Giá đỡ / Cùm ống đứng {r['sys']} {r['size']}", "Bộ", sets)

    # --- 2. Giá đỡ cho Thang / Máng cáp (T4_TRAY) ---
    t4_fit_count = defaultdict(int)
    for f in boq.get("t4_tray", {}).get("fittings", []):
        if f.get("kind") in ("TEE", "CROSS", "ELBOW90", "ELBOWUP", "ELBOWDOWN"):
            t4_fit_count[(f["syst"], int(f.get("w1_mm", 0)))] += int(f.get("qty", 0))

    for s in boq.get("t4_tray", {}).get("straights", []):
        syst = s["syst"]
        w = int(s["width_mm"])
        len_m = float(s["length_mm"]) / 1000.0
        z_mm = float(s.get("z_mm", 0.0))
        norm = pick_tray_norm(norms, w)
        sp = float(norm["spacing_m"])
        base_sets = math.ceil(len_m / sp) if len_m > 0 else 0
        extra_sets = int(round(t4_fit_count.pop((syst, w), 0) * fit_extra))
        total_sets = base_sets + extra_sets
        rod_len_m, z_note = calc_rod_length_m(z_mm, slab_z, allow, min_rod, default_pipe_z_mm=def_pipe_z)
        total_rod_m = total_sets * int(norm["rods_per_set"]) * rod_len_m
        anchors = total_sets * int(norm["rods_per_set"])
        bar_len_m = (w + float(norm["bar_extra_mm"])) / 1000.0
        bar_m = total_sets * bar_len_m

        add_mat(f"Thép hình {norm['steel_bar']} (giá đỡ máng)", "m", bar_m)
        add_mat(f"Ty ren {norm['rod_size']}", "m", total_rod_m)
        add_mat(norm["anchor"], "Cái", anchors)
        add_mat(f"Êcu + Long đen {norm['rod_size']}", "Bộ", anchors * 3)

        support_rows.append({
            "source": "Thang/Máng điện",
            "system": syst,
            "size": f"W{w}",
            "layer": s.get("layer", ""),
            "length_m": round(len_m, 2),
            "z_mm": int(z_mm),
            "spacing_m": sp,
            "base_sets": base_sets,
            "extra_sets": extra_sets,
            "total_sets": total_sets,
            "hanger_type": f"Giá đỡ {norm['steel_bar']} (L={int(w + norm['bar_extra_mm'])}mm)",
            "rod_size": norm["rod_size"],
            "rods_per_set": int(norm["rods_per_set"]),
            "rod_len_each_m": rod_len_m,
            "total_rod_m": round(total_rod_m, 2),
            "steel_bar": norm["steel_bar"],
            "steel_bar_m": round(bar_m, 2),
            "anchor_qty": anchors,
            "note": z_note,
        })

    for r in boq.get("t4_tray", {}).get("risers", []):
        len_m = float(r["length_mm"]) / 1000.0
        sets = math.ceil(len_m / riser_sp) if len_m > 0 else 0
        add_mat(f"Giá đỡ máng đứng {r['syst']} W{int(r['width_mm'])}", "Bộ", sets)

    # --- 3. Giá đỡ cho Ống 1 nét (PIPE1_DRAW) ---
    for p in boq.get("ong1", {}).get("pipes", []):
        mat_key = map_pipe_material_key(p.get("grp", ""), p.get("mat", ""))
        _add_pipe_support_group(
            "Ống 1 nét", f"{p.get('mat', mat_key)} ({p.get('label', '')})".strip(), mat_key,
            p["size"], p.get("layer", ""), float(p["length_mm"]) / 1000.0,
            float(p.get("z_mm", 0.0)), 0,
        )

    # --- 4. Giá đỡ cho Ống bản vẽ thô không XDATA (1/2/3 nét) ---
    raw_fit_count = defaultdict(int)
    for f in boq.get("raw_pipes", {}).get("fittings", []):
        if f.get("cat") in ("TEE", "ELBOW90", "Y45"):
            raw_fit_count[(f["sys"], extract_size_num(f.get("size")))] += int(f.get("qty", 0))

    for p in boq.get("raw_pipes", {}).get("pipes", []):
        sys_name = p["sys"]
        dn = extract_size_num(p["size"])
        _add_pipe_support_group(
            f"Ống thô ({p.get('draw_mode', 'RAW')})",
            f"{sys_name} {p.get('label', '')}".strip(),
            map_pipe_material_key(sys_name),
            p["size"], p.get("layer", ""), float(p["length_mm"]) / 1000.0,
            float(p.get("z_mm", 0.0)), raw_fit_count.pop((sys_name, dn), 0),
        )

    # --- 5. Kẹp ống cho Ống điện Conduit (BILL_CONDUIT) ---
    cond_norm = norms["conduit_supports"]
    for c in boq.get("conduit", {}).get("pipes", []):
        len_m = float(c["length_mm"]) / 1000.0
        sp = float(cond_norm["spacing_m"])
        clamps = math.ceil(len_m / sp) if len_m > 0 else 0
        add_mat(f"{cond_norm['clamp_type']} {c['size']}", "Cái", clamps)
        add_mat("Vít nở nhựa + vít bắn kẹp ống điện", "Bộ", clamps * int(cond_norm["screw_per_clamp"]))

    summary_materials = [
        {"name": k[0], "unit": k[1], "qty": round(v, 2)}
        for k, v in sorted(mat_totals.items(), key=lambda x: (x[0][1], x[0][0]))
    ]
    return {
        "ceiling_z_mm": slab_z,
        "default_pipe_z_mm": def_pipe_z if def_pipe_z is not None else 0.0,
        "allowance_mm": allow,
        "min_rod_mm": min_rod,
        "support_rows": support_rows,
        "summary_materials": summary_materials,
    }


# ==============================================================================
# XUẤT EXCEL BOQ CHUYÊN NGHIỆP (CÔNG THỨC ĐỘNG)
# ==============================================================================
_THIN = Side(border_style="thin", color="D0D7DE")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
_ZEBRA_FILL = PatternFill("solid", fgColor="F7F9FC")
_WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
_HDR_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F4E78")
_BOLD_FONT = Font(name="Calibri", size=11, bold=True)
_BODY_FONT = Font(name="Calibri", size=10)


def _style_table(ws, title: str, headers: List[str], rows: List[List[Any]], col_widths: List[int], num_cols: Dict[int, str]):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    c_title = ws.cell(1, 1, title)
    c_title.font = _TITLE_FONT
    c_title.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    for ci, h in enumerate(headers, 1):
        cell = ws.cell(3, ci, h)
        cell.font = _HDR_FONT
        cell.fill = _HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER
    ws.row_dimensions[3].height = 26

    for ri, row in enumerate(rows, 4):
        fill = _ZEBRA_FILL if ri % 2 == 1 else None
        for ci, val in enumerate(row, 1):
            cell = ws.cell(ri, ci, val)
            cell.font = _BODY_FONT
            cell.border = _BORDER
            if fill:
                cell.fill = fill
            if ci in num_cols:
                cell.number_format = num_cols[ci]
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif ci == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[ri].height = 20

    for ci, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A4"


def normalize_fittings_and_nipples(
    fittings: List[Dict[str, Any]],
    norms: Dict[str, Any],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Chuẩn hóa danh sách phụ kiện (cả PIPE3 XDATA lẫn bản vẽ thô):
      - Tách riêng nhóm SUPPORT_DRAWN (support, support-chanel) và EQUIPMENT (DDC_B_1, AHU...)
      - Nhận diện lại các block 'OTHER' thực chất là VAN (BA32E, BA15E, BG65P) hoặc MẶT BÍCH (FLG_40A...)
      - Tự động tính KÉP REN (NIPPLE) = SL_Van * nipples_per_threaded_valve cho van nối ren nằm giữa ống.
    Trả về: (clean_fittings, drawn_supports, equipment_items)
    """
    defs = norms.get("defaults", {})
    max_thd_dn = int(defs.get("threaded_valve_max_dn", 50))
    nip_per_v = int(defs.get("nipples_per_threaded_valve", 2))

    clean: List[Dict[str, Any]] = []
    drawn_sup: List[Dict[str, Any]] = []
    equips: List[Dict[str, Any]] = []
    nipples_agg: Dict[Tuple[str, str, str], int] = defaultdict(int)

    for f in fittings:
        sys_n = f.get("sys", "STEEL")
        cat = str(f.get("cat", "OTHER")).upper()
        sz = str(f.get("size", ""))
        qty = int(f.get("qty", 0))
        lay = f.get("layer", "")
        src_note = f.get("source", "") or f.get("dir", "")
        orig_name = sz

        if cat == "OTHER":
            parsed = parse_legacy_block_name(sz)
            if parsed:
                _, new_cat, new_sz = parsed
                cat = new_cat
                sz = new_sz

        if cat == "SUPPORT_DRAWN":
            drawn_sup.append({"sys": sys_n, "name": sz, "layer": lay, "qty": qty})
            continue
        if cat == "EQUIPMENT":
            equips.append({"sys": sys_n, "name": sz, "layer": lay, "qty": qty})
            continue

        clean.append({
            "sys": sys_n,
            "cat": cat,
            "size": sz,
            "layer": lay,
            "qty": qty,
            "source": src_note,
        })

        # Tự cộng Kép ren (Nipple) cho van ren nằm giữa ống
        if cat == "VALVE" and nip_per_v > 0:
            dn = extract_size_num(sz)
            if is_threaded_valve(orig_name, dn, max_threaded_dn=max_thd_dn):
                nipples_agg[(sys_n, sz, lay)] += qty * nip_per_v

    for (sys_n, sz, lay), n_qty in sorted(nipples_agg.items(), key=lambda x: (x[0][0], extract_size_num(x[0][1]))):
        clean.append({
            "sys": sys_n,
            "cat": "NIPPLE",
            "size": sz,
            "layer": lay,
            "qty": n_qty,
            "source": f"Van ren × {nip_per_v} (do van nằm giữa ống)",
        })

    return clean, drawn_sup, equips


def build_cad_items_for_compare(boq: Dict[str, Any], norms: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Tổng hợp toàn bộ hạng mục từ bản vẽ CAD (cả XDATA lẫn bản vẽ thô) để so sánh với BOQ mẫu/Excel đang mở."""
    items: List[Dict[str, Any]] = []

    # 1. PIPE3_DRAW
    for p in boq.get("pipe3", {}).get("pipes", []):
        items.append({"cat": "PIPE", "label": f"Ống {p['sys']}", "size": p["size"], "unit": "m", "qty": float(p["length_mm"]) / 1000.0})
    for r in boq.get("pipe3", {}).get("risers", []):
        items.append({"cat": "PIPE", "label": f"Ống {r['sys']}", "size": r["size"], "unit": "m", "qty": float(r["length_mm"]) / 1000.0, "note": "Gồm ống đứng chênh cao độ"})
    p3_clean, _, _ = normalize_fittings_and_nipples(boq.get("pipe3", {}).get("fittings", []), norms)
    for f in p3_clean:
        cat_m = "Y45" if f["cat"] == "Y" else f["cat"]
        items.append({"cat": cat_m, "size": f["size"], "unit": "Cái", "qty": f["qty"], "note": f.get("source", "")})

    # 2. T4_TRAY
    for s in boq.get("t4_tray", {}).get("straights", []):
        items.append({"cat": "TRAY", "label": f"Thang/Máng {s['syst']}", "size": f"W{int(s['width_mm'])}", "unit": "m", "qty": float(s["length_mm"]) / 1000.0})
    for r in boq.get("t4_tray", {}).get("risers", []):
        items.append({"cat": "TRAY", "label": f"Thang/Máng {r['syst']}", "size": f"W{int(r['width_mm'])}", "unit": "m", "qty": float(r["length_mm"]) / 1000.0})
    for f in boq.get("t4_tray", {}).get("fittings", []):
        dim = f"W{int(f['w1_mm'])}xW{int(f['w2_mm'])}" if int(f.get("w2_mm", 0)) > 0 else f"W{int(f['w1_mm'])}"
        items.append({"cat": f["kind"], "size": dim, "unit": "Cái", "qty": f["qty"]})

    # 3. ONG1
    for p in boq.get("ong1", {}).get("pipes", []):
        items.append({"cat": "PIPE", "label": f"Ống {p.get('mat', '')}".strip(), "size": p["size"], "unit": "m", "qty": float(p["length_mm"]) / 1000.0})
    for r in boq.get("ong1", {}).get("risers", []):
        items.append({"cat": "PIPE", "label": f"Ống {r.get('mat', '')}".strip(), "size": r["size"], "unit": "m", "qty": float(r["length_mm"]) / 1000.0})
    ong1_map = {"CUT90": "ELBOW90", "CUT45": "ELBOW45", "TEE": "TEE", "Y45": "Y45", "REDUCER": "REDUCER", "VALVE": "VALVE", "CAP": "CAP"}
    for f in boq.get("ong1", {}).get("fittings", []):
        dim = f"{f['s1']}x{f['s2']}" if f.get("s2") else f["s1"]
        items.append({"cat": ong1_map.get(f["kind"], f["kind"]), "size": dim, "unit": "Cái", "qty": f["qty"]})

    # 4. ISO
    for p in boq.get("iso", {}).get("pipes", []):
        items.append({"cat": "PIPE", "label": f"Ống ISO {p.get('label', '')}".strip(), "size": p["size"], "unit": "m", "qty": float(p["length_mm"]) / 1000.0})
    for f in boq.get("iso", {}).get("fittings", []):
        items.append({"cat": f["kind"], "size": f["size"], "unit": "Cái", "qty": f["qty"]})

    # 5. CONDUIT
    for p in boq.get("conduit", {}).get("pipes", []):
        items.append({"cat": "CONDUIT", "size": p["size"], "unit": "m", "qty": float(p["length_mm"]) / 1000.0})
    for b in boq.get("conduit", {}).get("boxes", []):
        items.append({"cat": "BOX", "size": b["size"], "unit": "Cái", "qty": b["qty"]})

    # 6. RAW_PIPES (bản vẽ không XDATA)
    for p in boq.get("raw_pipes", {}).get("pipes", []):
        items.append({"cat": "PIPE", "label": f"Ống {p['sys']}", "size": p["size"], "unit": "m", "qty": float(p["length_mm"]) / 1000.0, "note": p.get("size_source", "")})
    for r in boq.get("raw_pipes", {}).get("risers", []):
        items.append({"cat": "PIPE", "label": f"Ống {r['sys']}", "size": r["size"], "unit": "m", "qty": float(r["length_mm"]) / 1000.0, "note": "Cộng ống đứng chênh cao độ BOP"})
    raw_clean, _, _ = normalize_fittings_and_nipples(boq.get("raw_pipes", {}).get("fittings", []), norms)
    for f in raw_clean:
        cat_m = "Y45" if f["cat"] == "Y" else f["cat"]
        items.append({"cat": cat_m, "size": f["size"], "unit": "Cái", "qty": f["qty"], "note": f.get("source", "")})

    return items


def export_boq_excel(
    boq: Dict[str, Any],
    norms: Dict[str, Any],
    output_xlsx: str,
    ceiling_z_mm: Optional[float] = None,
    default_pipe_z_mm: Optional[float] = None,
    compare_boq: str = "",
    compare_sheet: str = "",
) -> Dict[str, Any]:
    """Xuất toàn bộ BOQ (cả XDATA 5 hệ lẫn bản vẽ thô không XDATA) + Giá đỡ + Cảnh báo ra Excel công thức động."""
    sup = calculate_supports(
        boq, norms, ceiling_z_mm=ceiling_z_mm, default_pipe_z_mm=default_pipe_z_mm
    )
    wb = openpyxl.Workbook()

    # --- Sheet 1: Dinh_Muc ---
    ws_dm = wb.active
    ws_dm.title = "Dinh_Muc"
    defs = norms["defaults"]
    dm_rows = [
        [1, "Cao độ đáy sàn trên (H_sàn - nơi bắt nở đạn)", sup["ceiling_z_mm"], "mm", "Người dùng nhập -> chỉnh ô này chiều dài ty ren tự cập nhật"],
        [2, "Cao độ ống mặc định (khi ống chưa có Z XDATA)", sup["default_pipe_z_mm"], "mm", "Nếu = 0 thì ống chưa có Z tạm tính ty 1.2m"],
        [3, "Đoạn dự phòng ty ren (ngàm nở + đai ốc)", sup["allowance_mm"], "mm", "Mặc định 250 mm"],
        [4, "Chiều dài ty ren tối thiểu", sup["min_rod_mm"], "mm", "Mặc định 500 mm"],
        [5, "Hệ số hao hụt Ống (3 nét, 1 nét, ISO, thô)", defs["pipe_wastage_pct"] / 100.0, "%", "Mặc định 5%"],
        [6, "Hệ số hao hụt Thang/Máng cáp", defs["tray_wastage_pct"] / 100.0, "%", "Mặc định 3%"],
        [7, "Hệ số hao hụt Ống điện Conduit", defs["conduit_wastage_pct"] / 100.0, "%", "Mặc định 5%"],
    ]
    _style_table(
        ws_dm,
        "THÔNG SỐ ĐỊNH MỨC THI CÔNG MEP (CẬP NHẬT TẠI ĐÂY ĐỂ TỰ ĐỘNG TÍNH LẠI BOQ)",
        ["STT", "Thông số", "Giá trị", "Đơn vị", "Ghi chú"],
        dm_rows,
        [6, 42, 14, 10, 56],
        {3: "#,##0.00"},
    )
    for r in (8, 9, 10):
        ws_dm.cell(r, 3).number_format = "0.0%"

    # --- Sheet 2: Ong_3_Net ---
    ws_p3 = wb.create_sheet("Ong_3_Net")
    p3_rows: List[List[Any]] = []
    idx = 1
    p3_pipe_agg: Dict[Tuple[str, str], float] = defaultdict(float)
    for p in boq.get("pipe3", {}).get("pipes", []):
        p3_pipe_agg[(p["sys"], p["size"])] += float(p["length_mm"]) / 1000.0
    for r in boq.get("pipe3", {}).get("risers", []):
        p3_pipe_agg[(r["sys"], r["size"])] += float(r["length_mm"]) / 1000.0
    for (sys_n, sz), l_m in sorted(p3_pipe_agg.items(), key=lambda x: (x[0][0], extract_size_num(x[0][1]))):
        row_num = 3 + idx
        p3_rows.append([idx, sys_n, "Ống (ngang + đứng)", sz, "m", round(l_m, 2), f"=ROUND(F{row_num}*(1+Dinh_Muc!$C$8),2)"])
        idx += 1
    cat_vi = {
        "ELBOW90": "Cút 90°", "ELBOW45": "Cút 45°", "TEE": "Tê",
        "REDUCER": "Côn thu", "Y": "Chạc Y", "Y45": "Chạc Y 45°",
        "VALVE": "Van bi / Van khóa", "NIPPLE": "Kép ren (Nipple = Van × 2)",
        "FLANGE": "Mặt bích", "CAP": "Nắp bịt / Nút bịt", "OTHER": "Phụ kiện khác"
    }
    p3_clean_fits, p3_drawn_sup, p3_equips = normalize_fittings_and_nipples(
        boq.get("pipe3", {}).get("fittings", []), norms
    )
    p3_fit_agg: Dict[Tuple[str, str, str], int] = defaultdict(int)
    for f in p3_clean_fits:
        p3_fit_agg[(f["sys"], f["cat"], f["size"])] += int(f["qty"])
    for (sys_n, cat, sz), qty in sorted(p3_fit_agg.items(), key=lambda x: (x[0][0], x[0][1], extract_size_num(x[0][2]))):
        row_num = 3 + idx
        p3_rows.append([idx, sys_n, cat_vi.get(cat, cat), sz, "Cái", qty, f"=F{row_num}"])
        idx += 1
    _style_table(
        ws_p3,
        "BẢNG KHỐI LƯỢNG ỐNG 3 NÉT & PHỤ KIỆN (PIPE3_DRAW)",
        ["STT", "Hệ ống", "Hạng mục", "Kích thước", "ĐVT", "KL bản vẽ", "KL đặt hàng (gồm hao hụt)"],
        p3_rows,
        [6, 12, 24, 22, 8, 14, 24],
        {6: "#,##0.00", 7: "#,##0.00"},
    )

    # --- Sheet 3: Mang_Dien ---
    ws_t4 = wb.create_sheet("Mang_Dien")
    t4_rows: List[List[Any]] = []
    idx = 1
    t4_agg: Dict[Tuple[str, int], float] = defaultdict(float)
    for s in boq.get("t4_tray", {}).get("straights", []):
        t4_agg[(s["syst"], int(s["width_mm"]))] += float(s["length_mm"]) / 1000.0
    for r in boq.get("t4_tray", {}).get("risers", []):
        t4_agg[(r["syst"], int(r["width_mm"]))] += float(r["length_mm"]) / 1000.0
    for (syst, w), l_m in sorted(t4_agg.items()):
        row_num = 3 + idx
        t4_rows.append([idx, syst, "Thang/Máng thẳng + đứng", f"W{w}", "m", round(l_m, 2), f"=ROUND(F{row_num}*(1+Dinh_Muc!$C$9),2)"])
        idx += 1
    t4_kind_vi = {
        "ELBOW90": "Cút 90°", "ELBOW45": "Cút 45°", "TEE": "Tê", "CROSS": "Chữ thập",
        "REDUCER": "Côn thu", "ELBOWUP": "Cút lên (Up)", "ELBOWDOWN": "Cút xuống (Down)"
    }
    t4_fagg: Dict[Tuple[str, str, int, int], int] = defaultdict(int)
    for f in boq.get("t4_tray", {}).get("fittings", []):
        t4_fagg[(f["syst"], f["kind"], int(f["w1_mm"]), int(f["w2_mm"]))] += int(f["qty"])
    for (syst, kind, w1, w2), qty in sorted(t4_fagg.items()):
        row_num = 3 + idx
        dim = f"W{w1}xW{w2}" if w2 > 0 else f"W{w1}"
        t4_rows.append([idx, syst, t4_kind_vi.get(kind, kind), dim, "Cái", qty, f"=F{row_num}"])
        idx += 1
    _style_table(
        ws_t4,
        "BẢNG KHỐI LƯỢNG THANG / MÁNG CÁP & PHỤ KIỆN (T4_TRAY)",
        ["STT", "Hệ thống", "Hạng mục", "Kích thước", "ĐVT", "KL bản vẽ", "KL đặt hàng (gồm hao hụt)"],
        t4_rows,
        [6, 12, 26, 16, 8, 14, 24],
        {6: "#,##0.00", 7: "#,##0.00"},
    )

    # --- Sheet 4: Ong_1_Net ---
    ws_p1 = wb.create_sheet("Ong_1_Net")
    p1_rows: List[List[Any]] = []
    idx = 1
    p1_pagg: Dict[Tuple[str, str, str, str], float] = defaultdict(float)
    for p in boq.get("ong1", {}).get("pipes", []):
        p1_pagg[(p["grp"], p["mat"], p["label"], p["size"])] += float(p["length_mm"]) / 1000.0
    for r in boq.get("ong1", {}).get("risers", []):
        p1_pagg[(r["grp"], r["mat"], r["label"], r["size"])] += float(r["length_mm"]) / 1000.0
    for (grp, mat, lbl, sz), l_m in sorted(p1_pagg.items(), key=lambda x: (x[0][0], x[0][1], extract_size_num(x[0][3]))):
        row_num = 3 + idx
        p1_rows.append([idx, grp, mat, f"Ống {lbl}".strip(), sz, "m", round(l_m, 2), f"=ROUND(G{row_num}*(1+Dinh_Muc!$C$8),2)"])
        idx += 1
    p1_fagg: Dict[Tuple[str, str, str, str, str], int] = defaultdict(int)
    for f in boq.get("ong1", {}).get("fittings", []):
        p1_fagg[(f["grp"], f["mat"], f["kind"], f["s1"], f["s2"])] += int(f["qty"])
    for (grp, mat, kind, s1, s2), qty in sorted(p1_fagg.items()):
        row_num = 3 + idx
        dim = f"{s1}x{s2}" if s2 else s1
        p1_rows.append([idx, grp, mat, kind, dim, "Cái", qty, f"=G{row_num}"])
        idx += 1
    _style_table(
        ws_p1,
        "BẢNG KHỐI LƯỢNG ỐNG 1 NÉT & PHỤ KIỆN (PIPE1_DRAW)",
        ["STT", "Nhóm", "Vật liệu", "Hạng mục", "Kích thước", "ĐVT", "KL bản vẽ", "KL đặt hàng"],
        p1_rows,
        [6, 10, 18, 22, 16, 8, 14, 16],
        {7: "#,##0.00", 8: "#,##0.00"},
    )

    # --- Sheet 5: Ong_ISO ---
    ws_iso = wb.create_sheet("Ong_ISO")
    iso_rows: List[List[Any]] = []
    idx = 1
    for p in boq.get("iso", {}).get("pipes", []):
        row_num = 3 + idx
        iso_rows.append([idx, f"Ống {p['label']}".strip(), p["size"], "m", round(float(p["length_mm"]) / 1000.0, 2), f"=ROUND(E{row_num}*(1+Dinh_Muc!$C$8),2)"])
        idx += 1
    for f in boq.get("iso", {}).get("fittings", []):
        row_num = 3 + idx
        iso_rows.append([idx, f["kind"], f["size"], "Cái", int(f["qty"]), f"=E{row_num}"])
        idx += 1
    _style_table(
        ws_iso,
        "BẢNG KHỐI LƯỢNG ỐNG ISOMETRIC (ISO_DRAW)",
        ["STT", "Hạng mục", "Kích thước", "ĐVT", "KL bản vẽ", "KL đặt hàng"],
        iso_rows,
        [6, 26, 18, 8, 14, 16],
        {5: "#,##0.00", 6: "#,##0.00"},
    )

    # --- Sheet 6: Ong_Conduit ---
    ws_cd = wb.create_sheet("Ong_Conduit")
    cd_rows: List[List[Any]] = []
    idx = 1
    for p in boq.get("conduit", {}).get("pipes", []):
        row_num = 3 + idx
        cd_rows.append([idx, "Ống luồn dây điện PVC", p["size"], "m", round(float(p["length_mm"]) / 1000.0, 2), f"=ROUND(E{row_num}*(1+Dinh_Muc!$C$10),2)"])
        idx += 1
    box_vi = {
        "BOX_1WAY": "Hộp chia 1 ngả", "BOX_2WAY_90": "Hộp chia 2 ngả vuông",
        "BOX_2WAY_STR": "Hộp chia 2 ngả thẳng", "BOX_3WAY": "Hộp chia 3 ngả", "BOX_4WAY": "Hộp chia 4 ngả"
    }
    for b in boq.get("conduit", {}).get("boxes", []):
        row_num = 3 + idx
        cd_rows.append([idx, box_vi.get(b["kind"], b["kind"]), b["size"], "Cái", int(b["qty"]), f"=E{row_num}"])
        idx += 1
    _style_table(
        ws_cd,
        "BẢNG KHỐI LƯỢNG ỐNG CONDUIT & HỘP CHIA ĐIỆN (BILL_CONDUIT)",
        ["STT", "Hạng mục", "Kích thước", "ĐVT", "KL bản vẽ", "KL đặt hàng"],
        cd_rows,
        [6, 28, 14, 8, 14, 16],
        {5: "#,##0.00", 6: "#,##0.00"},
    )

    # --- Sheet 7: Ong_Khong_XDATA ---
    raw_rows: List[List[Any]] = []
    raw_pipes_data = boq.get("raw_pipes", {})
    if raw_pipes_data.get("pipes") or raw_pipes_data.get("fittings"):
        ws_raw = wb.create_sheet("Ong_Khong_XDATA")
        idx = 1
        for p in raw_pipes_data.get("pipes", []):
            row_num = 3 + idx
            raw_rows.append([
                idx, p["sys"], f"Ống {p.get('draw_mode', '')} {p.get('label', '')}".strip(),
                p["size"], p.get("layer", ""), "m", round(float(p["length_mm"]) / 1000.0, 2),
                f"=ROUND(G{row_num}*(1+Dinh_Muc!$C$8),2)", p.get("size_source", "")
            ])
            idx += 1
        for r in raw_pipes_data.get("risers", []):
            row_num = 3 + idx
            raw_rows.append([
                idx, r["sys"], "Ống đứng (chênh cao độ BOP)",
                r["size"], r.get("layer", ""), "m", round(float(r["length_mm"]) / 1000.0, 2),
                f"=ROUND(G{row_num}*(1+Dinh_Muc!$C$8),2)", "Tự tính từ chênh cao độ nhãn BOP/Z"
            ])
            idx += 1
        raw_clean_fits, _, _ = normalize_fittings_and_nipples(raw_pipes_data.get("fittings", []), norms)
        for f in raw_clean_fits:
            row_num = 3 + idx
            raw_rows.append([
                idx, f["sys"], cat_vi.get(f["cat"], f["cat"]),
                f["size"], f.get("layer", ""), "Cái", int(f["qty"]),
                f"=G{row_num}", f.get("source", "")
            ])
            idx += 1
        _style_table(
            ws_raw,
            "BẢNG KHỐI LƯỢNG BẢN VẼ KHÔNG XDATA (NHẬN DIỆN 1/2/3 NÉT, NHÃN & KÝ HIỆU)",
            ["STT", "Vật liệu", "Hạng mục", "Kích thước", "Layer", "ĐVT", "KL bản vẽ", "KL đặt hàng", "Nguồn nhận diện (kiểm soát)"],
            raw_rows,
            [6, 12, 24, 16, 18, 8, 12, 14, 34],
            {7: "#,##0.00", 8: "#,##0.00"},
        )

    # --- Sheet 8: Gia_Do_Vat_Tu_Phu ---
    ws_gd = wb.create_sheet("Gia_Do_Vat_Tu_Phu")
    gd_rows: List[List[Any]] = []
    for i, sr in enumerate(sup["support_rows"], 1):
        r = 3 + i
        f_base = f"=ROUNDUP(F{r}/H{r},0)"
        f_tot_sets = f"=I{r}+J{r}"
        f_rod_each = (
            f'=IF(G{r}>0,MAX(Dinh_Muc!$C$7,(Dinh_Muc!$C$4-G{r}+Dinh_Muc!$C$6))/1000,'
            f'IF(Dinh_Muc!$C$5>0,MAX(Dinh_Muc!$C$7,(Dinh_Muc!$C$4-Dinh_Muc!$C$5+Dinh_Muc!$C$6))/1000,1.2))'
        )
        f_rod_tot = f"=ROUND(K{r}*N{r}*O{r},2)"
        f_anchor = f"=K{r}*N{r}"
        gd_rows.append([
            i, sr["source"], sr["system"], sr["size"], sr["layer"],
            sr["length_m"], sr["z_mm"], sr["spacing_m"],
            f_base, sr["extra_sets"], f_tot_sets,
            sr["hanger_type"], sr["rod_size"], sr["rods_per_set"],
            f_rod_each, f_rod_tot, sr["steel_bar"], sr["steel_bar_m"], f_anchor, sr["note"],
        ])
    _style_table(
        ws_gd,
        "BẢNG TÍNH GIÁ ĐỠ, TY REN, THÉP HÌNH & NỞ ĐẠN (TREO TỪ SÀN TRÊN H_SÀN XUỐNG ỐNG Z)",
        [
            "STT", "Nguồn", "Hệ thống", "Kích thước", "Layer",
            "Dài (m)", "Cao độ ống Z (mm)", "Bước giá đỡ (m)",
            "Bộ cơ bản", "Gia cố PK", "Tổng số bộ",
            "Loại giá đỡ / Cùm", "Cỡ ty", "Ty/bộ",
            "Dài 1 ty (m)", "Tổng ty (m)", "Thép hình", "Tổng thép (m)", "Nở đạn (cái)", "Ghi chú tính cao độ"
        ],
        gd_rows,
        [5, 18, 16, 12, 16, 10, 16, 14, 11, 11, 12, 26, 8, 8, 12, 12, 12, 14, 12, 38],
        {6: "#,##0.00", 7: "#,##0", 8: "0.0", 9: "#,##0", 10: "#,##0", 11: "#,##0", 14: "0", 15: "0.00", 16: "#,##0.00", 18: "#,##0.00", 19: "#,##0"},
    )

    start_sum = 5 + len(gd_rows)
    ws_gd.cell(start_sum, 1, "TỔNG HỢP VẬT TƯ PHỤ GIÁ ĐỠ (CỘNG DỒN TỪ TẤT CẢ CÁC HỆ)").font = _BOLD_FONT
    sum_hdrs = ["STT", "Tên vật tư phụ", "Đơn vị", "Tổng khối lượng"]
    for ci, h in enumerate(sum_hdrs, 1):
        c = ws_gd.cell(start_sum + 1, ci, h)
        c.font = _HDR_FONT
        c.fill = _HDR_FILL
        c.border = _BORDER
    for si, sm in enumerate(sup["summary_materials"], 1):
        rr = start_sum + 1 + si
        ws_gd.cell(rr, 1, si).border = _BORDER
        ws_gd.cell(rr, 2, sm["name"]).border = _BORDER
        ws_gd.cell(rr, 3, sm["unit"]).border = _BORDER
        c_q = ws_gd.cell(rr, 4, sm["qty"])
        c_q.border = _BORDER
        c_q.number_format = "#,##0.00"

    # --- Sheet 9: Canh_Bao_Loi ---
    ws_w = wb.create_sheet("Canh_Bao_Loi")
    w_rows = [
        [i, w.get("code", ""), w.get("handle", ""), w.get("layer", ""), w.get("detail", ""), round(float(w.get("length_mm", 0.0)) / 1000.0, 2)]
        for i, w in enumerate(boq.get("warnings", []), 1)
    ]
    _style_table(
        ws_w,
        "DANH SÁCH ĐỐI TƯỢNG CẦN KIỂM TRA / THIẾU XDATA / CHƯA RÕ SIZE",
        ["STT", "Mã cảnh báo", "Handle CAD", "Layer", "Chi tiết / Block", "Chiều dài sót (m)"],
        w_rows,
        [6, 26, 14, 22, 34, 18],
        {6: "#,##0.00"},
    )
    for r in range(4, 4 + len(w_rows)):
        for c in range(1, 7):
            ws_w.cell(r, c).fill = _WARN_FILL

    # --- Sheet 0: Tong_Hop ---
    ws_th = wb.create_sheet("Tong_Hop", 0)
    meta = boq.get("meta", {})
    th_rows = [
        [1, "Bản vẽ nguồn", meta.get("drawing", ""), "", meta.get("mode", "XDATA")],
        [2, "Không gian / Đơn vị CAD", f"{meta.get('space', 'Model')} | {meta.get('insunits_name', 'mm')}", "", ""],
        [3, "Cao độ đáy sàn trên (H_sàn - người dùng nhập)", "=Dinh_Muc!C4", "mm", "Chỉnh tại sheet Dinh_Muc"],
        [4, "Cao độ ống mặc định (khi chưa có Z XDATA)", "=Dinh_Muc!C5", "mm", "Chỉnh tại sheet Dinh_Muc"],
        [5, "Ống 3 nét XDATA (số hạng mục)", len(p3_rows), "Dòng", "Xem sheet Ong_3_Net"],
        [6, "Thang / Máng cáp XDATA (số hạng mục)", len(t4_rows), "Dòng", "Xem sheet Mang_Dien"],
        [7, "Ống 1 nét XDATA (số hạng mục)", len(p1_rows), "Dòng", "Xem sheet Ong_1_Net"],
        [8, "Ống Isometric XDATA (số hạng mục)", len(iso_rows), "Dòng", "Xem sheet Ong_ISO"],
        [9, "Ống Conduit & Hộp chia (số hạng mục)", len(cd_rows), "Dòng", "Xem sheet Ong_Conduit"],
        [10, "Bản vẽ thường không XDATA (số hạng mục)", len(raw_rows), "Dòng", "Xem sheet Ong_Khong_XDATA (nếu có)"],
        [11, "Tổng số bộ giá đỡ ống & máng", f"=SUM(Gia_Do_Vat_Tu_Phu!K4:K{max(4, 3 + len(gd_rows))})" if gd_rows else 0, "Bộ", "Công thức động"],
        [12, "Tổng chiều dài ty ren các loại", f"=SUM(Gia_Do_Vat_Tu_Phu!P4:P{max(4, 3 + len(gd_rows))})" if gd_rows else 0, "m", "Tính theo H_sàn - Z_ống"],
        [13, "Số đối tượng cảnh báo cần kiểm tra", len(w_rows), "Đối tượng", "Xem sheet Canh_Bao_Loi"],
    ]
    _style_table(
        ws_th,
        "TỔNG HỢP KHỐI LƯỢNG CƠ ĐIỆN (CAD AI CONNECT MEP)",
        ["STT", "Hạng mục tổng hợp", "Giá trị", "Đơn vị", "Ghi chú"],
        th_rows,
        [6, 42, 22, 12, 32],
        {3: "#,##0.00"},
    )

    # --- Sheet so sánh BOQ (nếu người dùng có bản BOQ đang mở hoặc truyền file đối chiếu) ---
    cmp_summary = None
    if compare_boq and str(compare_boq).strip():
        ref_boq = load_reference_boq(str(compare_boq).strip(), sheet_name=compare_sheet)
        tol_pct = float(norms.get("defaults", {}).get("boq_compare_tolerance_pct", 2.0))
        cad_cmp_items = build_cad_items_for_compare(boq, norms)
        cmp_res = compare_boq_datasets(cad_cmp_items, ref_boq, tolerance_pct=tol_pct)
        write_comparison_sheet(wb, cmp_res)
        cmp_summary = {
            "ref_workbook": cmp_res["ref_workbook"],
            "stats": cmp_res["stats"],
            "compared_rows": len(cmp_res["rows"]),
        }

    wb.save(output_xlsx)
    res_out = {
        "output_xlsx": os.path.abspath(output_xlsx),
        "ceiling_z_mm": sup["ceiling_z_mm"],
        "default_pipe_z_mm": sup["default_pipe_z_mm"],
        "warnings_count": len(w_rows),
        "support_sets_total": sum(r["total_sets"] for r in sup["support_rows"]),
        "total_rod_m": round(sum(r["total_rod_m"] for r in sup["support_rows"]), 2),
        "summary_materials": sup["summary_materials"],
    }
    if cmp_summary is not None:
        res_out["comparison"] = cmp_summary
    return res_out


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Cad AI Connect MEP BOQ & Support Excel Exporter")
    parser.add_argument("boq_json", help="Đường dẫn file cadai_boq.json hoặc cadai_raw.json")
    parser.add_argument("output_xlsx", help="Đường dẫn file Excel BOQ đầu ra")
    parser.add_argument("--raw", action="store_true", help="Chế độ đọc bản vẽ thô không XDATA")
    parser.add_argument("--pipe-style", default="AUTO", choices=["AUTO", "1LINE", "2LINE", "3LINE"])
    parser.add_argument("--material", default="AUTO", choices=["AUTO", "STEEL", "PVC", "PPR", "HDPE"])
    parser.add_argument("--scale", type=float, default=1.0)
    parser.add_argument("--norms", default=None, help="Đường dẫn file mep_norms.json")
    parser.add_argument("--ceiling-z", type=float, required=True, help="Cao độ đáy sàn trên (mm) bắt buộc")
    parser.add_argument("--default-pipe-z", type=float, default=None, help="Cao độ ống mặc định (mm) khi chưa có XDATA")
    args = parser.parse_args()

    with open(args.boq_json, "r", encoding="utf-8") as f:
        data = json.load(f)
    if args.raw:
        data = analyze_raw_drawing(data, pipe_style=args.pipe_style, material_hint=args.material, scale_factor=args.scale)
    norms_data = load_norms(args.norms)
    result = export_boq_excel(
        data, norms_data, args.output_xlsx,
        ceiling_z_mm=args.ceiling_z,
        default_pipe_z_mm=args.default_pipe_z,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
