"""
cadai_mcp_server.py - MCP Server đầy đủ cho Cad AI Connect (AutoCAD & ZWCAD)
Gồm 4 bộ công cụ hợp nhất (tổng 92 tool):
  A. FULL CÔNG CỤ MẶC ĐỊNH CỦA AUTOCAD / ZWCAD (59 tool `cad_*`):
     - Quản lý bản vẽ & Khung nhìn (info, list/use/new/open/save, undo, redo, zoom)
     - Đọc & Kiểm tra (get_selection, list_layers, list_blocks, list_entities, get_entity, measure, count_blocks, find_duplicates)
     - Vẽ cơ bản (line, polyline, polyline3d, rectangle, circle, arc, ellipse, spline, point, text, mtext, hatch, insert_block, create_block)
     - Ghi kích thước & Ghi chú (dim_linear, dim_aligned, dim_radius, dim_diameter, dim_angular, leader)
     - Chỉnh sửa (move, copy, rotate, scale, mirror, offset, array_rect, array_polar, fillet, chamfer, explode, join, set_props, delete)
     - Layer & Tương tác (manage_layer, pick_points, pick_objects, run_command, run_lisp)
     - Hệ lưới trục kết cấu (cad_scan_grids, cad_grid_point, cad_grid_path)
  B. BỘ CÔNG CỤ CHUYÊN NGÀNH CƠ ĐIỆN MEP (16 tool `cadai_*`):
     - Kiểm tra LISP, Bóc khối lượng chuẩn XDATA 5 hệ, Bóc bản vẽ thường không XDATA (1/2/3 nét),
       Tính giá đỡ (Support) theo cao độ đáy sàn trên (H_sàn - Z_ống), Xuất Excel BOQ công thức động,
       Khoanh lỗi thiếu dữ liệu và Vẽ tự động 5 hệ MEP gắn sẵn XDATA.
  C. AUTOLISP STUDIO — MÔI TRƯỜNG VIẾT & QUẢN LÝ LISP TÍCH HỢP (14 tool):
     - Runtime Bridge: info, get_selection
     - Knowledge Base: kb_search, kb_save_snippet (ưu tiên đồng bộ XDATA PIPE3_DRAW cho ống & fitting)
     - Composer: lisp_compose, lisp_explain, lisp_refactor
     - Validator: lisp_check, lisp_guard
     - Project Manager: lisp_save, lisp_test (trên bản vẽ nháp), lisp_rollback, lisp_history, lisp_package
  D. QUẢN LÝ SKILL NGƯỜI DÙNG (3 tool — dùng cho skill `tao-skill`):
     - list_skills (tránh trùng), get_skill (đọc skill cũ khi sửa), save_skill (lưu sau khi duyệt, có kiểm tra an toàn)

Chạy server:
    python cadai_mcp_server.py --cad autocad
    python cadai_mcp_server.py --cad zwcad
"""
from __future__ import annotations

import argparse
import json
import os
import tempfile
import time
from typing import Any, Dict, List, Optional

from mcp.server.fastmcp import FastMCP

import cadai_cad_ops as cad
from cadai_grid_ops import detect_grids, resolve_grid_path, resolve_grid_point

try:
    from cadai_autolisp_studio import register_autolisp_studio
except ImportError:
    register_autolisp_studio = None

try:
    from cadai_skill_tools import register_skill_tools
except ImportError:
    register_skill_tools = None
from cadai_boq_compare import (
    compare_boq_datasets,
    load_reference_boq,
    read_open_excel_boq,
)
from cadai_mep_engine import (
    analyze_raw_drawing,
    build_cad_items_for_compare,
    build_hybrid_boq,
    calculate_supports,
    export_boq_excel,
    load_norms,
)

try:
    import pythoncom
    import win32com.client
except ImportError:
    pythoncom = None
    win32com = None


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BOQ_BRIDGE_LSP = os.path.join(BASE_DIR, "cadai_boq_bridge.lsp")
DRAW_BRIDGE_LSP = os.path.join(BASE_DIR, "cadai_draw_bridge.lsp")
DEFAULT_NORMS = os.path.join(BASE_DIR, "mep_norms.json")
SKILLS_DIR = os.environ.get("CADAI_SKILLS_DIR", os.path.join(BASE_DIR, "skills"))

CAD_PROGIDS = {
    "autocad": ["AutoCAD.Application"] + [
        f"AutoCAD.Application.{v}" for v in ("26", "25.1", "25", "24.3", "24.2", "24.1", "24", "23.1", "23")
    ],
    "zwcad": ["ZWCAD.Application"] + [
        f"ZWCAD.Application.{y}" for y in ("2026", "2025", "2024", "2023", "2022")
    ],
}


class CADBridge:
    """Cầu nối COM an toàn tới phiên AutoCAD hoặc ZWCAD đang mở."""

    def __init__(self, cad_type: str = "autocad"):
        self.cad_type = cad_type.lower()

    def get_app(self):
        if win32com is None:
            raise RuntimeError("Thiếu thư viện pywin32. Chạy: pip install pywin32")
        pythoncom.CoInitialize()
        last_err = None
        for prog_id in CAD_PROGIDS.get(self.cad_type, ["AutoCAD.Application"]):
            try:
                return win32com.client.GetActiveObject(prog_id)
            except Exception as exc:
                last_err = exc
        raise RuntimeError(
            f"Không kết nối được {self.cad_type.upper()} qua COM ({last_err}). "
            "Hãy đảm bảo phần mềm đang mở, không bị hộp thoại/bản quyền chặn và không chạy khác quyền Admin."
        )

    def get_app_and_doc(self):
        app = self.get_app()
        if app.Documents.Count == 0:
            raise RuntimeError(f"{self.cad_type.upper()} đang mở nhưng chưa có bản vẽ nào. Hãy mở 1 file .dwg trước.")
        return app, app.ActiveDocument

    @staticmethod
    def _lsp_path(path: str) -> str:
        return path.replace("\\", "/")

    def send_lisp(self, expr: str) -> None:
        _, doc = self.get_app_and_doc()
        doc.SendCommand(f"{expr}\n")

    def ensure_bridges_loaded(self) -> None:
        cmds = []
        if os.path.exists(BOQ_BRIDGE_LSP):
            p = self._lsp_path(BOQ_BRIDGE_LSP)
            cmds.append(f'(if (or (not cadai:scan-raw) (not (numberp *cadai:bridge-ver*)) (< *cadai:bridge-ver* 9)) (load "{p}"))')
        if os.path.exists(DRAW_BRIDGE_LSP):
            p = self._lsp_path(DRAW_BRIDGE_LSP)
            cmds.append(f'(if (not cadai:draw-ong1) (load "{p}"))')
        if cmds:
            self.send_lisp("(progn " + " ".join(cmds) + " (princ))")
            time.sleep(0.25)

    @staticmethod
    def _flatten_lisp(code: str) -> str:
        """Loại bỏ comment ';' ngoài chuỗi và gom nhiều dòng thành 1 dòng an toàn cho SendCommand."""
        out_lines = []
        for raw_line in code.splitlines():
            in_str = False
            esc = False
            buf = []
            for ch in raw_line:
                if in_str:
                    buf.append(ch)
                    if esc:
                        esc = False
                    elif ch == "\\":
                        esc = True
                    elif ch == '"':
                        in_str = False
                else:
                    if ch == ";":
                        break
                    if ch == '"':
                        in_str = True
                    buf.append(ch)
            line_clean = "".join(buf).strip()
            if line_clean:
                out_lines.append(line_clean)
        return " ".join(out_lines)

    def run_lisp_expr(self, expression: str, timeout_s: float = 20.0) -> Dict[str, Any]:
        """Chạy biểu thức AutoLISP (hỗ trợ nhiều dòng, dấu {}, comment) không dùng .format() và không phụ thuộc ca:jstr."""
        fd, tmp_out = tempfile.mkstemp(prefix="cadai_lisp_", suffix=".txt")
        os.close(fd)
        if os.path.exists(tmp_out):
            os.remove(tmp_out)
        lsp_out = self._lsp_path(tmp_out)
        flat_expr = self._flatten_lisp(expression)
        if not flat_expr:
            return {"ok": False, "error": "Biểu thức LISP trống."}

        wrapper = (
            "(progn "
            f"(setq _ca_r (vl-catch-all-apply (function (lambda () {flat_expr})))) "
            f'(setq _ca_f (open "{lsp_out}" "w")) '
            "(if _ca_f (progn "
            "  (if (vl-catch-all-error-p _ca_r) "
            '    (progn (write-line "ERR" _ca_f) (write-line (vl-catch-all-error-message _ca_r) _ca_f)) '
            '    (progn (write-line "OK" _ca_f) (write-line (vl-princ-to-string _ca_r) _ca_f))) '
            "  (close _ca_f))) (princ))"
        )

        # Nếu biểu thức ngắn -> gửi trực tiếp (không cần load file, tránh cảnh báo SECURELOAD)
        # Nếu biểu thức quá dài -> ghi file tạm trong BASE_DIR (nằm sẵn trong TRUSTEDPATHS) rồi load
        tmp_lsp = None
        try:
            if len(wrapper) <= 3500:
                self.send_lisp(wrapper)
            else:
                tmp_lsp = os.path.join(BASE_DIR, f"_cadai_tmp_{int(time.time() * 1000) % 100000}.lsp")
                with open(tmp_lsp, "w", encoding="utf-8") as lf:
                    lf.write(wrapper + "\n")
                self.send_lisp(f'(load "{self._lsp_path(tmp_lsp)}")')

            deadline = time.time() + timeout_s
            while time.time() < deadline:
                if os.path.exists(tmp_out) and os.path.getsize(tmp_out) > 0:
                    time.sleep(0.08)
                    with open(tmp_out, "r", encoding="utf-8", errors="replace") as rf:
                        lines = rf.read().splitlines()
                    os.remove(tmp_out)
                    status = lines[0].strip() if lines else "ERR"
                    payload = "\n".join(lines[1:]) if len(lines) > 1 else ""
                    if status == "OK":
                        return {"ok": True, "result": payload}
                    return {"ok": False, "error": payload or "Lỗi thực thi AutoLISP"}
                time.sleep(0.1)
            raise TimeoutError(
                "CAD không phản hồi sau khi chạy LISP. Kiểm tra xem CAD có đang dừng ở lệnh/hộp thoại DCL hoặc biểu thức thiếu dấu ngoặc không."
            )
        finally:
            if tmp_lsp and os.path.exists(tmp_lsp):
                try:
                    os.remove(tmp_lsp)
                except OSError:
                    pass

    def call_lisp_json(self, expr_template: str, timeout_s: float = 15.0) -> Dict[str, Any]:
        """Gọi biểu thức LISP ghi kết quả ra file JSON tạm rồi đọc lại."""
        self.ensure_bridges_loaded()
        fd, tmp_path = tempfile.mkstemp(prefix="cadai_", suffix=".json")
        os.close(fd)
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        lsp_out = self._lsp_path(tmp_path)
        self.send_lisp(expr_template.replace("{out}", lsp_out))

        deadline = time.time() + timeout_s
        while time.time() < deadline:
            if os.path.exists(tmp_path) and os.path.getsize(tmp_path) > 0:
                time.sleep(0.1)
                with open(tmp_path, "r", encoding="utf-8", errors="replace") as f:
                    raw = f.read()
                try:
                    data = json.loads(raw)
                    os.remove(tmp_path)
                    return data
                except json.JSONDecodeError:
                    time.sleep(0.15)
            time.sleep(0.1)
        raise TimeoutError(
            "CAD không phản hồi trong thời gian chờ. Kiểm tra xem CAD có đang dừng ở lệnh/hộp thoại DCL nào không."
        )


def create_server(cad_type: str = "autocad") -> FastMCP:
    mcp = FastMCP(f"cad-ai-connect-{cad_type}")
    bridge = CADBridge(cad_type)

    # ==========================================================================
    # PHẦN A: FULL CÔNG CỤ MẶC ĐỊNH CỦA AUTOCAD / ZWCAD (59 TOOLS)
    # ==========================================================================

    # --- A1. Quản lý bản vẽ & Khung nhìn ---
    @mcp.tool()
    def cad_info() -> Dict[str, Any]:
        """Đọc thông tin bản vẽ đang mở (tên file, đường dẫn, đơn vị INSUNITS, layer hiện hành, phạm vi, số đối tượng)."""
        app, doc = bridge.get_app_and_doc()
        return cad.op_info(app, doc)

    @mcp.tool()
    def cad_list_drawings() -> Dict[str, Any]:
        """Liệt kê toàn bộ các bản vẽ (.dwg) đang mở trong phiên CAD."""
        return cad.op_list_drawings(bridge.get_app())

    @mcp.tool()
    def cad_use_drawing(name: str) -> Dict[str, Any]:
        """Chuyển sang làm việc với một bản vẽ đang mở khác theo tên file."""
        return cad.op_use_drawing(bridge.get_app(), name)

    @mcp.tool()
    def cad_new_drawing(template: str = "") -> Dict[str, Any]:
        """Tạo một bản vẽ mới (.dwg)."""
        return cad.op_new_drawing(bridge.get_app(), template=template)

    @mcp.tool()
    def cad_open_drawing(file_path: str, read_only: bool = False) -> Dict[str, Any]:
        """Mở một file .dwg từ ổ đĩa."""
        return cad.op_open_drawing(bridge.get_app(), file_path=file_path, read_only=read_only)

    @mcp.tool()
    def cad_save(save_as: str = "") -> Dict[str, Any]:
        """Lưu bản vẽ hiện tại (hoặc Save As sang đường dẫn mới). Phải chờ người dùng xác nhận trước khi gọi."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_save_drawing(doc, save_as=save_as)

    @mcp.tool()
    def cad_undo(steps: int = 1) -> Dict[str, Any]:
        """Hoàn tác (UNDO) một hoặc nhiều bước vừa thực hiện."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_undo(doc, steps=steps)

    @mcp.tool()
    def cad_redo(steps: int = 1) -> Dict[str, Any]:
        """Làm lại (REDO) bước vừa hoàn tác."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_redo(doc, steps=steps)

    @mcp.tool()
    def cad_zoom(
        mode: str = "extents",
        p1: Optional[List[float]] = None,
        p2: Optional[List[float]] = None,
        handle: str = "",
    ) -> Dict[str, Any]:
        """Thu phóng khung nhìn: mode = 'extents' | 'all' | 'window' (cần p1, p2) | 'object' (cần handle)."""
        app, doc = bridge.get_app_and_doc()
        return cad.op_zoom(app, doc, mode=mode, p1=p1, p2=p2, handle=handle)

    # --- A2. Đọc, Chọn & Đo đối tượng ---
    @mcp.tool()
    def cad_get_selection(detailed: bool = True) -> Dict[str, Any]:
        """Đọc danh sách đối tượng đang được người dùng chọn (highlight) trên màn hình CAD."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_get_selection(doc, detailed=detailed)

    @mcp.tool()
    def cad_list_layers() -> Dict[str, Any]:
        """Liệt kê tất cả các Layer trong bản vẽ cùng màu, trạng thái bật/tắt, đóng băng, khóa và nét vẽ."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_list_layers(doc)

    @mcp.tool()
    def cad_list_blocks() -> Dict[str, Any]:
        """Liệt kê tất cả các định nghĩa Block có trong bản vẽ."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_list_blocks(doc)

    @mcp.tool()
    def cad_list_entities(
        entity_type: str = "",
        layer: str = "",
        window: Optional[List[float]] = None,
        limit: int = 200,
        offset: int = 0,
    ) -> Dict[str, Any]:
        """Liệt kê đối tượng trong bản vẽ, hỗ trợ lọc theo entity_type ('Line','Polyline','Circle','Text','BlockReference'...), layer, cửa sổ [xmin,ymin,xmax,ymax] và phân trang."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_list_entities(doc, entity_type=entity_type, layer=layer, window=window, limit=limit, offset=offset)

    @mcp.tool()
    def cad_get_entity(handle: str) -> Dict[str, Any]:
        """Đọc đầy đủ thuộc tính hình học, bounding box, Attribute và Dynamic Block Properties của 1 đối tượng theo handle."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_get_entity(doc, handle=handle)

    @mcp.tool()
    def cad_measure(handles: List[str]) -> Dict[str, Any]:
        """Đo chiều dài và diện tích của danh sách handle kèm tổng chiều dài / tổng diện tích."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_measure(doc, handles=handles)

    @mcp.tool()
    def cad_count_blocks(layer: str = "", block_name: str = "") -> Dict[str, Any]:
        """Đếm số lượng Block (gom theo EffectiveName, hỗ trợ Dynamic Block), có thể lọc theo layer hoặc tên block."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_count_blocks(doc, layer=layer, block_name=block_name)

    @mcp.tool()
    def cad_find_duplicates(layer: str = "", tolerance: float = 0.5) -> Dict[str, Any]:
        """Tìm các đối tượng LINE, CIRCLE, INSERT bị vẽ trùng lặp vị trí trên bản vẽ."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_find_duplicates(doc, layer=layer, tolerance=tolerance)

    # --- A3. Vẽ cơ bản đầy đủ (Draw) ---
    @mcp.tool()
    def cad_draw_line(
        p1: List[float],
        p2: List[float],
        layer: str = "",
        color: Optional[int] = None,
        linetype: str = "",
    ) -> Dict[str, Any]:
        """Vẽ đoạn thẳng LINE từ p1 [x,y(,z)] đến p2 [x,y(,z)]."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_line(doc, p1, p2, layer=layer, color=color, linetype=linetype)

    @mcp.tool()
    def cad_draw_polyline(
        points: List[List[float]],
        closed: bool = False,
        width: float = 0.0,
        layer: str = "",
        color: Optional[int] = None,
        linetype: str = "",
    ) -> Dict[str, Any]:
        """Vẽ đa tuyến 2D (LWPOLYLINE) qua danh sách tọa độ points [[x1,y1], [x2,y2], ...]."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_polyline(doc, points, closed=closed, width=width, layer=layer, color=color, linetype=linetype)

    @mcp.tool()
    def cad_draw_polyline3d(
        points: List[List[float]],
        closed: bool = False,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Vẽ đa tuyến 3D (3DPOLYLINE) qua danh sách tọa độ [[x1,y1,z1], ...]."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_polyline3d(doc, points, closed=closed, layer=layer, color=color)

    @mcp.tool()
    def cad_draw_rectangle(
        p1: List[float],
        p2: List[float],
        layer: str = "",
        color: Optional[int] = None,
        linetype: str = "",
    ) -> Dict[str, Any]:
        """Vẽ hình chữ nhật kín (RECTANGLE / LWPOLYLINE) từ 2 góc đối diện p1, p2."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_rectangle(doc, p1, p2, layer=layer, color=color, linetype=linetype)

    @mcp.tool()
    def cad_draw_circle(
        center: List[float],
        radius: float,
        layer: str = "",
        color: Optional[int] = None,
        linetype: str = "",
    ) -> Dict[str, Any]:
        """Vẽ đường tròn CIRCLE theo tâm center [x,y(,z)] và bán kính radius."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_circle(doc, center, radius, layer=layer, color=color, linetype=linetype)

    @mcp.tool()
    def cad_draw_arc(
        center: List[float],
        radius: float,
        start_angle_deg: float,
        end_angle_deg: float,
        layer: str = "",
        color: Optional[int] = None,
        linetype: str = "",
    ) -> Dict[str, Any]:
        """Vẽ cung tròn ARC theo tâm, bán kính, góc đầu và góc cuối (độ, ngược chiều kim đồng hồ)."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_arc(doc, center, radius, start_angle_deg, end_angle_deg, layer=layer, color=color, linetype=linetype)

    @mcp.tool()
    def cad_draw_ellipse(
        center: List[float],
        major_axis_vec: List[float],
        radius_ratio: float = 0.5,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Vẽ hình elip ELLIPSE theo tâm, vector bán trục lớn [dx,dy,0] và tỷ lệ trục nhỏ/trục lớn (0..1]."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_ellipse(doc, center, major_axis_vec, radius_ratio, layer=layer, color=color)

    @mcp.tool()
    def cad_draw_spline(
        points: List[List[float]],
        start_tangent: Optional[List[float]] = None,
        end_tangent: Optional[List[float]] = None,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Vẽ đường cong trơn SPLINE đi qua danh sách điểm points."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_spline(doc, points, start_tangent=start_tangent, end_tangent=end_tangent, layer=layer, color=color)

    @mcp.tool()
    def cad_draw_point(point: List[float], layer: str = "", color: Optional[int] = None) -> Dict[str, Any]:
        """Vẽ đối tượng điểm POINT tại tọa độ point [x,y(,z)]."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_point(doc, point, layer=layer, color=color)

    @mcp.tool()
    def cad_draw_text(
        text: str,
        position: List[float],
        height: float = 250.0,
        rotation_deg: float = 0.0,
        layer: str = "",
        color: Optional[int] = None,
        style: str = "",
    ) -> Dict[str, Any]:
        """Viết chữ đơn dòng TEXT tại position với chiều cao height và góc xoay rotation_deg."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_text(doc, text, position, height=height, rotation_deg=rotation_deg, layer=layer, color=color, style=style)

    @mcp.tool()
    def cad_draw_mtext(
        text: str,
        position: List[float],
        width: float = 2000.0,
        height: float = 250.0,
        rotation_deg: float = 0.0,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Viết chữ nhiều dòng MTEXT tại position với bề rộng khung width và chiều cao chữ height."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_mtext(doc, text, position, width=width, height=height, rotation_deg=rotation_deg, layer=layer, color=color)

    @mcp.tool()
    def cad_draw_hatch(
        pattern: str = "ANSI31",
        scale: float = 1.0,
        angle_deg: float = 0.0,
        boundary_handles: Optional[List[str]] = None,
        boundary_points: Optional[List[List[float]]] = None,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Tô mặt cắt HATCH (pattern: 'SOLID', 'ANSI31', 'ANSI37', 'AR-CONC'...) theo danh sách handle bao kín hoặc boundary_points."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_hatch(
            doc, pattern=pattern, scale=scale, angle_deg=angle_deg,
            boundary_handles=boundary_handles, boundary_points=boundary_points,
            layer=layer, color=color,
        )

    @mcp.tool()
    def cad_insert_block(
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
        """Chèn Block (tên block trong bản vẽ hoặc đường dẫn file .dwg), hỗ trợ điền sẵn giá trị Attributes."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_insert_block(
            doc, block_name=block_name, position=position,
            scale_x=scale_x, scale_y=scale_y, scale_z=scale_z,
            rotation_deg=rotation_deg, attributes=attributes,
            layer=layer, color=color,
        )

    @mcp.tool()
    def cad_create_block(block_name: str, base_point: List[float], handles: List[str]) -> Dict[str, Any]:
        """Đóng gói các đối tượng (handles) thành một định nghĩa Block mới tại điểm gốc base_point."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_create_block(doc, block_name=block_name, base_point=base_point, handles=handles)

    # --- A4. Ghi kích thước & Ghi chú (Dimensions & Leaders) ---
    @mcp.tool()
    def cad_dim_linear(
        p1: List[float],
        p2: List[float],
        text_point: List[float],
        orientation: str = "horizontal",
        angle_deg: float = 0.0,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Ghi kích thước thẳng (DIMLINEAR): orientation = 'horizontal' | 'vertical' | 'rotated'."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_dim_linear(doc, p1, p2, text_point, orientation=orientation, angle_deg=angle_deg, layer=layer, color=color)

    @mcp.tool()
    def cad_dim_aligned(
        p1: List[float],
        p2: List[float],
        text_point: List[float],
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Ghi kích thước song song theo đoạn nghiêng (DIMALIGNED)."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_dim_aligned(doc, p1, p2, text_point, layer=layer, color=color)

    @mcp.tool()
    def cad_dim_radius(
        center: List[float],
        chord_point: List[float],
        leader_length: float = 0.0,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Ghi kích thước bán kính (DIMRADIUS) cho đường tròn / cung tròn."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_dim_radius(doc, center, chord_point, leader_length=leader_length, layer=layer, color=color)

    @mcp.tool()
    def cad_dim_diameter(
        chord_p1: List[float],
        chord_p2: List[float],
        leader_length: float = 0.0,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Ghi kích thước đường kính (DIMDIAMETER) từ 2 điểm đối diện trên đường tròn."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_dim_diameter(doc, chord_p1, chord_p2, leader_length=leader_length, layer=layer, color=color)

    @mcp.tool()
    def cad_dim_angular(
        vertex: List[float],
        p1: List[float],
        p2: List[float],
        text_point: List[float],
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Ghi kích thước góc (DIMANGULAR) giữa 2 tia xuất phát từ đỉnh vertex qua p1 và p2."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_dim_angular(doc, vertex, p1, p2, text_point, layer=layer, color=color)

    @mcp.tool()
    def cad_draw_leader(
        points: List[List[float]],
        text: str = "",
        text_height: float = 250.0,
        layer: str = "",
        color: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Vẽ đường dẫn ghi chú mũi tên (LEADER) kèm chữ MTEXT tại điểm cuối."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_draw_leader(doc, points, text=text, text_height=text_height, layer=layer, color=color)

    # --- A5. Chỉnh sửa đối tượng đầy đủ (Modify) ---
    @mcp.tool()
    def cad_move(handles: List[str], dx: float, dy: float, dz: float = 0.0) -> Dict[str, Any]:
        """Di chuyển (MOVE) danh sách đối tượng theo vector (dx, dy, dz)."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_move(doc, handles, dx, dy, dz=dz)

    @mcp.tool()
    def cad_copy(handles: List[str], dx: float, dy: float, dz: float = 0.0) -> Dict[str, Any]:
        """Sao chép (COPY) danh sách đối tượng theo vector (dx, dy, dz)."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_copy(doc, handles, dx, dy, dz=dz)

    @mcp.tool()
    def cad_rotate(handles: List[str], base_point: List[float], angle_deg: float) -> Dict[str, Any]:
        """Xoay (ROTATE) danh sách đối tượng quanh base_point một góc angle_deg (độ)."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_rotate(doc, handles, base_point, angle_deg)

    @mcp.tool()
    def cad_scale(handles: List[str], base_point: List[float], factor: float) -> Dict[str, Any]:
        """Phóng to / thu nhỏ (SCALE) danh sách đối tượng quanh base_point theo hệ số factor."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_scale(doc, handles, base_point, factor)

    @mcp.tool()
    def cad_mirror(handles: List[str], p1: List[float], p2: List[float], delete_source: bool = False) -> Dict[str, Any]:
        """Lấy đối xứng (MIRROR) danh sách đối tượng qua trục p1-p2."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_mirror(doc, handles, p1, p2, delete_source=delete_source)

    @mcp.tool()
    def cad_offset(handle: str, distance: float) -> Dict[str, Any]:
        """Tạo đối tượng song song (OFFSET) cách đối tượng gốc một khoảng distance (dương/âm để chọn phía)."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_offset(doc, handle, distance)

    @mcp.tool()
    def cad_array_rect(handles: List[str], rows: int, cols: int, row_dist: float, col_dist: float) -> Dict[str, Any]:
        """Nhân bản dãy hình chữ nhật (ARRAY RECTANGULAR) theo số hàng/cột và khoảng cách hàng/cột."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_array_rect(doc, handles, rows, cols, row_dist, col_dist)

    @mcp.tool()
    def cad_array_polar(handles: List[str], center: List[float], count: int, total_angle_deg: float = 360.0) -> Dict[str, Any]:
        """Nhân bản dãy tròn (ARRAY POLAR) quanh tâm center với số lượng count và tổng góc phủ."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_array_polar(doc, handles, center, count, total_angle_deg=total_angle_deg)

    @mcp.tool()
    def cad_fillet(handle1: str, handle2: str, radius: float = 0.0) -> Dict[str, Any]:
        """Bo góc hoặc nối góc vuông (FILLET) giữa 2 đối tượng theo bán kính radius (0 = góc nhọn)."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_fillet(doc, handle1, handle2, radius=radius)

    @mcp.tool()
    def cad_chamfer(handle1: str, handle2: str, dist1: float = 0.0, dist2: float = 0.0) -> Dict[str, Any]:
        """Vát góc (CHAMFER) giữa 2 đối tượng theo khoảng cách dist1, dist2."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_chamfer(doc, handle1, handle2, dist1=dist1, dist2=dist2)

    @mcp.tool()
    def cad_explode(handles: List[str], delete_source: bool = True) -> Dict[str, Any]:
        """Phá vỡ (EXPLODE) Block / Polyline / Hatch thành các đối tượng cơ bản."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_explode(doc, handles, delete_source=delete_source)

    @mcp.tool()
    def cad_join(handles: List[str]) -> Dict[str, Any]:
        """Nối (JOIN) các đoạn LINE/ARC/LWPOLYLINE liền kề thành một đối tượng liên tục."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_join(doc, handles)

    @mcp.tool()
    def cad_set_props(
        handles: List[str],
        layer: str = "",
        color: Optional[int] = None,
        linetype: str = "",
        lineweight: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Đổi thuộc tính (Layer, Màu ACI 1-255/256=ByLayer, Kiểu nét Linetype, Độ dày nét) cho nhiều đối tượng."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_set_props(doc, handles, layer=layer, color=color, linetype=linetype, lineweight=lineweight)

    @mcp.tool()
    def cad_delete(handles: List[str]) -> Dict[str, Any]:
        """Xóa (ERASE) danh sách đối tượng theo handle. Phải chờ người dùng đồng ý trước khi xóa."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_delete(doc, handles)

    # --- A6. Quản lý Layer ---
    @mcp.tool()
    def cad_manage_layer(
        name: str,
        action: str = "create",
        color: Optional[int] = None,
        linetype: str = "",
        on: Optional[bool] = None,
        freeze: Optional[bool] = None,
        lock: Optional[bool] = None,
    ) -> Dict[str, Any]:
        """Quản lý Layer: action = 'create' | 'set_current' | 'on' | 'off' | 'freeze' | 'thaw' | 'lock' | 'unlock' | 'delete'."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_manage_layer(doc, name=name, action=action, color=color, linetype=linetype, on=on, freeze=freeze, lock=lock)

    # --- A7. Tương tác màn hình & Lệnh mở rộng ---
    @mcp.tool()
    def cad_pick_points(prompt: str = "Chọn điểm trên bản vẽ: ", count: int = 1) -> Dict[str, Any]:
        """Nhờ người dùng bấm chọn 1 hoặc nhiều điểm trực tiếp trên màn hình CAD và trả về tọa độ."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_pick_points(doc, prompt=prompt, count=count)

    @mcp.tool()
    def cad_pick_objects(prompt: str = "Chọn đối tượng trên bản vẽ: ") -> Dict[str, Any]:
        """Nhờ người dùng quét chọn các đối tượng trực tiếp trên màn hình CAD và trả về danh sách handle + thông tin."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_pick_objects(doc, prompt=prompt)

    @mcp.tool()
    def cad_run_command(command_str: str) -> Dict[str, Any]:
        """Gửi lệnh dòng lệnh CAD không hộp thoại (VD: '_.REGEN ', '_.-PURGE _A * _N ', '_.OVERKILL'). Tránh lệnh mở hộp thoại DCL."""
        _, doc = bridge.get_app_and_doc()
        return cad.op_run_command(doc, command_str=command_str)

    @mcp.tool()
    def cad_run_lisp(expression: str) -> Dict[str, Any]:
        """Thực thi biểu thức AutoLISP (hỗ trợ nhiều dòng, không mở hộp thoại) và nhận lại giá trị trả về."""
        return bridge.run_lisp_expr(expression, timeout_s=20.0)

    # --- A8. Nhận diện Hệ lưới trục kết cấu & Tính tọa độ theo trục (Grid / Axis) ---
    @mcp.tool()
    def cad_scan_grids(scope_layer: str = "") -> Dict[str, Any]:
        """
        Quét và nhận diện toàn bộ hệ lưới trục kết cấu trên bản vẽ đang mở (Block có ATTRIB như '축열기호',
        vòng tròn CIRCLE + TEXT/MTEXT, hoặc chữ thẳng hàng trên layer trục).
        Trả về:
          - x_axes: các trục đứng (VD: 1, 2, 3... xếp hàng ngang -> xác định tọa độ X cố định, chiếu dọc theo Y)
          - y_axes: các trục ngang (VD: K, J, I, H... xếp cột dọc -> xác định tọa độ Y cố định, chiếu dọc theo X)
        Luôn gọi tool này (hoặc cad_grid_point / cad_grid_path) trước khi vẽ theo yêu cầu kiểu "từ trục 1 ra 500 về phía trục 2".
        """
        lay_arg = f'"{scope_layer}"' if scope_layer else "nil"
        raw = bridge.call_lisp_json(f'(cadai:scan-grids "{{out}}" {lay_arg})', timeout_s=25.0)
        return detect_grids(raw)

    @mcp.tool()
    def cad_grid_point(
        x_axis: str,
        y_axis: str,
        x_offset: float = 0.0,
        x_toward: str = "",
        y_offset: float = 0.0,
        y_toward: str = "",
        z: float = 0.0,
        scope_layer: str = "",
    ) -> Dict[str, Any]:
        """
        Tính tọa độ [X, Y, Z] chính xác từ giao 2 trục kết cấu + khoảng dịch chuyển có hướng về phía trục lân cận.
        Ví dụ: "từ trục 1 ra 500 về phía trục 2 và từ trục K 2000 về phía trục J"
          -> cad_grid_point(x_axis="1", x_offset=500, x_toward="2", y_axis="K", y_offset=2000, y_toward="J")
        Tự động nhận diện đúng phương X/Y ngay cả khi truyền ngược thứ tự x_axis và y_axis.
        """
        grids = cad_scan_grids(scope_layer=scope_layer)
        return resolve_grid_point(
            grids,
            x_axis=x_axis, y_axis=y_axis,
            x_offset=x_offset, x_toward=x_toward,
            y_offset=y_offset, y_toward=y_toward,
            z=z,
        )

    @mcp.tool()
    def cad_grid_path(
        waypoints: List[Dict[str, Any]],
        scope_layer: str = "",
    ) -> Dict[str, Any]:
        """
        Quy đổi danh sách nhiều điểm theo hệ lưới trục thành mảng tọa độ [[x1,y1], [x2,y2], ...] để truyền thẳng
        vào các tool vẽ ống/máng/polyline (`cadai_draw_pipe3`, `cadai_draw_t4`, `cadai_draw_ong1`, `cad_draw_polyline`...).
        Mỗi waypoint hỗ trợ:
          - 2 trục đầy đủ: {"x_axis":"1","x_offset":500,"x_toward":"2","y_axis":"K","y_offset":2000,"y_toward":"J"}
          - 1 trục (giữ trục kia của điểm trước): {"x_axis":"5"} hoặc {"y_axis":"H","y_offset":1000,"y_toward":"I"}
          - Dịch tương đối: {"dx":3000,"dy":0} hoặc tọa độ trực tiếp {"x":1000,"y":2000}.
        """
        grids = cad_scan_grids(scope_layer=scope_layer)
        return resolve_grid_path(grids, waypoints=waypoints)

    # ==========================================================================
    # PHẦN B: BỘ CÔNG CỤ CHUYÊN NGÀNH CƠ ĐIỆN MEP (16 TOOLS)
    # ==========================================================================
    @mcp.tool()
    def cadai_check_lisp() -> Dict[str, Any]:
        """Kiểm tra trạng thái nạp các bộ LISP MEP (QQ1-QQ4, PIPE3_XDATA, T4, ONG1, ISO, EE, CHB) trong phiên CAD."""
        return bridge.call_lisp_json('(cadai:check-loaded "{out}")')

    @mcp.tool()
    def cadai_boq_auto(
        scope_layer: str = "",
        pipe_style: str = "AUTO",
        material_hint: str = "AUTO",
        scale_factor: float = 1.0,
    ) -> Dict[str, Any]:
        """
        CÔNG CỤ MẶC ĐỊNH KHI NGƯỜI DÙNG YÊU CẦU "tính khối lượng ống" / "tính BOQ" / "tính khối lượng".
        Tự động bóc TOÀN BỘ khối lượng trên bản vẽ (ống, phụ kiện, van, kép ren, mặt bích, máng, conduit — TRỪ GIÁ ĐỠ):
          1. Ưu tiên đọc XDATA (5 hệ: PIPE3_DRAW, T4_TRAY, PIPE1_DRAW, ISO_DRAW, BILL_CONDUIT)
          2. Tự bổ sung các đối tượng không có XDATA (MLINE, Block van/khớp nối/phụ kiện thường, ống 1/2/3 nét, 13 ký hiệu van 1 nét)
          3. Đối chiếu chéo với đo trực tiếp trên bản vẽ (`crosscheck`) để phát hiện sai lệch cỡ/chiều dài.
        KHÔNG tính giá đỡ/support và KHÔNG hỏi cao độ sàn trên ở bước này.
        scope_layer: để trống = toàn bản vẽ, hoặc tên layer (hỗ trợ nhiều layer cách nhau dấu phẩy, VD: 'NEW-FCSR,VALVE').
        """
        xdata_boq = cadai_boq_scan(system="ALL", scope_layer=scope_layer)
        lay_arg = f'"{scope_layer}"' if scope_layer else "nil"
        raw_data = bridge.call_lisp_json(f'(cadai:scan-raw "{{out}}" {lay_arg})', timeout_s=30.0)
        norms = load_norms(DEFAULT_NORMS)
        return build_hybrid_boq(
            xdata_boq, raw_data, norms,
            pipe_style=pipe_style, material_hint=material_hint, scale_factor=scale_factor,
        )

    @mcp.tool()
    def cadai_boq_scan(system: str = "ALL", scope_layer: str = "") -> Dict[str, Any]:
        """
        Quét riêng dữ liệu XDATA trong bản vẽ đang mở (ưu tiên dùng cadai_boq_auto cho bóc BOQ tổng hợp).
        system: 'ALL' | 'PIPE3' | 'T4' | 'ONG1' | 'ISO' | 'CONDUIT'
        scope_layer: để trống = toàn bộ, hoặc truyền tên layer / wildcard (VD: 'NEW-FCSR' hoặc 'NEW-FCSR*').
        """
        sys_u = system.upper()
        lay_arg = f'"{scope_layer}"' if scope_layer else "nil"
        if sys_u == "PIPE3":
            expr = f'(cadai:boq-pipe3 "{{out}}" {lay_arg})'
        elif sys_u == "T4":
            expr = '(cadai:boq-t4 "{out}")'
        elif sys_u == "ONG1":
            expr = f'(cadai:boq-ong1 "{{out}}" {lay_arg})'
        elif sys_u == "ISO":
            expr = '(cadai:boq-iso "{out}")'
        elif sys_u == "CONDUIT":
            expr = '(cadai:boq-conduit "{out}")'
        else:
            expr = f'(cadai:boq-all "{{out}}" {lay_arg})'
        return bridge.call_lisp_json(expr, timeout_s=25.0)

    @mcp.tool()
    def cadai_boq_scan_raw(
        scope_layer: str = "",
        pipe_style: str = "AUTO",
        material_hint: str = "AUTO",
        scale_factor: float = 1.0,
    ) -> Dict[str, Any]:
        """
        Quét riêng phần bản vẽ KHÔNG có XDATA (ống vẽ bằng LINE/PLINE/MLINE 1, 2, 3 nét, block thường, 13 ký hiệu van 1 nét).
        pipe_style: 'AUTO' | '1LINE' | '2LINE' | '3LINE'
        material_hint: 'AUTO' | 'STEEL' | 'PVC' | 'PPR' | 'HDPE'
        scale_factor: hệ số quy đổi đơn vị vẽ sang mm (1.0 nếu vẽ mm, 1000.0 nếu vẽ m).
        """
        lay_arg = f'"{scope_layer}"' if scope_layer else "nil"
        raw = bridge.call_lisp_json(f'(cadai:scan-raw "{{out}}" {lay_arg})', timeout_s=30.0)
        return analyze_raw_drawing(
            raw, pipe_style=pipe_style, material_hint=material_hint, scale_factor=scale_factor
        )

    @mcp.tool()
    def cadai_calc_supports(
        ceiling_z_mm: float,
        mode: str = "AUTO",
        system: str = "ALL",
        default_pipe_z_mm: Optional[float] = None,
        scope_layer: str = "",
        pipe_style: str = "AUTO",
        material_hint: str = "AUTO",
        scale_factor: float = 1.0,
    ) -> Dict[str, Any]:
        """
        CHỈ GỌI KHI NGƯỜI DÙNG YÊU CẦU TÍNH GIÁ ĐỠ / SUPPORT.
        - ceiling_z_mm (BẮT BUỘC hỏi người dùng nhập): cao độ đáy sàn trên (mm), nơi bắt nở đạn treo xuống ống.
        - mode: 'AUTO' (hợp nhất XDATA + không XDATA) | 'XDATA' | 'RAW'.
        - default_pipe_z_mm: cao độ ống mặc định (mm) cho các tuyến chưa có cao độ Z.
        """
        m_u = (mode or "AUTO").upper()
        if m_u == "RAW":
            boq = cadai_boq_scan_raw(scope_layer=scope_layer, pipe_style=pipe_style, material_hint=material_hint, scale_factor=scale_factor)
        elif m_u == "XDATA":
            boq = cadai_boq_scan(system=system, scope_layer=scope_layer)
        else:
            boq = cadai_boq_auto(scope_layer=scope_layer, pipe_style=pipe_style, material_hint=material_hint, scale_factor=scale_factor)
        norms = load_norms(DEFAULT_NORMS)
        sup = calculate_supports(
            boq, norms, ceiling_z_mm=ceiling_z_mm, default_pipe_z_mm=default_pipe_z_mm
        )
        return {
            "drawing": boq.get("meta", {}).get("drawing", ""),
            "mode": m_u,
            "ceiling_z_mm": sup["ceiling_z_mm"],
            "default_pipe_z_mm": sup["default_pipe_z_mm"],
            "warnings_count": len(boq.get("warnings", [])),
            "summary_materials": sup["summary_materials"],
            "support_rows": sup["support_rows"],
        }

    @mcp.tool()
    def cadai_get_open_excel_boq(sheet_name: str = "") -> Dict[str, Any]:
        """Kiểm tra và đọc trước bản BOQ đang mở trên Microsoft Excel để chuẩn bị so sánh."""
        return read_open_excel_boq(sheet_name=sheet_name)

    @mcp.tool()
    def cadai_compare_boq(
        compare_source: str = "ACTIVE_EXCEL",
        mode: str = "AUTO",
        system: str = "ALL",
        scope_layer: str = "",
        compare_sheet: str = "",
        pipe_style: str = "AUTO",
        material_hint: str = "AUTO",
        scale_factor: float = 1.0,
    ) -> Dict[str, Any]:
        """
        So sánh khối lượng CAD hiện tại với bản BOQ đang mở trên Excel ('ACTIVE_EXCEL') hoặc file .xlsx/.csv.
        mode: 'AUTO' (mặc định: hợp nhất XDATA + không XDATA, trừ giá đỡ) | 'XDATA' | 'RAW'.
        """
        m_u = (mode or "AUTO").upper()
        if m_u == "RAW":
            boq = cadai_boq_scan_raw(
                scope_layer=scope_layer, pipe_style=pipe_style,
                material_hint=material_hint, scale_factor=scale_factor,
            )
        elif m_u == "XDATA":
            boq = cadai_boq_scan(system=system, scope_layer=scope_layer)
        else:
            boq = cadai_boq_auto(
                scope_layer=scope_layer, pipe_style=pipe_style,
                material_hint=material_hint, scale_factor=scale_factor,
            )
        norms = load_norms(DEFAULT_NORMS)
        ref_boq = load_reference_boq(compare_source, sheet_name=compare_sheet)
        tol = float(norms.get("defaults", {}).get("boq_compare_tolerance_pct", 2.0))
        return compare_boq_datasets(build_cad_items_for_compare(boq, norms), ref_boq, tolerance_pct=tol)

    @mcp.tool()
    def cadai_export_boq_xlsx(
        output_xlsx: str,
        include_supports: bool = False,
        ceiling_z_mm: Optional[float] = None,
        mode: str = "AUTO",
        system: str = "ALL",
        default_pipe_z_mm: Optional[float] = None,
        scope_layer: str = "",
        pipe_style: str = "AUTO",
        material_hint: str = "AUTO",
        scale_factor: float = 1.0,
        compare_boq: str = "",
        compare_sheet: str = "",
    ) -> Dict[str, Any]:
        """
        Xuất Excel BOQ công thức động (phải có xác nhận của người dùng trước khi ghi file ra đĩa).
        - mode='AUTO' (mặc định): hợp nhất XDATA -> MLINE/Block/nhận diện 1-2-3 nét + sheet Doi_Chieu_Quet.
        - include_supports=False (mặc định): CHỈ xuất ống, phụ kiện, van, kép ren, mặt bích, máng, conduit (KHÔNG tính giá đỡ).
        - include_supports=True: chỉ bật khi người dùng yêu cầu tính giá đỡ/support (khi đó bắt buộc nhập ceiling_z_mm).
        - compare_boq: truyền 'ACTIVE_EXCEL' để tự đối chiếu bản BOQ đang mở trên Excel, hoặc đường dẫn file .xlsx/.csv.
        """
        if include_supports and ceiling_z_mm is None:
            raise ValueError("Cần hỏi người dùng nhập cao độ đáy sàn trên (ceiling_z_mm, mm) trước khi xuất kèm giá đỡ/support.")
        m_u = (mode or "AUTO").upper()
        if m_u == "RAW":
            boq = cadai_boq_scan_raw(scope_layer=scope_layer, pipe_style=pipe_style, material_hint=material_hint, scale_factor=scale_factor)
        elif m_u == "XDATA":
            boq = cadai_boq_scan(system=system, scope_layer=scope_layer)
        else:
            boq = cadai_boq_auto(scope_layer=scope_layer, pipe_style=pipe_style, material_hint=material_hint, scale_factor=scale_factor)
        norms = load_norms(DEFAULT_NORMS)
        return export_boq_excel(
            boq, norms, output_xlsx=output_xlsx,
            ceiling_z_mm=ceiling_z_mm, default_pipe_z_mm=default_pipe_z_mm,
            include_supports=include_supports,
            compare_boq=compare_boq, compare_sheet=compare_sheet,
        )

    @mcp.tool()
    def cadai_export_raw_boq_xlsx(
        output_xlsx: str,
        include_supports: bool = False,
        ceiling_z_mm: Optional[float] = None,
        default_pipe_z_mm: Optional[float] = None,
        scope_layer: str = "",
        pipe_style: str = "AUTO",
        material_hint: str = "AUTO",
        scale_factor: float = 1.0,
        compare_boq: str = "",
        compare_sheet: str = "",
    ) -> Dict[str, Any]:
        """
        Xuất Excel BOQ cho bản vẽ hoàn toàn KHÔNG XDATA (1, 2, 3 nét + 13 van 1 nét + 15 nhóm van 2,3 nét).
        - include_supports=False (mặc định): không tính giá đỡ; chỉ bật True + truyền ceiling_z_mm khi người dùng yêu cầu tính giá đỡ/support.
        """
        if include_supports and ceiling_z_mm is None:
            raise ValueError("Cần hỏi người dùng nhập cao độ đáy sàn trên (ceiling_z_mm, mm) trước khi xuất kèm giá đỡ/support.")
        boq = cadai_boq_scan_raw(
            scope_layer=scope_layer, pipe_style=pipe_style,
            material_hint=material_hint, scale_factor=scale_factor,
        )
        norms = load_norms(DEFAULT_NORMS)
        return export_boq_excel(
            boq, norms, output_xlsx=output_xlsx,
            ceiling_z_mm=ceiling_z_mm, default_pipe_z_mm=default_pipe_z_mm,
            include_supports=include_supports,
            compare_boq=compare_boq, compare_sheet=compare_sheet,
        )

    @mcp.tool()
    def cadai_highlight_missing(handles: List[str], color_idx: int = 1) -> Dict[str, Any]:
        """Khoanh tròn cảnh báo các đối tượng thiếu XDATA / chưa rõ kích thước trên layer CADAI_AUDIT_HL (không in)."""
        if not handles:
            return {"highlighted": 0, "message": "Không có handle nào cần đánh dấu."}
        h_lsp = " ".join(f'"{h}"' for h in handles)
        bridge.ensure_bridges_loaded()
        bridge.send_lisp(f"(cadai:highlight-missing '({h_lsp}) {int(color_idx)})")
        return {"highlighted": len(handles), "layer": "CADAI_AUDIT_HL"}

    @mcp.tool()
    def cadai_clear_highlights() -> Dict[str, Any]:
        """Xóa toàn bộ vòng tròn cảnh báo trên layer CADAI_AUDIT_HL."""
        bridge.ensure_bridges_loaded()
        bridge.send_lisp("(cadai:clear-highlights)")
        return {"cleared": True}

    @mcp.tool()
    def cadai_draw_pipe3(sys: str, dn: int, points: List[List[float]], z_mm: float = 0.0) -> Dict[str, Any]:
        """Vẽ tuyến ống 3 nét MEP (STEEL/PVC/PPR/HDPE) tự cắt lùi cút 90° và gắn XDATA PIPE3_DRAW (1 bước UNDO)."""
        pts_lsp = " ".join(f"({float(p[0])} {float(p[1])} 0.0)" for p in points)
        return bridge.call_lisp_json(
            f'(cadai:draw-pipe3 "{sys.upper()}" {int(dn)} \'({pts_lsp}) {float(z_mm)} "{{out}}")'
        )

    @mcp.tool()
    def cadai_draw_t4(syst: str, width_mm: float, elev_mm: float, points: List[List[float]]) -> Dict[str, Any]:
        """Vẽ tuyến thang/máng điện (LADDER/TRAY/TRUNK) tự chèn cút 45°/90° và gắn XDATA T4_TRAY (1 bước UNDO)."""
        pts_lsp = " ".join(f"({float(p[0])} {float(p[1])} 0.0)" for p in points)
        return bridge.call_lisp_json(
            f'(cadai:draw-t4 "{syst.upper()}" {float(width_mm)} {float(elev_mm)} \'({pts_lsp}) "{{out}}")'
        )

    @mcp.tool()
    def cadai_draw_ong1(
        points: List[List[float]],
        size: str,
        label: str = "CWS",
        grp: str = "STEEL",
        mat: str = "THEP DEN",
        z_val: float = 0.0,
    ) -> Dict[str, Any]:
        """Vẽ tuyến ống 1 nét 2D tự chèn cút 45°/90° và gắn XDATA PIPE1_DRAW (1 bước UNDO)."""
        pts_lsp = " ".join(f"({float(p[0])} {float(p[1])} 0.0)" for p in points)
        return bridge.call_lisp_json(
            f'(cadai:draw-ong1 \'({pts_lsp}) "{size}" "{label}" "{grp.upper()}" "{mat.upper()}" {float(z_val)} "{{out}}")'
        )

    @mcp.tool()
    def cadai_draw_iso(points: List[List[float]], size: str, label: str = "TPCWS") -> Dict[str, Any]:
        """Vẽ tuyến ống Isometric tự chèn cút và gắn XDATA ISO_DRAW (1 bước UNDO)."""
        pts_lsp = " ".join(f"({float(p[0])} {float(p[1])} 0.0)" for p in points)
        return bridge.call_lisp_json(
            f'(cadai:draw-iso \'({pts_lsp}) "{size}" "{label}" "{{out}}")'
        )

    @mcp.tool()
    def cadai_draw_conduit(points: List[List[float]], size_int: int = 20) -> Dict[str, Any]:
        """Vẽ tuyến ống luồn dây điện PVC (LWPOLYLINE) và gắn XDATA BILL_CONDUIT (1 bước UNDO)."""
        pts_lsp = " ".join(f"({float(p[0])} {float(p[1])})" for p in points)
        return bridge.call_lisp_json(
            f'(cadai:draw-conduit \'({pts_lsp}) {int(size_int)} "{{out}}")'
        )

    # ==========================================================================
    # PHẦN C: AUTOLISP STUDIO — MÔI TRƯỜNG VIẾT & QUẢN LÝ LISP TÍCH HỢP (14 TOOLS)
    # Gồm 5 module hợp nhất: Runtime Bridge, Knowledge Base, Composer, Validator, Project Manager
    # ==========================================================================
    if register_autolisp_studio is not None:
        register_autolisp_studio(
            mcp,
            bridge=bridge,
            default_cad=cad_type,
            trusted_tmp_dir=BASE_DIR,
        )

    # ==========================================================================
    # PHẦN D: QUẢN LÝ SKILL NGƯỜI DÙNG (3 TOOLS: list_skills, get_skill, save_skill)
    # ==========================================================================
    def _get_registered_tool_names() -> List[str]:
        tm = getattr(mcp, "_tool_manager", None)
        if tm is not None and hasattr(tm, "_tools"):
            return list(tm._tools.keys())
        if hasattr(mcp, "tools") and isinstance(mcp.tools, dict):
            return list(mcp.tools.keys())
        return []

    if register_skill_tools is not None:
        register_skill_tools(
            mcp,
            skills_dir=SKILLS_DIR,
            get_registered_tools=_get_registered_tool_names,
        )

    return mcp


def main():
    parser = argparse.ArgumentParser(description="Cad AI Connect MCP Server (Full CAD + MEP + AutoLISP Studio)")
    parser.add_argument("--cad", choices=["autocad", "zwcad"], default="autocad")
    args = parser.parse_args()
    server = create_server(args.cad)
    server.run()


if __name__ == "__main__":
    main()
