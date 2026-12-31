# CAD-AI-CONNECT-MEP-TRO LY AI CHO AUTOCAD &amp; ZWCAD CO DIEN

Chao mung ban den voi trinh cai dat tu dong Cad AI Connect!

Chi voi 1 lan nhan "Install", chuong trinh se tu dong thuc hien:
  1. Cai dat bo cau noi LISP + MCP Server vao C:\CAD_AI_CONNECT.
  2. Tu dong tao moi truong Python co lap (.venv) va cai thu vien
     can thiet (mcp, pywin32, openpyxl) — khong lam anh huong he thong.
  3. Tu dong dang ky Support Path, Trusted Paths va Startup LISP cho
     AutoCAD va ZWCAD.
  4. Tu dong noi MCP Server vao Claude Desktop (ban thuong & Microsoft Store),
     Antigravity va Gemini CLI
     (co tao ban sao luu .bak truoc khi sua file cau hinh).

Ho tro dong bo 5 he Co Dien (MEP): (Nếu dùng chung với HVAC15 hoạc HVAC23)
  - Ong 3 net: Thep (QQ1), PVC (QQ2), PPR (QQ3), HDPE (QQ4) [PIPE3_DRAW]
  - Thang / Mang cap dien: T4 / T4E / T4Z / T4TK            [T4_TRAY]
  - Ong 1 net 2D: ONG1 / ONGXD / ONGPK / TKONG              [PIPE1_DRAW]
  - Ong Isometric: ISO / DIMISO / TKISO                     [ISO_DRAW]
  - Ong dien Conduit & Hop chia: EE / CHB / TKDIEN          [BILL_CONDUIT]

Hỗ trợ kết nối 89 tools:

cad_info
cad_list_drawings
cad_use_drawing
cad_new_drawing
cad_open_drawing
cad_save
cad_undo
cad_redo
cad_zoom
cad_get_selection
cad_list_layers
cad_list_blocks
cad_list_entities
cad_get_entity
cad_measure
cad_count_blocks
cad_find_duplicates
cad_draw_line
cad_draw_polyline
cad_draw_polyline3d
cad_draw_rectangle
cad_draw_circle
cad_draw_arc
cad_draw_ellipse
cad_draw_spline
cad_draw_point
cad_draw_text
cad_draw_mtext
cad_draw_hatch
cad_insert_block
cad_create_block
cad_dim_linear
cad_dim_aligned
cad_dim_radius
cad_dim_diameter
cad_dim_angular
cad_draw_leader
cad_move
cad_copy
cad_rotate
cad_scale
cad_mirror
cad_offset
cad_array_rect
cad_array_polar
cad_fillet
cad_chamfer
cad_explode
cad_join
cad_set_props
cad_delete
cad_manage_layer
cad_pick_points
cad_pick_objects
cad_run_command
cad_run_lisp
cadai_check_lisp
cadai_boq_auto
cadai_boq_scan
cadai_boq_scan_raw
cadai_calc_supports
cadai_get_open_excel_boq
cadai_compare_boq
cadai_export_boq_xlsx
cadai_export_raw_boq_xlsx
cadai_highlight_missing
cadai_clear_highlights
cadai_draw_pipe3
cadai_draw_t4
cadai_draw_ong1
cadai_draw_iso
cadai_draw_conduit
info
get_selection
kb_search
kb_save_snippet
lisp_compose
lisp_explain
lisp_refactor
lisp_check
lisp_guard
lisp_save
lisp_test
lisp_rollback
lisp_history
lisp_package
list_skills
get_skill
save_skill
