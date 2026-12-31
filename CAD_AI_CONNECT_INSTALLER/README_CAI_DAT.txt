======================================================================
  CAD AI CONNECT (MEP) - TRO LY AI CHO AUTOCAD & ZWCAD CO DIEN
======================================================================

Chao mung ban den voi trinh cai dat tu dong Cad AI Connect!

Chi voi 1 lan nhan "Install", chuong trinh se tu dong thuc hien:
  1. Cai dat bo cau noi LISP + MCP Server (89 tools) vao C:\CAD_AI_CONNECT.
  2. Tu dong tao moi truong Python co lap (.venv) va cai thu vien
     can thiet (mcp, pywin32, openpyxl) - khong lam anh huong he thong.
  3. Tu dong dang ky Support Path, Trusted Paths va Startup LISP cho
     AutoCAD va ZWCAD.
  4. Tu dong noi MCP Server vao Claude Desktop (ban thuong & Microsoft Store),
     Antigravity va Gemini CLI
     (co tao ban sao luu .bak truoc khi sua file cau hinh).
  5. Tu dong cai 4 Custom Agents cho Antigravity (.agents\ & ~/.gemini/agents\):
     cadai-orchestrator, cadai-boq-qs, cadai-mep-drafter, cadai-qa-auditor.
  6. Khoi tao san moi truong AutoLISP Studio (C:\CAD_AI_CONNECT\LISP_STUDIO\)
     va thu muc Skill nguoi dung (C:\CAD_AI_CONNECT\skills\ gom autolisp-studio
     va tao-skill).

Ho tro dong bo 5 he Co Dien (MEP):
  - Ong 3 net: Thep (QQ1), PVC (QQ2), PPR (QQ3), HDPE (QQ4) [PIPE3_DRAW]
  - Thang / Mang cap dien: T4 / T4E / T4Z / T4TK            [T4_TRAY]
  - Ong 1 net 2D: ONG1 / ONGXD / ONGPK / TKONG              [PIPE1_DRAW]
  - Ong Isometric: ISO / DIMISO / TKISO                     [ISO_DRAW]
  - Ong dien Conduit & Hop chia: EE / CHB / TKDIEN          [BILL_CONDUIT]

Tac gia: Le Ngoc Bach
Email  : Ngocbach@gmail.com | Tel: 0985600078

Cap nhat phien ban v7 (1.6.0):
  - Full 71 cong cu MCP (56 lenh mac dinh AutoCAD/ZWCAD + 15 lenh MEP).
  - Nhan dien 13 loai ky hieu van/phu kien 1 net (khong Block) va 15 nhom
    block van/khop noi 2, 3 net (tu cong +2 kep ren va +2 mat bich van buom).
  - So sanh tu dong voi ban BOQ dang mo tren Excel (sinh sheet So_Sanh_BOQ).
  - Tich hop san 4 Custom Agents cho Antigravity trong CAI_DAT_1_CLICK.bat.

Cap nhat phien ban v8 (1.7.0):
  - Them tool cadai_boq_auto (72 tool MCP): khi go 'tinh khoi luong ong' / 'tinh BOQ',
    tu dong boc toan bo ong, phu kien, van... (TRU gia do), uu tien XDATA -> bo sung
    MLINE/Block/1-2-3 net -> doi chieu cheo voi do truc tiep tren ban ve.
  - Chi tinh gia do / support va hoi cao do san tren khi nguoi dung yeu cau ro.

Cap nhat phien ban v9 (1.8.0):
  - Nang cap len 89 cong cu MCP (56 CAD + 16 MEP + 14 AutoLISP Studio + 3 Skill).
  - Tich hop AutoLISP Studio (cadai_autolisp_studio.py): gom 5 module hop nhat
    (Runtime Bridge, Knowledge Base, Composer, Validator, Project Manager).
    + Uu tien tu dong ghi dong bo XDATA PIPE3_DRAW (6 truong, tuong thich PX_SET/TK3)
      cho moi lenh viet ve ong hoac phu kien/fitting.
    + Tu dong boc *error*, UndoMark, kiem tra tuong thich ZWCAD & bien dich .fas.
    + Luu co phien ban (_v1, _v2...) + CHANGELOG + rollback + dong goi dist.
    + Chay thu an toan tren BAN VE NHAP trong (tranh hop thoai SECURELOAD).
  - Tich hop bo 3 tool Quan ly Skill (cadai_skill_tools.py):
    list_skills, get_skill, save_skill kem 2 skill san dung (autolisp-studio, tao-skill).
