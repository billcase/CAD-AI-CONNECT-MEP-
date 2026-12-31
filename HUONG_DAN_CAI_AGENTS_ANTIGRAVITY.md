# Hướng dẫn cài đặt 4 Custom Agents cho Antigravity (Cad AI Connect v9)

Bộ gồm 4 file Agent Markdown chuyên biệt cho hệ thống **Cad AI Connect v9** (75 tool lõi (`59` công cụ `cad_*` gồm nhận diện lưới trục kết cấu + `16` công cụ `cadai_*`, mở rộng tới 92 tool khi có AutoLISP Studio & Skill tools) chuyên ngành MEP):

| File Agent | Vai trò | Dùng khi nào |
| :--- | :--- | :--- |
| `agents/cadai-orchestrator.md` | **Điều phối viên chính** | Điểm vào chung: kiểm tra CAD/LISP, chọn đúng server `autocad`/`zwcad`, điều phối sang 3 agent còn lại |
| `agents/cadai-boq-qs.md` | **Kỹ sư QS / Bóc khối lượng** | Bóc XDATA 5 hệ, bóc bản vẽ không XDATA (1/2/3 nét, 13 ký hiệu van 1 nét + 15 nhóm van/khớp nối 2,3 nét), tự cộng kép ren & +2 mặt bích van bướm, tính giá đỡ theo $H_{\text{sàn}}$, đối chiếu BOQ Excel đang mở (`So_Sanh_BOQ`) |
| `agents/cadai-mep-drafter.md` | **Kỹ sư Thiết kế & Vẽ CAD** | Vẽ 5 hệ MEP gắn XDATA (`cadai_draw_*`) hoặc vẽ/sửa/dim/hatch/block/layer bằng bộ `cad_*` |
| `agents/cadai-qa-auditor.md` | **Kỹ sư Kiểm toán / QA** | Soát nét trùng, thiếu XDATA, `CHUA_RO_SIZE`, đối chiếu sai lệch BOQ và khoanh đỏ trên `CADAI_AUDIT_HL` |

## Cách 1 — Thêm trực tiếp trên giao diện Antigravity (Khuyên dùng)

1. Mở **Antigravity → Plugins → Installed → Custom Agents**.
2. Bấm nút tạo mới (**`+`** / **Create** / **Import** tùy phiên bản giao diện).
3. Nhập tên agent (vd `cadai-orchestrator`), mô tả từ trường `description` và dán phần nội dung của từng file `.md` trong thư mục `agents\`, sau đó lưu lại.
4. Lặp lại cho 3 agent còn lại (`cadai-boq-qs`, `cadai-mep-drafter`, `cadai-qa-auditor`).

*(Lưu ý: Tùy phiên bản Antigravity, phần giới hạn công cụ/MCP cho từng agent có thể chọn trực tiếp bằng checkbox trên giao diện; nếu có, bật `autocad` và/hoặc `zwcad` cho cả 4 agent, riêng `cadai-qa-auditor` nên ưu tiên các tool đọc + `cadai_highlight_missing` / `cadai_clear_highlights`.)*

## Cách 2 — Sao chép nhanh bằng script Python

Chạy lệnh sau trong thư mục giải nén:

```bat
python cai_agents_antigravity.py
```

Mặc định script sẽ chép 4 file `.md` vào `C:\CAD_AI_CONNECT\.agents\` và `%USERPROFILE%\.gemini\agents\`. Nếu bản Antigravity của bạn đọc thư mục custom agents khác, truyền thêm cờ `--target`:

```bat
python cai_agents_antigravity.py --target "C:\duong\dan\thu\muc\agents"
```

## Mẫu câu lệnh gọi nhanh

- **Tổng hợp:** *"Dùng `cadai-orchestrator` kiểm tra kết nối AutoCAD, trạng thái nạp LISP MEP và thống kê nhanh bản vẽ đang mở."*
- **Bóc BOQ & Giá đỡ:** *"Dùng `cadai-boq-qs` bóc khối lượng ống và phụ kiện trên ZWCAD, cao độ đáy sàn trên 4200mm, đối chiếu với file BOQ đang mở trên Excel và xuất báo cáo ra Desktop."*
- **Vẽ theo lưới trục:** *"Dùng `cadai-mep-drafter` vẽ tuyến ống thép 3 nét DN65 cao độ 3200mm bắt đầu từ trục 1 ra 500 về phía trục 2 và từ trục K 2000 về phía trục J, chạy dọc theo trục K tới trục 5."*
- **Soát lỗi:** *"Dùng `cadai-qa-auditor` quét trùng nét, tìm đối tượng thiếu XDATA hoặc chưa rõ size rồi khoanh đỏ trên CAD."*
