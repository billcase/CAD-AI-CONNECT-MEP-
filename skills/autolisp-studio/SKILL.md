---
name: autolisp-studio
title: AutoLISP Studio
group: Skill của tôi
description: Môi trường viết, kiểm tra, quản lý phiên bản, chạy thử trên bản vẽ nháp và tích lũy snippet AutoLISP cho AutoCAD/ZWCAD (ưu tiên ghi đồng bộ XDATA PIPE3_DRAW khi vẽ ống hoặc fitting).
---

# Skill: AutoLISP Studio

Tool dùng:
- **Runtime Bridge**: `info`, `get_selection`
- **Knowledge Base**: `kb_search`, `kb_save_snippet`
- **Composer**: `lisp_compose`, `lisp_explain`, `lisp_refactor`
- **Validator**: `lisp_check`, `lisp_guard`
- **Project Manager**: `lisp_save`, `lisp_test`, `lisp_rollback`, `lisp_history`, `lisp_package`

## Quy tắc ưu tiên MEP — Đồng bộ XDATA cho ống & fitting

Bất cứ khi nào yêu cầu có liên quan đến **vẽ ống** (1 nét, 2 nét, 3 nét, ống thép, PVC, PPR, HDPE, ống đứng...) hoặc **vẽ/chèn phụ kiện** (elbow/cút, tee/tê, reducer/côn thu, cross, flange, valve/van...):
1. **Bắt buộc ưu tiên ghi đồng bộ XDATA** chuẩn `PIPE3_DRAW` (mã DXF `-3`) gồm đủ **6 trường** để tương thích trực tiếp với `PIPE3_XDATA.lsp` (`PX_SET` / `PX_GET`) và lệnh thống kê `TK3`:
   - `1000` `system` (Hệ thống, vd: `"CHW"`, `"PCCC"`, `"CAP_NUOC"`)
   - `1000` `category` (Hạng mục, vd: `"PIPE"`, `"FITTING"`, `"ELBOW"`, `"TEE"`, `"REDUCER"`, `"VALVE"`)
   - `1000` `direction` (Hướng/tuyến, vd: `"H"`, `"V"`, `"UP"`, `"DOWN"`)
   - `1000` `size` (Kích thước/DN, vd: `"DN50"`, `"DN100"`)
   - `1040` `riser` (Chiều cao ống đứng / chênh cao độ, số thực)
   - `1040` `z_elev` (Cao độ Z, số thực)
2. Dùng `lisp_compose(..., force_pipe_xdata=True)` (template `command_pipe_fitting_xdata`).
3. Luôn gọi hàm đồng bộ dạng tự kiểm tra `PX_SET` đã nạp chưa, nếu chưa thì tự gọi `(regapp "PIPE3_DRAW")` và ghi trực tiếp bằng `entmod` — tránh tuyệt đối lỗi `no function definition: PX_SET / PX_APP`.
4. Mọi đối tượng tạo ra trong 1 thao tác vẽ (cả 3 nét của ống 3 nét hoặc block fitting) phải được gắn đồng bộ cùng 1 bộ XDATA ngay khi tạo.
5. Khi kiểm tra bằng `lisp_check(code=..., require_pipe_xdata=True)`, chỉ chuyển sang bước lưu khi `xdata_sync_status == "synced"`.

## Bước 1. Làm rõ yêu cầu & đọc ngữ cảnh (Knowledge Base + Runtime Bridge)

1. Hỏi gọn phần còn thiếu (tên lệnh không dấu, đối tượng tác động, đầu vào/ra, đơn vị, layer; nếu là ống/fitting thì hỏi thêm hệ thống, size, cao độ Z mặc định nếu chưa rõ).
2. Gọi `info` và `kb_search(query=...)` để kiểm tra môi trường CAD (AutoCAD/ZWCAD) và lấy template/snippet phù hợp.
3. Nếu người dùng đang chọn đối tượng mẫu trên CAD, gọi `get_selection` để lấy loại DXF, layer và kế thừa sẵn XDATA `PIPE3_DRAW` (nếu có).
4. Nếu người dùng đưa mã cũ cần sửa/đọc hiểu, gọi `lisp_explain` trước.

## Bước 2. Soạn & hoàn thiện mã (Composer)

1. Gọi `lisp_compose` để dựng khung chuẩn (header đầy đủ, bộ lọc `ssget` theo ngữ cảnh thực tế, đồng bộ XDATA nếu là ống/fitting).
2. Hoàn thiện mã theo chuẩn chạy mượt trên cả **AutoCAD** (kể cả biên dịch `.fas`) và **ZWCAD**:
   - Khai báo đủ biến cục bộ `(defun c:TEN ( / ...))`; **không** đặt tên hàm phụ vào danh sách biến cục bộ.
   - Câu nhắc viết **không dấu**. Lệnh gọi dạng `"_.CMD"`. Ưu tiên `entmake`/`entmakex`/`entmod`.
   - Kiểm tra `nil` sau `ssget`, `entsel`, `getpoint`, `getdist`.
3. Gọi `lisp_refactor` để gộp `setq` liên tiếp và loại bỏ lệnh chậm trong vòng lặp.

## Bước 3. Cổng kiểm soát chất lượng (Validator)

1. Gọi `lisp_check(code=..., require_pipe_xdata=...)`. Nếu thiếu `*error*`, `UndoMark`, `(vl-load-com)`, `(princ)` hoặc bộ hàm XDATA `PIPE3_DRAW`, gọi `lisp_guard(code=..., inject_pipe_xdata=...)`.
2. Sửa sạch mọi lỗi ngoặc và cảnh báo (bao gồm `MISSING_PIPE_XDATA`, `LOCAL_USED_AS_FUNC`, `ZWCAD_COMPAT`).
3. Nếu có `risk_warnings` (`entdel`/`ERASE`), nhắc chạy thử trên bản vẽ nháp.
4. Nếu có `danger`, tìm cách viết tránh dùng; bắt buộc phải dùng thì nêu rõ dòng nào, làm gì và chờ người dùng đồng ý rõ ràng.

## Bước 4. Duyệt & lưu có phiên bản (Project Manager)

Đưa **toàn bộ mã** cho người dùng xem kèm tóm tắt ngắn. Khi họ đồng ý, gọi `lisp_save(code=..., filename=..., project=..., change_note=...)` để lưu bản `v1`, `v2`... kèm `CHANGELOG.md` và `.bak`.

## Bước 5. Chạy thử trên bản vẽ nháp & Rollback

1. Gọi `lisp_test(path=...)` để nạp thử trên **bản vẽ nháp trống** (không bao giờ nạp vào bản vẽ đang làm việc chưa được phép; không bật `allow_danger=True` khi chưa có xác nhận).
2. Hàm tính toán thuần tách riêng có thể thử bằng `run="(ten-ham 10 20)"`. Không dùng `run` cho lệnh chờ người dùng bấm điểm.
3. Lỗi thì sửa, lưu phiên bản mới (`lisp_save`) và `lisp_test` lại (tối đa 5 lần). Nếu bản sửa làm hỏng bản chạy tốt trước đó, gọi `lisp_rollback(project=...)`.
4. Với lệnh tương tác: nhờ người dùng gõ thử ngay trên **bản vẽ nháp** đang mở (kiểm tra cả lệnh đọc XDATA nếu là ống/fitting) và phản hồi kết quả.

## Bước 6. Làm giàu kho tri thức (Tái sử dụng)

Khi lệnh đạt (`✅`), nếu có hàm phụ/đoạn xử lý hữu ích, đề xuất lưu lại vào Knowledge Base bằng `kb_save_snippet`.

## Bước 7. Bàn giao & đóng gói

Nêu rõ: đường dẫn file & phiên bản (`vN`), tên lệnh, trạng thái đồng bộ XDATA `PIPE3_DRAW` (nếu có), cách nạp (`APPLOAD` / Startup Suite), cách dùng, giới hạn, đã test được gì (`✅`/`❌`) và **chưa test gì**. Nhắc đóng bản vẽ nháp không cần lưu. Khi cần chia sẻ, gọi `lisp_package(project=...)` để xuất gói `.lsp` + `load_all.lsp` + `README.md`.

## Định dạng trả lời cho người dùng

Sau khi hoàn thành, luôn trình bày theo cấu trúc:

1. **Tóm tắt lệnh** — 1 câu mô tả.
2. **Cách dùng** — tên lệnh + thao tác.
3. **Code** — khối ```lisp ... ```.
4. **Kết quả kiểm tra** — `lisp_check` ✅, `lisp_test` ✅/❌.
5. **Ghi chú an toàn** — nếu lệnh có rủi ro.

## Giới hạn & leo thang

- Nếu yêu cầu cần thư viện ngoài (ObjectDBX, .NET) → nói rõ giới hạn.
- Nếu `lisp_test` fail > 3 lần → dừng, báo cáo nguyên nhân, đề xuất hướng khác.
- Không bao giờ lưu đè file mà người dùng chưa xác nhận.