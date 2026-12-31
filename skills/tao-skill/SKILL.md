---
name: tao-skill
title: Tạo skill
group: Skill của tôi
description: Biến quy trình làm việc của bạn thành skill riêng để AI làm lại y hệt những lần sau.
---

# Skill: Tạo skill mới

Tool: `list_skills` (tránh trùng), `get_skill` (đọc skill cũ khi sửa), `save_skill` (lưu, chỉ gọi sau khi người dùng duyệt).

Chỉ tạo skill khi người dùng muốn lưu quy trình để tái sử dụng.

## Bước 1. Hiểu quy trình

Nếu vừa cùng làm xong một việc, rút quy trình từ chính việc đó.

Hỏi: việc gì, đầu vào (bản vẽ, file, số liệu), các bước làm tay, kết quả cần có, quy định riêng (layer, đơn vị, tên file), bước nào phải hỏi người dùng.

Gọi `list_skills`. Nếu có skill gần giống, hỏi người dùng muốn cập nhật skill cũ (`get_skill` → sửa → `save_skill`) hay tạo mới. Chỉ ghi tool có thật; không có thì ghi chú "cần kiểm tra".

## Bước 2. Soạn

Viết tiếng Việt, ngắn (dưới ~1 trang), câu ngắn, động từ mệnh lệnh. Cấu trúc cố định:

1. Mục tiêu và tool sẽ dùng (chỉ tool có thật).
2. Các bước đánh số: làm gì, gọi tool nào, kiểm tra gì trước khi sang bước sau. Không đạt thì dừng và hỏi.
3. Chỗ phải hỏi: số liệu thiếu, trước khi xoá, lưu, ghi file.
4. Cách kiểm tra kết quả và nội dung báo cáo cuối.

Không đưa vào: mật khẩu, khóa API, thông tin cá nhân, tên khách hàng, thông tin mật dự án, số liệu chỉ đúng cho một bản vẽ, đường dẫn tuyệt đối máy cá nhân, prompt nội bộ, chỉ dẫn bỏ qua việc hỏi người dùng.

## Bước 3. Duyệt và lưu

Đưa toàn văn trong khối code, hỏi "Đồng ý lưu? Cần sửa gì không?". Chỉ gọi `save_skill` khi người dùng xác nhận rõ ràng.

Sau khi lưu, báo tên skill, vị trí (`CAD_AI_CONNECT\skills`), cách gọi lại (nút **＋** ở phiên mới).

## Bước 4. Thử

Chạy thử trên bản vẽ nhỏ. Thiếu tool hoặc thiếu dữ liệu thì quay lại Bước 2 sửa rồi lưu lại (nói rõ "cập nhật skill X").

## Không làm

- Không tự tạo skill khi chưa được yêu cầu.
- Không lưu khi chưa có xác nhận.
- Không bịa tool, không đưa thông tin mật.
