# Hoocmon Hạnh Phúc – Landing page

Workshop sức khoẻ nữ giới cùng TS.BS Phan Chí Thành, 8:30–11:00 Thứ Bảy 12/12/2026.

- `index.html`: toàn bộ trang (thiết kế Trăng hồng, quiz 10 câu, form đăng ký)
- `assets/`: ảnh bác sĩ và ảnh chia sẻ (og.jpg)
- `vercel.json`: cấu hình Vercel, có link riêng `/kham-pha` mở thẳng quiz
- `apps-script.gs`: mã Google Apps Script để lưu đăng ký vào Google Sheet

## Bước 1 – Nối form với Google Sheet (5 phút)

1. Tạo một Google Sheet mới, đặt tên ví dụ "Hoocmon Hạnh Phúc – Đăng ký".
2. Menu **Tiện ích mở rộng → Apps Script**. Xoá mã mẫu, dán toàn bộ nội dung `apps-script.gs`, bấm Lưu.
3. Bấm **Triển khai → Tùy chọn triển khai mới → Ứng dụng web**:
   - Thực thi với tư cách: **Tôi**
   - Người có quyền truy cập: **Bất kỳ ai**
4. Cấp quyền khi được hỏi, rồi sao chép **URL ứng dụng web** (kết thúc bằng `/exec`).
5. Mở `index.html`, tìm dòng `endpoint: ""` và dán URL vào giữa hai dấu ngoặc kép.

## Bước 2 – Đưa lên Vercel

**Cách nhanh nhất (không cần GitHub):**
1. Vào https://vercel.com, đăng nhập.
2. Chọn **Add New → Project**, kéo thả cả thư mục `hoocmon-hanh-phuc` vào (hoặc dùng Vercel CLI: `npx vercel --prod` trong thư mục này).
3. Vercel trả về đường dẫn dạng `https://hoocmon-hanh-phuc.vercel.app`.

**Hoặc qua GitHub:** đẩy thư mục này lên một repo, rồi trên Vercel chọn **Import Git Repository**. Mỗi lần sửa và đẩy lên, trang tự cập nhật.

## Các đường dẫn

- Trang chính: `https://<tên-miền>/`
- Link khám phá (cho sale làm PR): `https://<tên-miền>/kham-pha` (mở thẳng quiz, làm xong hiện form đăng ký)
- Gắn nguồn để biết khách từ đâu: thêm `?src=ten-sale`, ví dụ `/kham-pha?src=chi-lan`. Cột "Nguồn" trong Sheet sẽ ghi lại.

## Cập nhật số chỗ còn lại

Trong `index.html`, sửa `seatsLeft: null` thành số chỗ còn lại (ví dụ `seatsLeft: 37`), rồi triển khai lại.

## Lưu ý dữ liệu

- Điểm quiz chỉ được gửi về Sheet khi khách tích ô đồng ý; từng câu trả lời không được lưu.
- Không gắn Facebook Pixel hay công cụ quảng cáo vào phần quiz/form (dữ liệu sức khoẻ).
- Chỉ người phụ trách mới được chia sẻ quyền xem Sheet.
