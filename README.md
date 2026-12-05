# Thiệp mời Tất niên 2026 · Mini Hippo

Thiệp mời online cho buổi tất niên của Phòng Kinh doanh và Phòng Chuyên môn, có form xác nhận tham dự ghi về Google Sheet.

- `index.html` — toàn bộ thiệp (một file, Vercel phục vụ dạng trang tĩnh, không cần build)
- `apps-script/Code.gs` — API nhận xác nhận và ghi vào sheet **RSVP Tất niên 2026 - Mini Hippo**

## 1. Bật API ghi câu trả lời (Apps Script)

1. Vào https://script.google.com → **Dự án mới**, dán nội dung `apps-script/Code.gs`.
2. **Triển khai → Tùy chọn triển khai mới → Ứng dụng web**
   - Thực thi với tư cách: **Tôi**
   - Ai có quyền truy cập: **Bất kỳ ai**
3. Cấp quyền khi Google hỏi, rồi chép link dạng `https://script.google.com/macros/s/.../exec`.
4. Mở `index.html`, dán link đó vào `apiUrl` trong phần `CONFIG`, commit lên GitHub.

Khi `apiUrl` còn trống, thiệp hiện dòng "Bản xem trước" và xác nhận không được lưu.

## 2. Deploy lên Vercel

1. Vào https://vercel.com/new, đăng nhập bằng GitHub.
2. Chọn repo `tat_nien_minihippo` → **Import**.
3. Framework Preset: **Other**, không cần lệnh build → **Deploy**.

Mỗi lần push lên nhánh `main`, Vercel tự deploy lại.

## 3. Gửi thiệp

- Link chung: `https://<tên-dự-án>.vercel.app`
- Link ghi sẵn tên từng người: `https://<tên-dự-án>.vercel.app/?ten=Thảo%20Nhi`

## Sửa nội dung

Mọi nội dung hay đổi (giờ, địa điểm, ảnh, nhạc, timeline, cột mốc, liên hệ) nằm trong `CONFIG` ở đầu thẻ `<script>` cuối `index.html`. Ảnh và nhạc cần link `https://` công khai; ảnh trên Google Drive dùng dạng `https://lh3.googleusercontent.com/d/<ID ảnh>`.
