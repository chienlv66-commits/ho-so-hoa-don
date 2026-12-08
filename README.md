# Hệ thống Xuất Hồ Sơ Hóa Đơn - In Vạn Hải (Web App cho Vercel)

Web App giúp nhiều người dùng cùng truy cập để:
1. Tải **ảnh chụp hoặc file PDF hóa đơn** lên để **Gemini AI** tự động đọc thông tin (hoặc nhập tay trực tiếp).
2. Tự động gợi ý và điền thông tin khách hàng từ **Danh bạ** (tên công ty, MST, địa chỉ, người đại diện, chức vụ, SĐT, gợi ý địa điểm giao & người giao nhận). Cho phép thêm/sửa/xóa khách hàng ngay trên web.
3. Xuất ra **file Excel 2 sheet** (`Don dat hang` + `Bien ban giao nhan`) và **bản xem trước In / Lưu PDF 2 trang A4**.

---

## Hướng dẫn đưa lên GitHub và Deploy bằng Vercel

### Bước 1: Đưa thư mục `web-vercel` lên GitHub
1. Tạo 1 repository mới trên GitHub (ví dụ: `ho-so-hoa-don`).
2. Mở Terminal tại thư mục `web-vercel` và chạy:
   ```bash
   git init
   git add .
   git commit -m "Khoi tao Web App Ho so Hoa don"
   git branch -M main
   git remote add origin https://github.com/<ten-tai-khoan>/ho-so-hoa-don.git
   git push -u origin main
   ```

### Bước 2: Deploy lên Vercel & Gắn Gemini API Key (Bảo mật)
1. Truy cập [vercel.com](https://vercel.com), đăng nhập bằng GitHub $\rightarrow$ bấm **Add New... $\rightarrow$ Project** $\rightarrow$ chọn repository `ho-so-hoa-don`.
2. Trước khi bấm Deploy (hoặc sau khi deploy vào **Settings $\rightarrow$ Environment Variables**), thêm biến môi trường:
   - **Name:** `GEMINI_API_KEY`
   - **Value:** *(Dán mã khóa Gemini API Key của anh vào đây)*
3. Bấm **Deploy** (hoặc **Redeploy** nếu thêm biến môi trường sau).
4. Xong! Vercel sẽ cấp 1 đường link (ví dụ `https://ho-so-hoa-don.vercel.app`) để anh và mọi người trong công ty mở trình duyệt lên là dùng được ngay.

> **Lưu ý bảo mật:** Không bao giờ dán trực tiếp Gemini API Key vào code đưa lên GitHub. Luôn cấu hình qua **Environment Variables** trên Vercel (hoặc nhập tạm trong nút **Cài đặt Gemini Key** trên trình duyệt).
