# gia.hoangphat360.vn — Bảng Tra Giá Nội Bộ Hoàng Phát 360

Bộ mã nguồn hoàn chỉnh triển khai lên **GitHub Pages** (`https://gia.hoangphat360.vn`), đọc live **Giá + màu chữ Đen/Đỏ nhân viên tô tay + ô tích Tồn ngoài** trực tiếp từ file Google Sheet **BẢNG GIÁ 360**.

## Cấu trúc thư mục
- `index.html` — Giao diện Liquid Glass OLED Aurora (tự động đồng bộ API, 4 chế độ màu nền, Trình chiếu, Sửa kho, Copy báo giá Zalo & tính góp nhanh).
- `CNAME` — Khai báo tên miền `gia.hoangphat360.vn` cho GitHub Pages.
- `assets/` — Ảnh sản phẩm tách nền trong suốt (`den.webp`, `do.webp`, `xanh.webp`, `bac.webp`, `cam.webp`, `xanhdam.webp`).
- `apps-script/GiaHP360_API.gs` — Code dán vào Google Sheet **BẢNG GIÁ 360** để xuất API JSON cho web và kéo giá tự động từ Haravan.

## 3 bước đưa lên `https://gia.hoangphat360.vn`

### Bước 1: Tạo repo GitHub Pages & trỏ DNS
1. Tạo repo mới trên GitHub (ví dụ `gia-hp360`) và đẩy toàn bộ thư mục này lên nhánh `main` (có thể kéo thẳng vào GitHub Desktop giống `laptop.hoangphat360.vn`).
2. Vào **Settings → Pages** → chọn nhánh `main` (`/root`) → bật **Enforce HTTPS**.
3. Vào trang quản lý DNS của `hoangphat360.vn`, thêm 1 bản ghi **CNAME**:
   - **Host / Name:** `gia`
   - **Value / Target:** `<tên-github-của-bạn>.github.io`

### Bước 2: Bật API đọc dữ liệu trên Google Sheet `BẢNG GIÁ 360`
1. Mở Google Sheet **BẢNG GIÁ 360** → **Tiện ích mở rộng → Apps Script**.
2. Dán toàn bộ nội dung file `apps-script/GiaHP360_API.gs` vào rồi bấm **Lưu**.
3. Bấm **Triển khai (Deploy) → Tạo bản triển khai mới (New deployment)**:
   - Loại: **Ứng dụng web (Web app)**
   - Thực thi với tư cách: **Tôi (Me)**
   - Ai có quyền truy cập: **Bất kỳ ai (Anyone)**
4. Copy link Web App vừa tạo (`https://script.google.com/macros/s/.../exec`).

### Bước 3: Nối link API vào `index.html`
1. Mở `index.html`, tìm dòng `API_URL: ''` trong `LIVE_CONFIG` và dán link Web App vừa copy vào.
2. Push lại lên GitHub → mở `https://gia.hoangphat360.vn` là cả 3 chi nhánh xem live 100% giá, màu chữ Đen/Đỏ và ô tích `Tồn ngoài`.
