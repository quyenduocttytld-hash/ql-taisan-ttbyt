# HỆ THỐNG QUẢN LÝ TRANG THIẾT BỊ Y TẾ VÀ TÀI SẢN CÔNG
**Đơn vị áp dụng:** TRẠM Y TẾ PHƯỜNG LANGBIANG – ĐÀ LẠT

---

## 1. KIẾN TRÚC & THÔNG TIN CƠ SỞ DỮ LIỆU
- **Backend:** Python 3.12 + FastAPI + Uvicorn.
- **Frontend:** HTML5 / CSS3 / JavaScript thuần (100% tiếng Việt, responsive trên máy tính, máy tính bảng, điện thoại, không phụ thuộc CDN ngoài).
- **Cơ sở dữ liệu thực tế:** SQLite (`data/ttbyt_langbiang.db`) bật chế độ `WAL` và `PRAGMA foreign_keys = ON`.
  - Khi khởi tạo lần đầu, hệ thống chỉ tạo **3 điểm trạm mặc định** (`Điểm trạm 1`, `Điểm trạm 2`, `Điểm trạm 3`) và tài khoản quản trị mặc định — **không sử dụng dữ liệu thiết bị giả làm dữ liệu chính thức**.
- **Bảo mật & Mã hóa:**
  - Mật khẩu băm bằng `PBKDF2-HMAC-SHA256` (200.000 vòng lặp + salt ngẫu nhiên).
  - Phiên đăng nhập sử dụng cookie `HttpOnly` ký `HMAC-SHA256`.
  - Trường nhạy cảm (`so_chung_tu`, `nguoi_phu_trach`) được mã hóa đối xứng `Fernet` (`AES-128-CBC + HMAC-SHA256`) bằng khóa cục bộ `data/.fernet_key`.
  - Phân quyền 3 cấp: `admin` (Quản trị viên / Trưởng trạm), `manager` (Cán bộ quản lý tài sản / Kế toán), `viewer` (Nhân viên điểm trạm).
  - OCR & đọc tài liệu chạy **100% cục bộ** (`RapidOCR`, `pdfplumber`, `PyMuPDF`, `openpyxl`, `python-docx`), **không gửi dữ liệu hay thông tin người bệnh ra dịch vụ AI bên ngoài**. Có bộ lọc cảnh báo thông tin định danh người bệnh (BHYT, CCCD, họ tên bệnh nhân).

---

## 2. HƯỚNG DẪN CÀI ĐẶT & KHỞI CHẠY
### Bước 1: Cài đặt thư viện (nếu triển khai trên máy mới)
```powershell
pip install -r requirements.txt
```

### Bước 2: Khởi chạy hệ thống
```powershell
python run.py
```
Mặc định website chạy tại: `http://127.0.0.1:8000`
- Để cho phép các máy trong mạng nội bộ (LAN) của Trạm Y tế truy cập:
```powershell
$env:TTBYT_HOST="0.0.0.0"
$env:TTBYT_PORT="8000"
python run.py
```

### Bước 3: Đăng nhập lần đầu
- Tài khoản quản trị mặc định: `admin`
- Mật khẩu mặc định: `Langbiang@2026`
- **Lưu ý:** Sau khi đăng nhập lần đầu, vào góc dưới thanh bên trái bấm **Đổi MK** để đổi mật khẩu quản trị.

---

## 3. PHƯƠNG ÁN TRIỂN KHAI & SAO LƯU ĐỊNH KỲ
1. **Triển khai nội bộ (LAN / Máy chủ Trạm Y tế):**
   - Cài đặt trên máy tính chủ tại Điểm trạm 1, mở cổng `8000` trong Firewall nội bộ để Điểm trạm 2 và Điểm trạm 3 truy cập qua trình duyệt web trên máy tính, máy tính bảng hoặc điện thoại.
   - Nếu triển khai qua Internet, đặt sau Reverse Proxy (Nginx / Caddy) có chứng chỉ HTTPS.
2. **Sao lưu dữ liệu (Backup):**
   - Vào mục **Nhật ký, Tài khoản & Sao lưu** → bấm **Tải bản sao lưu (.zip)**.
   - Tệp `.zip` chứa bản chụp nóng cơ sở dữ liệu SQLite, toàn bộ tệp hình ảnh/hồ sơ trong `uploads/` và `manifest.json` kiểm tra toàn vẹn `SHA-256`.
   - Khuyến nghị sao lưu hàng tuần sang ổ cứng ngoài hoặc Google Drive nội bộ của Trạm.
   - **Lưu ý bảo mật:** Sao lưu thêm 2 tệp khóa `data/.secret_key` và `data/.fernet_key` ở nơi an toàn để giải mã dữ liệu khi chuyển máy chủ.
3. **Khôi phục dữ liệu (Restore):**
   - Tại mục **Nhật ký, Tài khoản & Sao lưu**, chọn tệp `.zip` đã sao lưu và bấm **Khôi phục dữ liệu**. Hệ thống tự động kiểm tra toàn vẹn `SHA-256` trước khi ghi đè.

---

## 4. KIỂM THỬ HỆ THỐNG
Chạy bộ kiểm thử tự động (sử dụng CSDL tạm riêng biệt, không ảnh hưởng dữ liệu thật):
```powershell
python -m pytest -v
```
