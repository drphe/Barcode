# Phần mềm Quản lý Barcode & Bệnh nhân
**Khoa Xét Nghiệm — Viện Y Học Hải Quân**

Ứng dụng desktop viết bằng Rust (`eframe`/`egui` + `SQLite`) hỗ trợ **quét QR CCCD là in tem barcode ngay lập tức** không cần cài thêm phần mềm bên thứ 3:
- **In trực tiếp qua máy in Windows (Mặc định, không cần BarTender)**: vẽ tem Code128 + mã ID + tên bệnh nhân + số ống trực tiếp lên driver máy in Windows (TSC, Xprinter, Godex, Brother, v.v.).
- **Tùy chọn BarTender (`.btw`)**: vẫn hỗ trợ nếu khoa đã có sẵn mẫu `.btw` và cài `bartend.exe`.
- Quản lý danh sách bệnh nhân đúng cấu trúc file Excel mẫu (`STT`, `Họ và tên`, `Năm sinh`, `Nơi cư trú`, `Giới tính`, `Số CCCD/Mã ĐD`, `Đơn vị`, `Ngày làm`, `Lấy mẫu`).
- Quét QR CCCD bằng máy quét USB HID tại ô **Quét Thẻ** hoặc **Họ Tên**.
- Chế độ **Tự động cấp barcode**: tự sinh Mã ID 6 chữ số (`{Mã SID 3 số}{Serial 3 số}`, ví dụ `100430`), lưu DB, in ngay 1–5 ống (mặc định 4 ống), tự tăng serial và xóa trắng form chờ bệnh nhân tiếp theo.

## 1. Cấu hình in tem trực tiếp (Không cần BarTender)
1. Cắm máy in tem barcode và cài driver Windows bình thường.
2. Trong phần mềm, vào **File → Cài đặt máy in**:
   - **Chế độ in**: chọn `In trực tiếp Windows (Không cần BarTender)`.
   - **Máy in**: chọn máy in tem (hoặc để trống để dùng máy in mặc định của Windows).
   - **Kích thước tem**: chỉnh rộng x cao (mm) khớp khổ giấy tem của máy in (VD: `50 x 25 mm` hoặc `35 x 22 mm`).
3. Tích **Tự động cấp barcode**, nhập **Mã SID đơn vị** (3 số) và **Số bắt đầu**, chọn **Số ống** (mặc định 4), đặt con trỏ vào ô **Quét Thẻ** → quét QR CCCD là tự động lưu & in ngay.

## 2. Cấu hình máy quét QR CCCD (USB HID)
- Cắm máy quét QR USB vào máy tính (chế độ USB Keyboard / HID mặc định).
- Đảm bảo máy quét bật hậu tố **Enter (CR/LF)** sau khi quét xong.

## 3. Build từ mã nguồn
```bash
cargo test
cargo build --release
```
Dữ liệu SQLite lưu tại `%APPDATA%\BarcodeManager\data.db` (Windows) hoặc `~/.local/share/BarcodeManager/data.db` (Linux).
