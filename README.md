# OutlookWeb

Ứng dụng desktop Windows viết bằng **100% Pure Rust** tích hợp trực tiếp **Microsoft 365 Outlook Web** kết hợp trình đọc Offline đầy đủ cho các định dạng tệp của Outlook (`.msg`, `.eml`, `.pst`, `.ost`).

## Tính năng chính

- **Tích hợp trực tiếp Microsoft 365 Outlook Web** (`outlook.office.com` & `outlook.live.com`) trên nền Microsoft Edge WebView2 với phiên đăng nhập bền vững, tự ẩn thanh ứng dụng cột trái cho không gian đọc mail tối đa.
- **Giao diện siêu gọn**: Thanh tiêu đề frameless **34px** tích hợp Menu, Tab chuyển đổi mượt mà và cụm nút điều khiển chuẩn Windows 11.
- **Đọc Offline đầy đủ định dạng Outlook (Pure Rust)**:
  - **`.eml`** (MIME / RFC 5322): hiển thị HTML/Text, tự giải mã ảnh inline `cid:`, tải file đính kèm và mở lồng nhau `.eml`/`.msg` đính kèm.
  - **`.msg`** (OLE2 CFB V3 & V4): đọc đầy đủ email, giải nén Compressed RTF `[MS-OXRTFCP]`, đọc thông tin Lịch/Danh bạ/Công việc/Ghi chú và email đính kèm lồng nhau.
  - **`.pst` & `.ost`** (ANSI 32-bit, Unicode 64-bit & Outlook 2013/2016/2021/365 4K OST): duyệt cây thư mục, tìm kiếm cục bộ & toàn cục, đọc đầy đủ **Mail, Calendar, Contacts (People), Tasks & Sticky Notes**, hỗ trợ xuất ra **`.ics`**, **`.vcf`**, **`.eml`**.
- **Chạy nền dưới khay hệ thống (System Tray)**: ẩn xuống khay khi đóng cửa sổ, hỗ trợ menu chuột phải và tham số khởi chạy `--tray` / `--minimized`.
- **Khai báo tự động với Windows & Single-Instance**: tự động đăng ký `HKCU` Registry (không cần quyền Admin) cho `.msg`, `.eml`, `.pst`, `.ost` và mở file double-click từ Explorer vào tab mới của cửa sổ đang chạy.
- **Bộ cài đặt 1 file độc lập (`OutlookWebSetup.exe`) & Gỡ cài đặt chuẩn Windows**: cài đặt không cần quyền Admin, tạo lối tắt Start Menu & Desktop, xuất hiện đầy đủ trong **Windows Settings → Apps → Installed apps** để gỡ cài đặt sạch sẽ như phần mềm thông thường.

## Cài đặt nhanh (Windows 10 / 11)

1. Tải file **`OutlookWebSetup.exe`** mới nhất tại mục [Releases](https://github.com/0xAndyNew/Outlook-WebApp/releases).
2. Chạy `OutlookWebSetup.exe` và bấm **Cài đặt ngay** (hỗ trợ cài đặt im lặng qua `OutlookWebSetup.exe /S`).
3. Gỡ cài đặt bất kỳ lúc nào trong **Windows Settings → Apps → Installed apps → OutlookWeb → Uninstall**.

## Tự biên dịch từ mã nguồn

Yêu cầu: Rust (`stable-x86_64-pc-windows-gnu` hoặc `msvc`) và Python 3 (để đóng gói icon & payload nén).

```powershell
# Chạy kiểm thử tự động
cargo test

# Build bản Release & đóng gói bộ cài 1 file dist\OutlookWebSetup.exe
powershell -ExecutionPolicy Bypass -File scripts\build_installer.ps1
```
