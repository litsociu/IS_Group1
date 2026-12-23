# IS_Group1 – Hệ thống quản lý kho và phân phối FAHASA Gia Định

Đề tài môn Hệ thống thông tin quản lý.

## Cấu trúc

| Thư mục / tệp | Nội dung |
|---|---|
| `index.html` | Giao diện web |
| `apps-script/Code.gs` | API: đăng nhập, phân quyền, đọc/ghi dữ liệu |
| `apps-script/Commands.gs` | Lệnh nghiệp vụ |
| `apps-script/Schema.gs` | Cấu trúc bảng theo ERD |
| `data/FAHASA_GiaDinh_du_lieu.xlsx` | Dữ liệu mẫu (124 bảng) |

## Cài đặt

1. Tải `data/FAHASA_GiaDinh_du_lieu.xlsx` lên Google Drive và mở bằng Google Sheets.
2. Trong Google Sheets: Tiện ích mở rộng → Apps Script, tạo 3 tệp `Code.gs`, `Commands.gs`, `Schema.gs` với nội dung tương ứng.
3. Chạy `kiemTraCauTruc` để kiểm tra dữ liệu.
4. Triển khai → Ứng dụng web (Thực thi với tư cách: Tôi; Ai có quyền truy cập: Mọi người), sao chép URL `/exec`.
5. Gán URL vào biến `API_DEFAULT` trong `index.html` và mở trang.
