TIỆN ÍCH EXCEL VIỆT NAM CHO ONLYOFFICE SPREADSHEETS (v202701.01)
=================================================================

1. CÀI ĐẶT NHANH (KHUYÊN DÙNG - WINDOWS)
- Đóng tất cả cửa sổ ONLYOFFICE Desktop Editors.
- Chạy tệp CaiDat-TienIchExcel-OnlyOffice-202701.01-Setup.exe và bấm "Cài đặt / Cập nhật".
- Mở lại ONLYOFFICE Spreadsheets → tab "Tiện ích Excel" sẽ xuất hiện trên Ribbon.

2. CÀI ĐẶT THỦ CÔNG BẰNG TỆP .plugin (Windows / macOS / Linux)
- Mở ONLYOFFICE Desktop Editors → tạo/mở một bảng tính (.xlsx).
- Chọn tab Plugins → Plugin Manager → nhấn nút cài đặt thủ công (Install plugin manually)
  và chọn tệp: TienIchExcel-OnlyOffice-v202701.01.plugin
- Hoặc giải nén tệp .plugin (định dạng ZIP) vào thư mục:
  %LocalAppData%\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\{8BA3C1D5-61D8-4E7E-8F44-6C5F2F2131A9}\

3. CÁC TÍNH NĂNG CHÍNH
- Đổi số thành chữ tiếng Việt / tiếng Anh (Đồng, Chỉ đọc số, USD).
- Xử lý văn bản: CHỮ HOA, chữ thường, Hoa đầu câu, Hoa đầu từ, Bỏ dấu TV, Làm sạch, Tách họ tên.
- Đổi bảng mã TCVN3 / VNI sang Unicode (dựa trên bảng UniKey).
- Tạo & xem trước VietQR (48 ngân hàng), QR tiếng Việt, Code 128, Code 39, EAN-13 và chèn trực tiếp vào bảng tính.
- Tra cứu Mã số thuế (MST) doanh nghiệp đơn lẻ và hàng loạt.
- Chuyển địa chỉ hành chính cũ → mới ngoại tuyến (11.963 dòng dữ liệu 2024–2025).
- Phân tích cấu trúc CCCD 12 chữ số (Giới tính, Năm sinh, Tỉnh/TP).
- Xem & xuất bảng tỷ giá Vietcombank trực tiếp vào sheet mới.
- Đối chiếu hai bảng dữ liệu theo cột khóa.
- Dịch văn bản vùng chọn (MyMemory / Google web).
- Hoàn tác tối đa 20 bước gần nhất của tiện ích.

4. 13 HÀM CÔNG THỨC BẢNG TÍNH TÍCH HỢP SẴN (NGOẠI TUYẾN)
- =DOCSO(so, [donVi])          : Đọc số nguyên sang chữ tiếng Việt
- =DOCSOEN(so, [donVi])        : Đọc số nguyên sang chữ tiếng Anh
- =DIACHIMOI(diaChi)           : Chuyển địa chỉ hành chính cũ → mới
- =DIACHIMOITRANGTHAI(diaChi)  : Trạng thái đối chiếu địa chỉ
- =DIACHIMOIGOIY(diaChi)       : Gợi ý các đơn vị hành chính mới
- =KIEMTRACCCD(cccd)           : Kiểm tra cấu trúc CCCD 12 số
- =CCCD_GIOITINH(cccd)         : Lấy Giới tính từ CCCD
- =CCCD_NAMSINH(cccd)          : Lấy Năm sinh từ CCCD
- =CCCD_TINHTHANH(cccd,[cu])   : Lấy Tỉnh/TP từ CCCD
- =BODAU(vanBan)               : Xóa dấu tiếng Việt
- =LAMSACHTEXT(vanBan)         : Làm sạch khoảng trắng thừa & ký tự ẩn
- =TACHHODEM(hoTen)            : Tách Họ và tên đệm
- =TACHTEN(hoTen)              : Tách Tên

5. BẢN QUYỀN & LIÊN HỆ
- Tác giả: Hồ Phương Lâm (hophuonglam@outlook.com)
- GitHub: https://github.com/phuonglam505/TienichWordvaExcell
- Website: https://phuonglam505.github.io (https://phuonglam505.github.io/tien-ich-office.html)
- Giấy phép: GPL-2.0-or-later (kèm thông báo bản quyền UniKey & ONLYOFFICE SDK).
