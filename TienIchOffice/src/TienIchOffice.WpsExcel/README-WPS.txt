TIỆN ÍCH EXCEL VIỆT NAM CHO WPS SPREADSHEETS (v202701.01)
==========================================================

1. CÀI ĐẶT NHANH (KHUYÊN DÙNG - WINDOWS)
- Đóng tất cả cửa sổ WPS Office / WPS Spreadsheets.
- Chạy tệp CaiDat-TienIchExcel-WPS-202701.01-Setup.exe và bấm "Cài đặt / Cập nhật".
- Mở lại WPS Spreadsheets → tab "Tiện ích" sẽ xuất hiện trên thanh Ribbon.

2. CÀI ĐẶT THỦ CÔNG BẰNG TỆP ZIP (NẾU KHÔNG DÙNG BỘ CÀI EXE)
- Giải nén toàn bộ thư mục này vào:
  %AppData%\kingsoft\wps\jsaddons\TienIchExcelVN_202701.01\
- Mở (hoặc tạo) 2 tệp cấu hình trong %AppData%\kingsoft\wps\jsaddons\:
  a) jsplugins.xml:
     <jsplugins>
       <jsplugin name="TienIchExcelVN" type="et" enable="enable" url="file://" version="202701.01"/>
     </jsplugins>
  b) publish.xml:
     <jsplugins>
       <jsplugin name="TienIchExcelVN" type="et" enable="enable" url="file://" version="202701.01"/>
     </jsplugins>
- Khởi động lại WPS Spreadsheets.

3. CÁC TÍNH NĂNG CHÍNH TRÊN WPS SPREADSHEETS
- Đổi số thành chữ tiếng Việt / tiếng Anh (Đồng, Chỉ đọc số, USD) trực tiếp từ Ribbon.
- Xử lý văn bản: CHỮ HOA, chữ thường, Hoa đầu câu, Hoa Đầu Từ, Bỏ dấu TV, Làm sạch, Tách họ tên.
- Đổi bảng mã TCVN3 / VNI sang Unicode (dựa trên bảng UniKey).
- Tạo, xem trước trực tiếp và chèn VietQR (48 ngân hàng), QR tiếng Việt, Code 128, Code 39, EAN-13.
- Tra cứu Mã số thuế (MST) doanh nghiệp đơn lẻ và hàng loạt.
- Chuyển địa chỉ hành chính cũ → mới ngoại tuyến (11.963 dòng dữ liệu 2024–2025).
- Phân tích cấu trúc CCCD 12 chữ số (Giới tính, Năm sinh, Tỉnh/TP).
- Xem & xuất bảng tỷ giá Vietcombank trực tiếp vào sheet mới.
- Đối chiếu hai bảng dữ liệu theo cột khóa và xuất sheet báo cáo DoiChieu.
- Dịch văn bản vùng chọn (MyMemory / Google web).
- Xuất PDF vùng chọn, Đặt vùng in & Xem trước khi in, Hoàn tác 20 bước.

4. LƯU Ý VỀ HÀM CÔNG THỨC (UDF) TRÊN WPS FREE
- Khác với Excel (XLL) và ONLYOFFICE (AddCustomFunctionLibrary), phiên bản WPS Office miễn phí
  không hỗ trợ đăng ký hàm công thức tùy biến trực tiếp bằng JS Add-in.
- Thay vào đó, tất cả các tác vụ Đọc số, Đổi địa chỉ cũ → mới, Phân tích CCCD, Bỏ dấu, Làm sạch,
  Tách họ tên đều chạy trực tiếp chỉ với 1 bấm nút trên Ribbon hoặc bảng Tiện ích bên phải.

5. BẢN QUYỀN & LIÊN HỆ
- Tác giả: Hồ Phương Lâm (hophuonglam@outlook.com)
- GitHub: https://github.com/phuonglam505/TienichWordvaExcell
- Website: https://phuonglam505.github.io (https://phuonglam505.github.io/tien-ich-office.html)
- Giấy phép: GPL-2.0-or-later (kèm thông báo bản quyền UniKey).
