# Hướng dẫn sử dụng Tiện ích Word & Excel Việt Nam (v2027.01.01)

Bộ add-in miễn phí phát triển đồng bộ trên nền **C# (.NET Framework 4.8)** cho **Microsoft Word** và **Microsoft Excel** bản Desktop trên Windows (32-bit & 64-bit).

---

## 1. Cài đặt & Nâng cấp

![Giao diện bộ cài Tiện ích Word & Excel Việt Nam](screenshots/setup-installer.png)

### Chọn bộ cài phù hợp
- **Bộ cài tổng hợp** (`CaiDat-TienIchOffice-202701.01-Setup.exe`): Tích chọn cài Word, Excel hoặc cả hai cùng lúc (khuyên dùng).
- **Bộ cài riêng Word** (`CaiDat-TienIchWord-202701.01-Setup.exe`): Chỉ cài COM Add-in cho Word.
- **Bộ cài riêng Excel** (`CaiDat-TienIchExcel-202701.01-Setup.exe`): Chỉ cài XLL Add-in hiệu năng cao cho Excel (tự nhận diện Office 64-bit / 32-bit).

### Các bước cài đặt
1. Lưu tài liệu / sổ tính và **đóng hẳn Microsoft Word & Excel** (bộ cài sẽ hiển thị trạng thái xanh *"Sẵn sàng cài đặt"* khi không còn tiến trình Office chạy nền).
2. Chạy tệp `.exe` và bấm **Cài đặt / Cập nhật**.
3. Mở lại Word hoặc Excel — tab **Tiện ích Word** / **Tiện ích Excel** sẽ xuất hiện ngay trên thanh Ribbon.

> **Nâng cấp từ bản v202611.05 (VBA `.xlam`)**: Bộ cài mới sẽ tự động gỡ đăng ký tệp `.xlam` cũ, thay thế bằng `.xll` gốc, giữ nguyên cấu hình cá nhân và tự khôi phục mục nếu Office từng vô hiệu hóa. Không cần quyền Admin, không cần bật Trust Center VBA.

---

## 2. Sử dụng trên Microsoft Word

![Thanh Ribbon Tiện ích Word Việt Nam](screenshots/word-ribbon.png)

### Nhóm Đổi số thành chữ
- **Đơn vị đọc số**: Chọn `Chỉ đọc số`, `Đồng` hoặc `Đô la Mỹ` (nhớ riêng cho Word).
- **Tiếng Việt / Tiếng Anh**: Bôi đen một số nguyên (hỗ trợ dấu chấm/phẩy/khoảng trắng ngăn nhóm 3 số, phạm vi $\pm 999.999.999.999.999$) rồi bấm lệnh. Phần chữ sẽ được chèn gọn trong ngoặc đơn ngay sau số gốc. Bấm `Ctrl+Z` để hoàn tác.

### Nhóm Xử lý văn bản
- **CHỮ HOA / chữ thường / Hoa đầu câu / Hoa đầu từ / Làm sạch**: Đổi trực tiếp trên đoạn chữ thuần trong nội dung chính, **giữ nguyên định dạng từng ký tự** (in đậm, nghiêng, màu chữ).
- **Chuẩn hóa văn bản**: Mở cửa sổ xem trước trực tiếp; cho phép bỏ khoảng trắng thừa/ẩn, chuẩn dấu câu, gộp dòng trống thừa và nối dòng bị ngắt khi sao chép từ PDF.
- **Đổi bảng mã (TCVN3 / VNI → Unicode)**: Chọn đúng nguồn TCVN3 (`.VnTime`) hoặc VNI Windows (`VNI-Times`), tích chọn nếu nguồn là phông chữ HOA (`.VnTimeH`), xem trước kết quả rồi bấm áp dụng (tự chuyển phông sang Times New Roman, giữ định dạng, hỗ trợ `Ctrl+Z`).
- **Định dạng tài liệu**: Áp dụng nhanh phông chữ, cỡ chữ, giãn dòng, thụt đầu dòng và tùy chọn căn lề chuẩn văn bản hành chính cho vùng chọn hoặc toàn bộ tài liệu.

### Nhóm Thanh toán VietQR & Mã vạch/QR
- **Thanh toán VietQR**: Tìm nhanh ngân hàng theo tên/mã BIN, nhập số tài khoản, tên chủ tài khoản (tùy chọn), số tiền (nhập `50000` hoặc `50.000`, để trống nếu muốn người chuyển tự nhập) và nội dung. Bấm **Xem trước QR** để kiểm tra mã ngay trong form, nhấp đúp phóng to hoặc bấm **Tạo & chèn QR**.
- **Tạo mã (Code 128, Code 39, EAN-13, QR tiếng Việt)**: Xem trước và chèn ảnh mã độ phân giải cao tại con trỏ.

### Nhóm Dịch ngôn ngữ
- Bấm **Cài đặt dịch** để chọn cặp ngôn ngữ nguồn/đích (12 ngôn ngữ) và chế độ **Tự động** (MyMemory → dự phòng Google web), **MyMemory** hoặc **Google web**.
- Bôi đen tối đa 20.000 ký tự rồi bấm **Dịch vùng chọn** — bản dịch sẽ được chèn gọn xuống dưới đoạn gốc; có nút **Dừng** và hỗ trợ `Ctrl+Z`.

---

## 3. Sử dụng trên Microsoft Excel

![Thanh Ribbon Tiện ích Excel Việt Nam kèm công thức UDF](screenshots/excel-ribbon.png)

### 15 hàm công thức Excel (UDF) tích hợp sẵn IntelliSense
Khi gõ dấu `=` trên thanh công thức, Excel sẽ tự gợi ý tên hàm và mô tả tham số:

| Công thức | Cú pháp | Mô tả |
|---|---|---|
| Đọc số tiếng Việt | `=DocSo(A2)` hoặc `=DocSo(A2,"dong")` | Đọc số nguyên sang chữ tiếng Việt (`"number"`, `"dong"`, `"usd"` hoặc hậu tố tự nhập) |
| Đọc số tiếng Anh | `=DocSoEN(A2)` hoặc `=DocSoEN(A2,"usd")` | Đọc số nguyên sang chữ tiếng Anh |
| Địa chỉ cũ → mới | `=DiaChiMoi(A2)` | Chuyển địa chỉ hành chính cũ sang mới (ngoại tuyến, dữ liệu 2026.10.8 + lịch sử 2024–2025) |
| Trạng thái địa chỉ | `=DiaChiMoiTrangThai(A2)` | Trả lý do đối chiếu (sáp nhập toàn bộ / chia tách / trùng tên / chưa khớp) |
| Gợi ý địa chỉ mới | `=DiaChiMoiGoiY(A2)` | Liệt kê các đơn vị hành chính mới có thể tương ứng |
| Dịch văn bản | `=Dich(A2)` hoặc `=Dich(A2,"vi","en")` | Dịch văn bản trong ô (cần Internet, có cache phiên làm việc) |
| Trạng thái dịch | `=DichTrangThai(A2)` | Trả `OK` hoặc lý do lỗi dịch |
| Kiểm tra CCCD | `=KiemTraCCCD(A2)` | Trả `TRUE`/`FALSE` kiểm tra cấu trúc CCCD 12 số |
| Giới tính CCCD | `=CCCD_GioiTinh(A2)` | Trả `Nam` / `Nữ` |
| Năm sinh CCCD | `=CCCD_NamSinh(A2)` | Trả năm sinh 4 chữ số |
| Tỉnh/TP CCCD | `=CCCD_TinhThanh(A2)` hoặc `=CCCD_TinhThanh(A2,TRUE)` | Trả tên tỉnh/TP (`TRUE` để hiện tên cũ như Hà Tây, Thừa Thiên Huế) |
| Bỏ dấu tiếng Việt | `=BoDau(A2)` | Xóa dấu tiếng Việt chuẩn Unicode |
| Làm sạch chuỗi | `=LamSachText(A2)` | Xóa khoảng trắng thừa, tab, xuống dòng và ký tự ẩn |
| Tách Họ & đệm | `=TachHoDem(A2)` | Lấy phần họ và tên đệm |
| Tách Tên | `=TachTen(A2)` | Lấy phần tên gọi |

> **Lưu ý dấu phân cách tham số**: Tùy cấu hình vùng Windows/Excel, dấu ngăn tham số trong công thức là dấu phẩy `,` hoặc dấu chấm phẩy `;`.

### Thanh toán VietQR xem trước trực tiếp

![Hộp thoại tạo và xem trước VietQR](screenshots/vietqr-preview.png)

- Hỗ trợ tìm nhanh ngân hàng theo tên hoặc mã BIN, lưu tài khoản mặc định dùng cho lần sau.
- Xem trước hình ảnh mã VietQR sắc nét ngay trong cửa sổ (render trực tiếp SVG chuẩn), nhấp đúp để phóng to hoặc sao chép ảnh vào clipboard.

### Xem & sao chép tỷ giá Vietcombank

![Bảng tỷ giá ngoại tệ Vietcombank](screenshots/currency-viewer.png)

- Tải trực tiếp bảng tỷ giá XML chính thức từ Vietcombank (cache 5 phút).
- Có ô tìm nhanh mã/tên ngoại tệ, tự làm nổi bật ngoại tệ chính (`AUD`, `EUR`, `GBP`, `JPY`, `USD`).
- Chọn dòng (`Ctrl`/`Shift`) rồi bấm **Chép dòng chọn** (`Ctrl+C`) hoặc **Chép toàn bảng**, sau đó dán (`Ctrl+V`) trực tiếp vào Excel thành 5 cột chuẩn.

### Các công cụ bảng tính chuyên sâu khác
- **Tra cứu MST**: Chọn cột MST (tối đa 100 mã/lần, lưu dạng Text), để trống 2 cột bên phải → tự động tra từ *Thongtincongty.vn* (địa chỉ theo CQT), dự phòng *MaSoThue* (địa chỉ Thuế), có thanh tiến trình và nút **Dừng**.
- **Địa chỉ cũ → mới (xuất báo cáo)**: Chọn cột địa chỉ cũ rồi bấm nút để xuất sổ tính báo cáo riêng kèm trạng thái, gợi ý và số nghị quyết.
- **Đối chiếu hai bảng**: Hỗ trợ 2 chế độ: (1) Đối chiếu theo cột khóa xuất báo cáo 5 sheet (*TongHop*, *KhacThongTin*, *ChiCoO_A*, *ChiCoO_B*, *MaLoi_Trung*), hoặc (2) Tô màu trực tiếp các ô lệch giữa 2 vùng cùng kích thước (có thể hoàn tác màu bằng nút **Hoàn tác**).
- **Xuất PDF vùng chọn / In vùng chọn**: Xuất hoặc xem trước in gọn đúng vùng chọn vừa 1 trang ngang; tự động khôi phục lại toàn bộ thiết lập Page Layout ban đầu.
- **Hoàn tác**: Lưu 20 bước gần nhất của tiện ích trong phiên Excel (văn bản, tách tên, đọc số, CCCD, MST, dịch, tô màu đối chiếu).

---

## 4. Tự động cập nhật & Gỡ cài đặt

- **Kiểm tra cập nhật**: Add-in tự kiểm tra nền nhẹ nhàng mỗi 24 giờ; khi có bản mới, nút Cập nhật trên Ribbon sẽ đổi nhãn sang **`Có bản mới!`**. Bấm vào nút để xem ghi chú phát hành, tải bộ cài có kiểm tra **SHA-256** và tự động cập nhật sau khi đóng Office.
- **Gỡ cài đặt**: Đóng Word/Excel, chạy lại bộ cài `.exe` và chọn **Gỡ cài đặt**. Cấu hình cá nhân được giữ lại an toàn.
- **Chưa thấy tab trên Ribbon?**: Đóng hẳn Office rồi chạy lại bộ cài để tự động đăng ký lại và khôi phục `DisabledItems`. Nếu vẫn cần hỗ trợ, gửi báo lỗi tại [GitHub Issues](https://github.com/phuonglam505/TienichWordvaExcell/issues).


---

## Phiên bản dành cho WPS Spreadsheets (`v202701.01`)

### Cài đặt nhanh 1 chạm
1. Lưu bảng tính và đóng hẳn WPS Office (chuột phải biểu tượng WPS ở khay hệ thống → **Thoát / Exit**).
2. Tải và chạy **[CaiDat-TienIchExcel-WPS-202701.01-Setup.exe](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/CaiDat-TienIchExcel-WPS-202701.01-Setup.exe)** → bấm **Cài đặt / Cập nhật**.
3. Bộ cài tự giải nén add-in vào `%AppData%\kingsoft\wps\jsaddons\TienIchExcelVN_202701.01\`, gộp an toàn `jsplugins.xml` & `publish.xml` (giữ nguyên các add-in khác) và tự đồng bộ tệp `.xll` nếu máy có cài bản Excel.
4. Mở lại WPS Spreadsheets → chọn tab **Tiện ích** trên thanh Ribbon.

![Thanh Ribbon Tiện ích trên WPS Spreadsheets](screenshots/wps-ribbon.png)

### Các thao tác nhanh 1 chạm trên WPS Spreadsheets
- **Đọc số VN / EN**: Chọn cột số → chọn **Đơn vị số** (*Đồng*, *Chỉ đọc số*, *USD*) → bấm **Đọc số VN / EN** (tự ghi sang cột bên phải).
- **Tra cứu MST 1 chạm**: Chọn 1 ô hoặc cả cột MST (tối đa 50 mã) → bấm **Tra cứu MST** → tự động điền **Tên công ty** và **Địa chỉ** vào 2 ô kế bên phải.
- **Mã vạch / QR 1 chạm**: Chọn 1 ô hoặc cột dữ liệu → bấm **Mã vạch / QR** → chọn *QR tiếng Việt*, *Code 128*, *Code 39* hoặc *EAN-13* → tự chèn hình sang ô kế bên phải và tự nới chiều cao dòng.
- **Bảng tác vụ bên phải tách biệt 13 mục**: *Đọc số, Văn bản, Đổi bảng mã, VietQR, Mã vạch / QR, Tra MST, Địa chỉ, CCCD, Tỷ giá, Đối chiếu, Dịch, Công thức, Giới thiệu*, kèm khung hướng dẫn & công thức mẫu ngay bên dưới mỗi mục.

![Bảng tác vụ 13 mục tách biệt trên WPS Spreadsheets](screenshots/wps-panel.png)
