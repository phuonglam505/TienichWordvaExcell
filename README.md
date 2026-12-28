# Tiện ích Word và Excel Việt Nam

Bộ add-in tiếng Việt miễn phí dành cho **Microsoft Word**, **Microsoft Excel** (C# .NET Framework 4.8) và **WPS Spreadsheets** (WPS JS Add-in) trên Windows Desktop.

Phiên bản mới nhất: **2027.01.01 (`202701.01`)** — phát triển lại đồng bộ từ nền tảng ổn định `v202611.05`, nâng cấp Microsoft Excel sang **Excel-DNA `.xll`** hiệu năng cao (15 công thức UDF có IntelliSense), bổ sung **phiên bản riêng cho WPS Spreadsheets** với tab Ribbon **Tiện ích**, bảng tác vụ 13 mục tách biệt và bộ cài 1-click.

> Xem chi tiết đầy đủ kèm hình ảnh tại **[Hướng dẫn sử dụng (HUONG-DAN.md)](docs/HUONG-DAN.md)** hoặc trang giới thiệu **[phuonglam.io.vn/tien-ich-office.html](https://phuonglam.io.vn/tien-ich-office.html)**.

---

## Tải bộ cài và mã nguồn (`v202701.01`)

Tất cả tệp phát hành được đặt tại [GitHub Releases (`addin`)](https://github.com/phuonglam505/TienichWordvaExcell/releases/tag/addin).

### 1. Phiên bản cho Microsoft Office (Word & Excel Desktop)

| Gói phát hành | Tệp tải về | Ghi chú |
|---|---|---|
| **Bộ cài tổng hợp (Word + Excel)** | [CaiDat-TienIchOffice-202701.01-Setup.exe](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/CaiDat-TienIchOffice-202701.01-Setup.exe) | Khuyên dùng — tích chọn cài Word và/hoặc Excel (4.7 MB) |
| **Add-in Excel riêng** | [CaiDat-TienIchExcel-202701.01-Setup.exe](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/CaiDat-TienIchExcel-202701.01-Setup.exe) | Excel-DNA `.xll` (tự chọn 64-bit / 32-bit), 15 hàm UDF (4.5 MB) |
| **Add-in Word riêng** | [CaiDat-TienIchWord-202701.01-Setup.exe](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/CaiDat-TienIchWord-202701.01-Setup.exe) | COM Add-in C# (.NET 4.8) AnyCPU (1.9 MB) |

### 2. Phiên bản cho WPS Office (WPS Spreadsheets)

| Gói phát hành | Tệp tải về | Ghi chú |
|---|---|---|
| **Bộ cài 1-click cho WPS Spreadsheets** | [CaiDat-TienIchExcel-WPS-202701.01-Setup.exe](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/CaiDat-TienIchExcel-WPS-202701.01-Setup.exe) | Khuyên dùng — tự cài vào `jsaddons`, gộp an toàn `jsplugins.xml` & đồng bộ `.xll` tương thích WPS (3.6 MB) |
| **Gói WPS JS Add-in thủ công (.zip)** | [TienIchExcel-WPS-v202701.01.zip](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/TienIchExcel-WPS-v202701.01.zip) | Dành cho người muốn giải nén thủ công vào `%AppData%\kingsoft\wps\jsaddons\` (379 KB) |

### 3. Mã nguồn đầy đủ

| Gói phát hành | Tệp tải về | Ghi chú |
|---|---|---|
| **Mã nguồn đầy đủ (Microsoft Office + WPS)** | [MaNguon-TienIchOffice-v202701.01.zip](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/MaNguon-TienIchOffice-v202701.01.zip) | Gồm `TienIchOffice.sln` (Core, Word, Excel, Updater, Setup, Tests) + `WebCore`, `WpsExcel`, `WebSetup` (1.95 MB) |

---

## Giao diện thực tế

### Thanh Ribbon Microsoft Word
![Thanh Ribbon Tiện ích Word](docs/screenshots/word-ribbon.png)

### Thanh Ribbon Microsoft Excel & 15 hàm công thức UDF (có IntelliSense)
![Thanh Ribbon Tiện ích Excel](docs/screenshots/excel-ribbon.png)

### Tạo & xem trước VietQR trực tiếp · Bảng tỷ giá Vietcombank
| Tạo & xem trước VietQR sắc nét | Bảng tỷ giá ngoại tệ Vietcombank |
|---|---|
| ![Thanh toán VietQR](docs/screenshots/vietqr-preview.png) | ![Bảng tỷ giá Vietcombank](docs/screenshots/currency-viewer.png) |

### Phiên bản WPS Spreadsheets — Tab Ribbon `Tiện ích` & Bảng tác vụ tách biệt
![Thanh Ribbon Tiện ích trên WPS Spreadsheets](docs/screenshots/wps-ribbon.png)

| Bảng tác vụ 13 mục tách biệt (Đổi bảng mã · Tỷ giá · Hướng dẫn 15 công thức) | Bộ cài 1-click cho WPS Spreadsheets |
|---|---|
| ![Bảng tác vụ WPS Spreadsheets](docs/screenshots/wps-panel.png) | ![Bộ cài WPS Spreadsheets](docs/screenshots/wps-setup.png) |

---

## Tính năng nổi bật

- **Microsoft Word**: Đổi số thành chữ tiếng Việt/Anh (3 đơn vị); đổi kiểu chữ & làm sạch giữ nguyên định dạng từng ký tự; chuẩn hóa văn bản & nối dòng PDF có xem trước; đổi bảng mã **TCVN3 / VNI Windows → Unicode** (UniKey, giữ GPL-2.0); định dạng tài liệu hành chính; tạo & xem trước VietQR, Code 128/39, EAN-13, QR tiếng Việt; dịch vùng chọn (MyMemory / Google web / Tự động); hoàn tác `Ctrl+Z`.
- **Microsoft Excel**:
  - **15 hàm công thức UDF gốc** có IntelliSense: `=DocSo`, `=DocSoEN`, `=DiaChiMoi`, `=DiaChiMoiTrangThai`, `=DiaChiMoiGoiY`, `=Dich`, `=DichTrangThai`, `=KiemTraCCCD`, `=CCCD_GioiTinh`, `=CCCD_NamSinh`, `=CCCD_TinhThanh`, `=BoDau`, `=LamSachText`, `=TachHoDem`, `=TachTen`.
  - Bảng tỷ giá Vietcombank có ô tìm nhanh & sao chép 1 chạm; tra cứu MST (Thongtincongty.vn → dự phòng MaSoThue); đổi địa chỉ hành chính cũ–mới ngoại tuyến (dữ liệu 2026.10.8 + lịch sử 2024–2025); phân tích CCCD; tạo VietQR & mã vạch/QR; đối chiếu hai bảng (báo cáo chi tiết hoặc tô màu trực tiếp); xuất PDF & in vùng chọn; hoàn tác 20 bước.
- **WPS Spreadsheets (mới trên `v202701.01`)**:
  - Tab Ribbon **Tiện ích** kèm gợi ý hướng dẫn sử dụng chi tiết khi rê chuột vào từng biểu tượng.
  - Bảng tác vụ bên phải tách biệt hoàn toàn **13 mục độc lập** (*Đọc số, Văn bản, Đổi bảng mã, VietQR, Mã vạch / QR, Tra MST, Địa chỉ, CCCD, Tỷ giá, Đối chiếu, Dịch, Công thức, Giới thiệu*) kèm khung hướng dẫn & công thức mẫu ngay dưới mỗi mục.
  - **Thao tác 1 chạm sang ô kế bên phải**: Đọc số VN/EN, Tách họ tên, Phân tích CCCD, Tra cứu MST (VietQR Business API / Cục Thuế điền Tên công ty & Địa chỉ vào 2 ô phải), tạo **Mã vạch / QR** (QR UTF-8, Code 128, Code 39, EAN-13) chèn thẳng vào ô bên phải và tự nới chiều cao dòng.
  - Xem trực tiếp bảng tỷ giá Vietcombank & ghi nhanh ra sheet `TyGiaVCB`; Xuất PDF vùng chọn, In vùng chọn và Hoàn tác 20 bước.
  - Tự động tương thích khi cài song song với bản Excel `.xll` (tắt hẳn hộp thoại lỗi COM trên WPS mà vẫn dùng được đủ 15 công thức `=DOCSO`, `=DIACHIMOI`, `=KIEMTRACCCD`...).

## Cài đặt nhanh

- **Cho Microsoft Office (Word & Excel)**: Đóng Word/Excel → chạy `CaiDat-TienIchOffice-202701.01-Setup.exe` → bấm **Cài đặt / Cập nhật** → mở lại Office.
- **Cho WPS Spreadsheets**: Đóng hẳn WPS Office (kể cả biểu tượng dưới khay hệ thống) → chạy `CaiDat-TienIchExcel-WPS-202701.01-Setup.exe` → bấm **Cài đặt / Cập nhật** → mở lại WPS Spreadsheets để dùng tab **Tiện ích**.

Xem hướng dẫn chi tiết từng tính năng tại **[docs/HUONG-DAN.md](docs/HUONG-DAN.md)**.

## Yêu cầu hệ thống & Quyền riêng tư

- **Microsoft Office**: Word / Excel bản Desktop trên Windows (32-bit hoặc 64-bit), .NET Framework 4.8 (có sẵn trên Windows 10/11).
- **WPS Office**: WPS Spreadsheets trên Windows 10/11 (hỗ trợ cả bản WPS miễn phí qua WPS JS Add-in).
- Các thao tác văn bản, đổi bảng mã, đọc số, CCCD, địa chỉ cũ–mới và đối chiếu bảng chạy **100% ngoại tuyến**. Chỉ các tính năng VietQR, tạo ảnh mã, dịch ngôn ngữ, tra MST, xem tỷ giá và kiểm tra cập nhật mới cần Internet.

## Mã nguồn, giấy phép & hỗ trợ

- Mã nguồn đầy đủ nằm trong thư mục [`TienIchOffice/`](TienIchOffice) và tệp `MaNguon-TienIchOffice-v202701.01.zip`.
  - Build Microsoft Office (C#): `powershell -File TienIchOffice\scripts\build.ps1`
  - Build WPS & kiểm thử WebCore (Node.js + C# WebSetup): `powershell -File TienIchOffice\scripts\build-web-addins.ps1`
- Phần chuyển bảng mã UniKey giữ nguyên giấy phép **GPL-2.0-or-later** (`TienIchOffice/LICENSE-GPL-2.0.txt`).
- Báo lỗi hoặc góp ý tại [GitHub Issues](https://github.com/phuonglam505/TienichWordvaExcell/issues) hoặc email `hophuonglam@outlook.com`.
