# Tiện ích Word và Excel Việt Nam

Bộ add-in miễn phí phát triển đồng bộ trên nền **C# (.NET Framework 4.8)** cho **Microsoft Word** và **Microsoft Excel** bản Desktop trên Windows (32-bit & 64-bit).

Phiên bản mới nhất: **2027.01.01 (`202701.01`)** — phát triển lại toàn diện từ nền tảng ổn định `v202611.05`, đồng bộ công nghệ C# (chuyển Excel từ VBA `.xlam` sang **Excel-DNA `.xll`** hiệu năng cao), nâng cấp giao diện DPI cao, xem trước VietQR trực tiếp và trình cập nhật mới.

> Xem chi tiết đầy đủ kèm hình ảnh tại **[Hướng dẫn sử dụng (HUONG-DAN.md)](docs/HUONG-DAN.md)** hoặc trang giới thiệu **[phuonglam.io.vn/tien-ich-office.html](https://phuonglam.io.vn/tien-ich-office.html)**.

---

## Tải bộ cài và mã nguồn (`v202701.01`)

Tất cả tệp phát hành được đặt tại [GitHub Releases (`addin`)](https://github.com/phuonglam505/TienichWordvaExcell/releases/tag/addin).

| Gói phát hành | Tệp tải về | Ghi chú |
|---|---|---|
| **Bộ cài tổng hợp (Word + Excel)** | [CaiDat-TienIchOffice-202701.01-Setup.exe](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/CaiDat-TienIchOffice-202701.01-Setup.exe) | Khuyên dùng — tích chọn cài Word và/hoặc Excel |
| **Add-in Word riêng** | [CaiDat-TienIchWord-202701.01-Setup.exe](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/CaiDat-TienIchWord-202701.01-Setup.exe) | COM Add-in C# (.NET 4.8) AnyCPU |
| **Add-in Excel riêng** | [CaiDat-TienIchExcel-202701.01-Setup.exe](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/CaiDat-TienIchExcel-202701.01-Setup.exe) | Excel-DNA `.xll` (tự chọn 64-bit / 32-bit), 15 hàm UDF |
| **Mã nguồn đầy đủ (.NET 4.8)** | [MaNguon-TienIchOffice-v202701.01.zip](https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/MaNguon-TienIchOffice-v202701.01.zip) | Solution `TienIchOffice.sln` gồm Core, Word, Excel, Updater, Setup & Tests |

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

---

## Tính năng nổi bật

- **Microsoft Word**: Đổi số thành chữ tiếng Việt/Anh (3 đơn vị); đổi kiểu chữ & làm sạch giữ nguyên định dạng từng ký tự; chuẩn hóa văn bản & nối dòng PDF có xem trước; đổi bảng mã **TCVN3 / VNI Windows → Unicode** (UniKey, giữ GPL-2.0); định dạng tài liệu hành chính; tạo & xem trước VietQR, Code 128/39, EAN-13, QR tiếng Việt; dịch vùng chọn (MyMemory / Google web / Tự động); hoàn tác `Ctrl+Z`.
- **Microsoft Excel**:
  - **15 hàm công thức UDF gốc** có IntelliSense: `=DocSo`, `=DocSoEN`, `=DiaChiMoi`, `=DiaChiMoiTrangThai`, `=DiaChiMoiGoiY`, `=Dich`, `=DichTrangThai`, `=KiemTraCCCD`, `=CCCD_GioiTinh`, `=CCCD_NamSinh`, `=CCCD_TinhThanh`, `=BoDau`, `=LamSachText`, `=TachHoDem`, `=TachTen`.
  - Bảng tỷ giá Vietcombank có ô tìm nhanh & sao chép 1 chạm; tra cứu MST (Thongtincongty.vn → dự phòng MaSoThue); đổi địa chỉ hành chính cũ–mới ngoại tuyến (dữ liệu 2026.10.8 + lịch sử 2024–2025); phân tích CCCD; tạo VietQR & mã vạch/QR; đối chiếu hai bảng (báo cáo chi tiết hoặc tô màu trực tiếp); xuất PDF & in vùng chọn; hoàn tác 20 bước.
- **Cập nhật tự động & bộ cài thông minh**: Kiểm tra nền nhẹ mỗi 24 giờ (báo nhãn `Có bản mới!` trên Ribbon), xem ghi chú phát hành, tải có tốc độ & xác thực SHA-256; bộ cài tự nhận diện Office 32/64-bit và tự thay thế `.xlam` cũ của `v202611.05` sang `.xll`.

## Cài đặt nhanh

1. Tải bộ cài từ bảng trên (khuyên dùng **Bộ cài tổng hợp**).
2. Lưu tài liệu/sổ tính và đóng hẳn Word/Excel.
3. Chạy tệp `.exe`, bấm **Cài đặt / Cập nhật** rồi mở lại Office để dùng tab **Tiện ích Word** / **Tiện ích Excel**.

Xem hướng dẫn chi tiết từng tính năng tại **[docs/HUONG-DAN.md](docs/HUONG-DAN.md)**.

## Yêu cầu hệ thống & Quyền riêng tư

- Microsoft Word / Excel bản Desktop trên Windows (32-bit hoặc 64-bit), .NET Framework 4.8 (có sẵn trên Windows 10/11). Không hỗ trợ Office Web, macOS, WPS hoặc ONLYOFFICE.
- Các thao tác văn bản, đổi bảng mã, đọc số, CCCD, địa chỉ cũ–mới và đối chiếu bảng chạy **100% ngoại tuyến**. Chỉ các tính năng VietQR, tạo ảnh mã, dịch ngôn ngữ, tra MST, xem tỷ giá và kiểm tra cập nhật mới cần Internet.

## Mã nguồn, giấy phép & hỗ trợ

- Mã nguồn C# nằm trong thư mục [`TienIchOffice/`](TienIchOffice) và tệp `MaNguon-TienIchOffice-v202701.01.zip`. Build & kiểm thử toàn bộ bằng 1 lệnh: `powershell -File TienIchOffice\scripts\build.ps1`.
- Phần chuyển bảng mã UniKey giữ nguyên giấy phép **GPL-2.0-or-later** (`TienIchOffice/LICENSE-GPL-2.0.txt`).
- Báo lỗi hoặc góp ý tại [GitHub Issues](https://github.com/phuonglam505/TienichWordvaExcell/issues) hoặc email `hophuonglam@outlook.com`.
