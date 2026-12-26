using System;
using ExcelDna.Integration;
using TienIchOffice.Core.Lookup;
using TienIchOffice.Core.Text;
using TienIchOffice.Core.Translation;

namespace TienIchExcel
{
    /// <summary>
    /// All 15 native XLL worksheet functions (UDFs) from v202611.05 with Excel-DNA IntelliSense.
    /// </summary>
    public static class ExcelFunctions
    {
        static bool IsBlank(object val) => val == null || val is ExcelEmpty || val is ExcelMissing;

        [ExcelFunction(Name = "DocSo", Category = "Tiện ích Excel", Description = "Đọc số nguyên thành chữ tiếng Việt (±999.999.999.999.999).")]
        public static object DocSo(
            [ExcelArgument(Name = "so", Description = "Ô chứa số nguyên cần đọc")] object targetNum,
            [ExcelArgument(Name = "donVi", Description = "Tùy chọn: \"number\", \"dong\", \"usd\" hoặc hậu tố tự nhập; bỏ trống để dùng cài đặt Ribbon")] object donVi)
        {
            if (targetNum is ExcelError) return targetNum;
            if (IsBlank(targetNum)) return "";

            if (!TryToExactInteger(targetNum, out long number, out bool outOfRange))
                return outOfRange ? (object)ExcelError.ExcelErrorNum : "";

            string unit = IsBlank(donVi) ? ExcelAddIn.Preferences.NumberUnit : Convert.ToString(donVi);
            return VietnameseNumberReader.ReadVietnamese(number, unit);
        }

        [ExcelFunction(Name = "DocSoEN", Category = "Tiện ích Excel", Description = "Đọc số nguyên thành chữ tiếng Anh (±999.999.999.999.999).")]
        public static object DocSoEN(
            [ExcelArgument(Name = "so", Description = "Ô chứa số nguyên cần đọc")] object targetNum,
            [ExcelArgument(Name = "donVi", Description = "Tùy chọn: \"number\", \"dong\", \"usd\" hoặc hậu tố tự nhập; bỏ trống để dùng cài đặt Ribbon")] object unitName)
        {
            if (targetNum is ExcelError) return targetNum;
            if (IsBlank(targetNum)) return "";

            if (!TryToExactInteger(targetNum, out long number, out bool outOfRange))
                return outOfRange ? (object)ExcelError.ExcelErrorNum : "";

            string unit = IsBlank(unitName) ? ExcelAddIn.Preferences.NumberUnit : Convert.ToString(unitName);
            return VietnameseNumberReader.ReadEnglish(number, unit);
        }

        [ExcelFunction(Name = "DiaChiMoi", Category = "Tiện ích Excel", Description = "Chuyển địa chỉ hành chính cũ sang địa chỉ mới (ngoại tuyến, dữ liệu 2026.10.8 + lịch sử 2024–2025).")]
        public static object DiaChiMoi(
            [ExcelArgument(Name = "diaChi", Description = "Địa chỉ cũ dạng 'xã/phường, quận/huyện, tỉnh/thành' hoặc mã xã 5 chữ số")] object value)
        {
            if (value is ExcelError) return value;
            if (IsBlank(value)) return "";
            return AddressConverter.Resolve(Convert.ToString(value)).NewAddress;
        }

        [ExcelFunction(Name = "DiaChiMoiTrangThai", Category = "Tiện ích Excel", Description = "Trả trạng thái đối chiếu hoặc lý do chưa tự động chuyển địa chỉ.")]
        public static string DiaChiMoiTrangThai(
            [ExcelArgument(Name = "diaChi", Description = "Địa chỉ cũ cần kiểm tra")] object value)
        {
            if (value is ExcelError) return "Ô nguồn có lỗi Excel";
            if (IsBlank(value)) return "";
            return AddressConverter.Resolve(Convert.ToString(value)).Status;
        }

        [ExcelFunction(Name = "DiaChiMoiGoiY", Category = "Tiện ích Excel", Description = "Trả các đơn vị hành chính mới có thể tương ứng khi địa chỉ bị chia tách hoặc trùng tên.")]
        public static string DiaChiMoiGoiY(
            [ExcelArgument(Name = "diaChi", Description = "Địa chỉ cũ cần xem gợi ý")] object value)
        {
            if (value is ExcelError || IsBlank(value)) return "";
            return AddressConverter.Resolve(Convert.ToString(value)).Candidates;
        }

        [ExcelFunction(Name = "Dich", Category = "Tiện ích Excel", Description = "Dịch văn bản trong ô theo cài đặt dịch hoặc cặp ngôn ngữ chỉ định (cần Internet).")]
        public static object Dich(
            [ExcelArgument(Name = "vanBan", Description = "Văn bản cần dịch")] object text,
            [ExcelArgument(Name = "nguon", Description = "Tùy chọn: mã ngôn ngữ nguồn (vd \"vi\", \"en\")")] object nguon,
            [ExcelArgument(Name = "dichDen", Description = "Tùy chọn: mã ngôn ngữ đích (vd \"en\", \"vi\")")] object dichDen)
        {
            if (text is ExcelError) return text;
            if (IsBlank(text)) return "";
            var prefs = ExcelAddIn.Preferences;
            string src = IsBlank(nguon) ? prefs.TranslateSource : Convert.ToString(nguon).Trim();
            string dst = IsBlank(dichDen) ? prefs.TranslateTarget : Convert.ToString(dichDen).Trim();
            var res = TranslationService.TranslateCachedForFormula(Convert.ToString(text), src, dst, prefs.TranslateProvider, prefs.TranslateEmail);
            return res.Success ? (object)res.TranslatedText : ExcelError.ExcelErrorValue;
        }

        [ExcelFunction(Name = "DichTrangThai", Category = "Tiện ích Excel", Description = "Xem trạng thái hoặc lý do lỗi của hàm =Dich(...).")]
        public static string DichTrangThai(
            [ExcelArgument(Name = "vanBan", Description = "Văn bản cần kiểm tra")] object text,
            [ExcelArgument(Name = "nguon", Description = "Tùy chọn: mã ngôn ngữ nguồn")] object nguon,
            [ExcelArgument(Name = "dichDen", Description = "Tùy chọn: mã ngôn ngữ đích")] object dichDen)
        {
            if (text is ExcelError) return "Ô nguồn có lỗi Excel";
            if (IsBlank(text)) return "";
            var prefs = ExcelAddIn.Preferences;
            string src = IsBlank(nguon) ? prefs.TranslateSource : Convert.ToString(nguon).Trim();
            string dst = IsBlank(dichDen) ? prefs.TranslateTarget : Convert.ToString(dichDen).Trim();
            var res = TranslationService.TranslateCachedForFormula(Convert.ToString(text), src, dst, prefs.TranslateProvider, prefs.TranslateEmail);
            return res.Success ? "OK" : res.Error;
        }

        [ExcelFunction(Name = "KiemTraCCCD", Category = "Tiện ích Excel", Description = "Kiểm tra cấu trúc hợp lệ của số CCCD 12 chữ số.")]
        public static bool KiemTraCCCD(
            [ExcelArgument(Name = "cccd", Description = "Chuỗi 12 chữ số CCCD")] object cccd)
        {
            if (cccd is ExcelError || IsBlank(cccd)) return false;
            return CccdParser.IsValid(Convert.ToString(cccd));
        }

        [ExcelFunction(Name = "CCCD_GioiTinh", Category = "Tiện ích Excel", Description = "Lấy giới tính (Nam/Nữ) từ số CCCD 12 chữ số.")]
        public static string CCCD_GioiTinh(
            [ExcelArgument(Name = "cccd", Description = "Chuỗi 12 chữ số CCCD")] object cccd)
        {
            if (cccd is ExcelError || IsBlank(cccd)) return "";
            return CccdParser.GetGender(Convert.ToString(cccd));
        }

        [ExcelFunction(Name = "CCCD_NamSinh", Category = "Tiện ích Excel", Description = "Lấy năm sinh từ số CCCD 12 chữ số.")]
        public static object CCCD_NamSinh(
            [ExcelArgument(Name = "cccd", Description = "Chuỗi 12 chữ số CCCD")] object cccd)
        {
            if (cccd is ExcelError || IsBlank(cccd)) return "";
            int? year = CccdParser.GetBirthYear(Convert.ToString(cccd));
            return year.HasValue ? (object)year.Value : "";
        }

        [ExcelFunction(Name = "CCCD_TinhThanh", Category = "Tiện ích Excel", Description = "Lấy tên tỉnh/thành theo mã đầu 3 chữ số của CCCD.")]
        public static string CCCD_TinhThanh(
            [ExcelArgument(Name = "cccd", Description = "Chuỗi 12 chữ số CCCD")] object cccd,
            [ExcelArgument(Name = "layTenCu", Description = "TRUE để lấy tên cũ (vd Hà Tây, Thừa Thiên Huế)")] object layTenCu)
        {
            if (cccd is ExcelError || IsBlank(cccd)) return "";
            bool legacy = !IsBlank(layTenCu) && Convert.ToBoolean(layTenCu);
            return CccdParser.GetProvince(Convert.ToString(cccd), legacy);
        }

        [ExcelFunction(Name = "BoDau", Category = "Tiện ích Excel", Description = "Xóa toàn bộ dấu tiếng Việt trong chuỗi Unicode.")]
        public static string BoDau(
            [ExcelArgument(Name = "vanBan", Description = "Chuỗi tiếng Việt có dấu")] object txt)
        {
            if (txt is ExcelError || IsBlank(txt)) return "";
            return VietnameseTextTools.StripAccents(Convert.ToString(txt));
        }

        [ExcelFunction(Name = "LamSachText", Category = "Tiện ích Excel", Description = "Xóa khoảng trắng thừa, tab, xuống dòng và ký tự ẩn.")]
        public static string LamSachText(
            [ExcelArgument(Name = "vanBan", Description = "Chuỗi văn bản cần làm sạch")] object txt)
        {
            if (txt is ExcelError || IsBlank(txt)) return "";
            return VietnameseTextTools.CleanText(Convert.ToString(txt));
        }

        [ExcelFunction(Name = "TachHoDem", Category = "Tiện ích Excel", Description = "Tách phần Họ và tên đệm từ họ tên đầy đủ.")]
        public static string TachHoDem(
            [ExcelArgument(Name = "hoTen", Description = "Họ và tên đầy đủ")] object fullName)
        {
            if (fullName is ExcelError || IsBlank(fullName)) return "";
            return VietnameseTextTools.SplitSurnameAndMiddle(Convert.ToString(fullName));
        }

        [ExcelFunction(Name = "TachTen", Category = "Tiện ích Excel", Description = "Tách phần Tên từ họ tên đầy đủ.")]
        public static string TachTen(
            [ExcelArgument(Name = "hoTen", Description = "Họ và tên đầy đủ")] object fullName)
        {
            if (fullName is ExcelError || IsBlank(fullName)) return "";
            return VietnameseTextTools.SplitGivenName(Convert.ToString(fullName));
        }

        static bool TryToExactInteger(object raw, out long value, out bool outOfRange)
        {
            value = 0;
            outOfRange = false;
            if (raw is double d)
            {
                if (double.IsNaN(d) || double.IsInfinity(d) || Math.Abs(d) >= 1e15 || d != Math.Truncate(d))
                {
                    outOfRange = true;
                    return false;
                }
                value = (long)d;
                return true;
            }
            string s = Convert.ToString(raw);
            if (string.IsNullOrWhiteSpace(s)) return false;
            try
            {
                value = VietnameseNumberReader.ParseInteger(s);
                return true;
            }
            catch
            {
                if (double.TryParse(s, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, out double parsed))
                {
                    if (Math.Abs(parsed) >= 1e15 || parsed != Math.Truncate(parsed))
                    {
                        outOfRange = true;
                        return false;
                    }
                    value = (long)parsed;
                    return true;
                }
                return false;
            }
        }
    }
}
