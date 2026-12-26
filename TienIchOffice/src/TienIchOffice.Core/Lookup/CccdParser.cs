using System;
using System.Collections.Generic;
using TienIchOffice.Core.Text;

namespace TienIchOffice.Core.Lookup
{
    public sealed class CccdInfo
    {
        public bool IsValid { get; set; }
        public string Gender { get; set; } = "";
        public int? BirthYear { get; set; }
        public string Province { get; set; } = "";
        public string LegacyProvince { get; set; } = "";
    }

    public static class CccdParser
    {
        static readonly Dictionary<string, string> Provinces = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["001"] = "Hà Nội",
            ["002"] = "Hà Giang",
            ["004"] = "Cao Bằng",
            ["006"] = "Bắc Kạn",
            ["008"] = "Tuyên Quang",
            ["010"] = "Lào Cai",
            ["011"] = "Điện Biên",
            ["012"] = "Lai Châu",
            ["014"] = "Sơn La",
            ["015"] = "Yên Bái",
            ["017"] = "Hòa Bình",
            ["019"] = "Thái Nguyên",
            ["020"] = "Lạng Sơn",
            ["022"] = "Quảng Ninh",
            ["024"] = "Bắc Giang",
            ["025"] = "Phú Thọ",
            ["026"] = "Vĩnh Phúc",
            ["027"] = "Bắc Ninh",
            ["030"] = "Hải Dương",
            ["031"] = "Hải Phòng",
            ["033"] = "Hà Nội",
            ["034"] = "Thái Bình",
            ["035"] = "Hà Nam",
            ["036"] = "Nam Định",
            ["037"] = "Ninh Bình",
            ["038"] = "Thanh Hóa",
            ["040"] = "Nghệ An",
            ["042"] = "Hà Tĩnh",
            ["044"] = "Quảng Bình",
            ["045"] = "Quảng Trị",
            ["046"] = "Huế",
            ["048"] = "Đà Nẵng",
            ["049"] = "Quảng Nam",
            ["051"] = "Quảng Ngãi",
            ["052"] = "Bình Định",
            ["054"] = "Phú Yên",
            ["056"] = "Khánh Hòa",
            ["058"] = "Ninh Thuận",
            ["060"] = "Bình Thuận",
            ["062"] = "Kon Tum",
            ["064"] = "Gia Lai",
            ["066"] = "Đắk Lắk",
            ["067"] = "Đắk Nông",
            ["068"] = "Lâm Đồng",
            ["070"] = "Bình Phước",
            ["072"] = "Tây Ninh",
            ["074"] = "Bình Dương",
            ["075"] = "Đồng Nai",
            ["077"] = "Bà Rịa – Vũng Tàu",
            ["079"] = "TP. Hồ Chí Minh",
            ["080"] = "Long An",
            ["082"] = "Tiền Giang",
            ["083"] = "Bến Tre",
            ["084"] = "Trà Vinh",
            ["086"] = "Vĩnh Long",
            ["087"] = "Đồng Tháp",
            ["089"] = "An Giang",
            ["091"] = "Kiên Giang",
            ["092"] = "Cần Thơ",
            ["093"] = "Hậu Giang",
            ["094"] = "Sóc Trăng",
            ["095"] = "Bạc Liêu",
            ["096"] = "Cà Mau"
        };

        static readonly Dictionary<string, string> LegacyNames = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["033"] = "Hà Tây (cũ)",
            ["046"] = "Thừa Thiên Huế",
            ["077"] = "Bà Rịa - Vũng Tàu",
            ["079"] = "Gia Định / Sài Gòn",
            ["092"] = "Cần Thơ (tỉnh cũ)"
        };

        public static string Normalize(string input)
        {
            return (input ?? "").Trim();
        }

        public static bool IsValid(string input)
        {
            string s = Normalize(input);
            if (s.Length != 12 || !VietnameseTextTools.IsDigitsOnly(s)) return false;
            return Provinces.ContainsKey(s.Substring(0, 3));
        }

        public static string GetGender(string input)
        {
            string s = Normalize(input);
            if (!IsValid(s)) return "";
            int digit = s[3] - '0';
            return (digit % 2 == 0) ? "Nam" : "Nữ";
        }

        public static int? GetBirthYear(string input)
        {
            string s = Normalize(input);
            if (!IsValid(s)) return null;
            int centuryDigit = s[3] - '0';
            int century = 1900 + (centuryDigit / 2) * 100;
            int yy = int.Parse(s.Substring(4, 2));
            return century + yy;
        }

        public static string GetProvince(string input, bool useLegacyName = false)
        {
            string s = Normalize(input);
            if (!IsValid(s)) return "";
            string code = s.Substring(0, 3);
            if (useLegacyName && LegacyNames.TryGetValue(code, out string legacy)) return legacy;
            return Provinces.TryGetValue(code, out string name) ? name : "";
        }

        public static CccdInfo Parse(string input)
        {
            if (!IsValid(input)) return new CccdInfo { IsValid = false };
            return new CccdInfo
            {
                IsValid = true,
                Gender = GetGender(input),
                BirthYear = GetBirthYear(input),
                Province = GetProvince(input, false),
                LegacyProvince = GetProvince(input, true)
            };
        }
    }
}
