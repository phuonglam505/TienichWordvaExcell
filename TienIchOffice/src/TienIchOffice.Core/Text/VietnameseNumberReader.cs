using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace TienIchOffice.Core.Text
{
    public static class VietnameseNumberReader
    {
        public const long MaxAbsValue = 999999999999999L;

        static readonly string[] ViDigits = { "không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín" };
        static readonly string[] EnOnes =
        {
            "", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine",
            "ten", "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"
        };
        static readonly string[] EnTens = { "", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety" };

        public static string UnitSuffix(string unitMode, bool english)
        {
            string mode = (unitMode ?? "dong").Trim().ToLowerInvariant();
            if (mode == "number" || mode == "none" || mode == "") return "";
            if (mode == "dong" || mode == "vnd") return english ? " dong." : " đồng.";
            if (mode == "usd") return english ? " US dollars." : " đô la Mỹ.";
            // Custom suffix passed directly by Excel formula =DocSo(A1, " đồng chẵn")
            return unitMode;
        }

        public static long ParseInteger(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                throw new ArgumentException("Không có số để đọc.");
            string s = input.Trim().Replace('\u00a0', ' ').Replace('\u202f', ' ');
            if (!Regex.IsMatch(s, @"^[+-]?(?:[0-9]+|[0-9]{1,3}(?:[., ][0-9]{3})+)$"))
                throw new ArgumentException("Chỉ đọc số nguyên. Có thể dùng dấu chấm, phẩy hoặc khoảng trắng để ngăn nhóm ba chữ số; không nhận số thập phân.");
            s = s.Replace(".", "").Replace(",", "").Replace(" ", "");
            long n;
            if (!long.TryParse(s, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out n) || Math.Abs(n) > MaxAbsValue)
                throw new ArgumentException("Số nguyên phải nằm trong khoảng ±999.999.999.999.999.");
            return n;
        }

        public static string ReadVietnamese(long n, string unitModeOrCustom = "dong")
        {
            return Read(n, english: false, unitModeOrCustom: unitModeOrCustom);
        }

        public static string ReadEnglish(long n, string unitModeOrCustom = "dong")
        {
            return Read(n, english: true, unitModeOrCustom: unitModeOrCustom);
        }

        public static string Read(long n, bool english, string unitModeOrCustom)
        {
            if (n < -MaxAbsValue || n > MaxAbsValue)
                throw new ArgumentOutOfRangeException(nameof(n), "Số nguyên phải nằm trong khoảng ±999.999.999.999.999.");

            bool negative = n < 0;
            long value = Math.Abs(n);
            string text;

            if (value == 0)
            {
                text = english ? "zero" : "không";
            }
            else
            {
                var groups = new int[5];
                for (int i = 0; i < 5; i++)
                {
                    groups[i] = (int)(value % 1000);
                    value /= 1000;
                }
                string[] scales = english
                    ? new[] { "", "thousand", "million", "billion", "trillion" }
                    : new[] { "", "nghìn", "triệu", "tỷ", "nghìn tỷ" };

                var sb = new StringBuilder();
                bool first = true;
                for (int i = 4; i >= 0; i--)
                {
                    if (groups[i] > 0)
                    {
                        sb.Append(english ? ReadThreeEn(groups[i]) : ReadThreeVi(groups[i], first));
                        if (!string.IsNullOrEmpty(scales[i]))
                        {
                            sb.Append(' ');
                            sb.Append(scales[i]);
                        }
                        sb.Append(' ');
                        first = false;
                    }
                }
                text = Regex.Replace(sb.ToString(), @"\s+", " ").Trim();
            }

            if (negative)
                text = (english ? "negative " : "âm ") + text;

            text = char.ToUpperInvariant(text[0]) + text.Substring(1);
            string suffix = UnitSuffix(unitModeOrCustom, english);
            return text + suffix;
        }

        static string ReadThreeVi(int n, bool isFirstGroup)
        {
            int h = n / 100;
            int t = (n % 100) / 10;
            int u = n % 10;
            var sb = new StringBuilder();

            if (h > 0 || !isFirstGroup)
                sb.Append(ViDigits[h]).Append(" trăm ");

            if (t > 1)
            {
                sb.Append(ViDigits[t]).Append(" mươi ");
                if (u == 1) sb.Append("mốt");
                else if (u == 5) sb.Append("lăm");
                else if (u > 0) sb.Append(ViDigits[u]);
            }
            else if (t == 1)
            {
                sb.Append("mười ");
                if (u == 5) sb.Append("lăm");
                else if (u > 0) sb.Append(ViDigits[u]);
            }
            else if (u > 0)
            {
                if (h > 0 || !isFirstGroup) sb.Append("lẻ ");
                sb.Append(ViDigits[u]);
            }

            return sb.ToString().Trim();
        }

        static string ReadThreeEn(int n)
        {
            var sb = new StringBuilder();
            if (n >= 100)
                sb.Append(EnOnes[n / 100]).Append(" hundred ");
            int rem = n % 100;
            if (rem >= 20)
            {
                sb.Append(EnTens[rem / 10]);
                if (rem % 10 > 0) sb.Append(' ').Append(EnOnes[rem % 10]);
            }
            else if (rem > 0)
            {
                sb.Append(EnOnes[rem]);
            }
            return sb.ToString().Trim();
        }
    }
}
