using System;
using System.Globalization;
using System.IO;
using System.Reflection;

[assembly: AssemblyTitle("Tien Ich Office Core")]
[assembly: AssemblyDescription("Thu vien loi dung chung cho Tien ich Word va Excel Viet Nam")]
[assembly: AssemblyCompany("Ho Phuong Lam")]
[assembly: AssemblyProduct("Tien Ich Office Viet Nam")]
[assembly: AssemblyVersion("4.0.0.0")]
[assembly: AssemblyFileVersion("4.0.0.0")]

namespace TienIchOffice.Core
{
    public enum OfficeHostKind
    {
        Word,
        Excel,
        Suite
    }

    public static class AppInfo
    {
        /// <summary>
        /// Release version in YYYYMM.DD format for full backward compatibility with v202611.05 clients.
        /// </summary>
        public const string Version = "202701.01";
        public const string DisplayVersion = "2027.01.01";
        public const string AssemblyVersionString = "4.0.0.0";
        public const string Author = "Hồ Phương Lâm";
        public const string Email = "hophuonglam@outlook.com";
        public const string ReleasePageUrl = "https://github.com/phuonglam505/TienichWordvaExcell/releases/tag/addin";
        public const string ReleaseDownloadBase = "https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/";
        public const string IssuesUrl = "https://github.com/phuonglam505/TienichWordvaExcell/issues";

        public static string ProductTitle(OfficeHostKind host)
        {
            switch (host)
            {
                case OfficeHostKind.Word: return "Tiện ích Word Việt Nam";
                case OfficeHostKind.Excel: return "Tiện ích Excel Việt Nam";
                default: return "Tiện ích Word & Excel Việt Nam";
            }
        }

        public static string ProductKey(OfficeHostKind host)
        {
            return host == OfficeHostKind.Excel ? "excel" : "word";
        }

        public static string FormatDisplayVersion(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return DisplayVersion;
            string trimmed = raw.Trim();
            string[] parts = trimmed.Split('.');
            if (parts.Length >= 2 && parts[0].Length == 6 && IsAllDigits(parts[0]))
                return parts[0].Substring(0, 4) + "." + parts[0].Substring(4, 2) + "." + parts[1];
            if (trimmed.EndsWith(".0", StringComparison.Ordinal) && parts.Length == 4)
                return trimmed.Substring(0, trimmed.Length - 2);
            return trimmed;
        }

        public static int CompareVersions(string left, string right)
        {
            long[] a = ParseVersionParts(left);
            long[] b = ParseVersionParts(right);
            for (int i = 0; i < 4; i++)
            {
                if (a[i] > b[i]) return 1;
                if (a[i] < b[i]) return -1;
            }
            return 0;
        }

        public static long[] ParseVersionParts(string value)
        {
            string[] p = (value ?? "").Trim().TrimStart('v', 'V').Split('.');
            if (p.Length < 2 || p.Length > 4)
                throw new FormatException("Định dạng phiên bản không hợp lệ: " + value);
            var r = new long[4];
            if (p[0].Length == 6 && IsAllDigits(p[0]))
            {
                r[0] = long.Parse(p[0].Substring(0, 4), CultureInfo.InvariantCulture);
                r[1] = long.Parse(p[0].Substring(4, 2), CultureInfo.InvariantCulture);
                r[2] = long.Parse(p[1], CultureInfo.InvariantCulture);
                if (p.Length > 2) r[3] = long.Parse(p[2], CultureInfo.InvariantCulture);
            }
            else
            {
                for (int i = 0; i < p.Length; i++)
                    r[i] = long.Parse(p[i], CultureInfo.InvariantCulture);
            }
            return r;
        }

        static bool IsAllDigits(string value)
        {
            if (string.IsNullOrEmpty(value)) return false;
            foreach (char c in value)
                if (c < '0' || c > '9') return false;
            return true;
        }
    }

    public static class CoreResources
    {
        public static Stream Open(string logicalName)
        {
            Stream stream = typeof(CoreResources).Assembly.GetManifestResourceStream(logicalName);
            if (stream == null)
                throw new FileNotFoundException("Không tìm thấy tài nguyên nhúng: " + logicalName);
            return stream;
        }

        public static string ReadText(string logicalName)
        {
            using (var stream = Open(logicalName))
            using (var reader = new StreamReader(stream))
                return reader.ReadToEnd();
        }
    }
}
