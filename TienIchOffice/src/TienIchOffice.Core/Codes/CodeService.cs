using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using TienIchOffice.Core.Text;

namespace TienIchOffice.Core.Codes
{
    public sealed class BankInfo
    {
        public string Name { get; set; } = "";
        public string Bin { get; set; } = "";
        public override string ToString() => Name + " (" + Bin + ")";
    }

    public static class CodeService
    {
        static List<BankInfo> _banks;

        public static IReadOnlyList<BankInfo> GetBanks()
        {
            if (_banks != null) return _banks;
            var list = new List<BankInfo>();
            string raw = CoreResources.ReadText("TienIchOffice.Core.Data.banks.tsv");
            foreach (string line in raw.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string[] parts = line.Split('\t');
                if (parts.Length >= 2)
                    list.Add(new BankInfo { Name = parts[0].Trim(), Bin = parts[1].Trim() });
            }
            _banks = list;
            return _banks;
        }

        public static bool IsValidEan13(string s)
        {
            if (!Regex.IsMatch(s ?? "", @"^[0-9]{12,13}$")) return false;
            int total = 0;
            for (int i = 0; i < 12; i++)
                total += (s[i] - '0') * (i % 2 == 0 ? 1 : 3);
            return s.Length == 12 || (s[12] - '0') == (10 - total % 10) % 10;
        }

        public static string BuildCodeUrl(string kind, string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                throw new ArgumentException("Nhập nội dung cần tạo mã.");

            string normalizedKind = (kind ?? "").Trim().ToLowerInvariant();
            if (normalizedKind == "qr")
            {
                if (Encoding.UTF8.GetByteCount(text) > 2000)
                    throw new ArgumentException("QR tối đa 2.000 byte UTF-8; hãy rút ngắn nội dung.");
                return "https://api.qrserver.com/v1/create-qr-code/?size=900x900&margin=24&format=png&charset-source=UTF-8&data=" + Uri.EscapeDataString(text);
            }

            if (normalizedKind == "ean13")
            {
                if (!IsValidEan13(text))
                    throw new ArgumentException("EAN-13 cần 12 chữ số hoặc 13 chữ số có số kiểm tra đúng.");
            }
            else if (normalizedKind == "code39")
            {
                text = text.ToUpperInvariant();
                if (!Regex.IsMatch(text, @"^[0-9A-Z\-. $/+%]+$"))
                    throw new ArgumentException("Code 39 chỉ nhận A-Z, số và ký hiệu - . khoảng trắng $ / + %.");
            }
            else if (normalizedKind == "code128")
            {
                if (text.Any(c => c < 32 || c > 126))
                    throw new ArgumentException("Code 128 chỉ nhận ASCII 32–126. Dùng QR cho tiếng Việt.");
            }
            else
            {
                throw new ArgumentException("Loại mã không hợp lệ: " + kind);
            }

            if (text.Length > 80)
                throw new ArgumentException("Mã vạch tối đa 80 ký tự; mã dài có thể không vừa trang. Dùng QR nếu cần.");

            return "https://bwipjs-api.metafloor.com/?bcid=" + normalizedKind
                 + "&text=" + Uri.EscapeDataString(text)
                 + "&scale=6&height=18&includetext&textsize=12&monochrome&backgroundcolor=FFFFFF&paddingwidth=12&paddingheight=6";
        }

        public static string BuildVietQrUrl(string bankBin, string account, string amount, string memo, string accountName = "")
        {
            bankBin = (bankBin ?? "").Trim();
            account = (account ?? "").Trim();
            amount = Regex.Replace((amount ?? "").Trim(), @"[\.,\s\u00a0]", "");
            memo = (memo ?? "").Trim();
            accountName = (accountName ?? "").Trim();

            if (!Regex.IsMatch(bankBin, @"^[0-9]{6}$"))
                throw new ArgumentException("Chọn ngân hàng hợp lệ.");
            if (!Regex.IsMatch(account, @"^[A-Za-z0-9]{1,19}$"))
                throw new ArgumentException("Số tài khoản cần 1–19 ký tự chữ hoặc số.");
            if (amount.Length > 0 && (!Regex.IsMatch(amount, @"^[0-9]{1,13}$") || decimal.Parse(amount, CultureInfo.InvariantCulture) <= 0))
                throw new ArgumentException("Số tiền là số nguyên VND dương, tối đa 13 chữ số; có thể nhập 50000 hoặc 50.000 hoặc để trống.");
            if (memo.Length > 50)
                throw new ArgumentException("Nội dung tối đa 50 ký tự.");
            if (accountName.Length > 60)
                throw new ArgumentException("Tên chủ tài khoản tối đa 60 ký tự.");

            string cleanMemo = VietnameseTextTools.StripAccents(memo);
            if (!Regex.IsMatch(cleanMemo, @"^[A-Za-z0-9 ]*$"))
                throw new ArgumentException("Nội dung chỉ dùng chữ, số và khoảng trắng; dấu tiếng Việt được tự động bỏ.");

            string cleanAccName = VietnameseTextTools.StripAccents(accountName);
            if (!Regex.IsMatch(cleanAccName, @"^[A-Za-z0-9 ]*$"))
                throw new ArgumentException("Tên chủ tài khoản chỉ dùng chữ, số và khoảng trắng.");

            string template = amount.Length == 0 && cleanAccName.Length == 0 ? "compact" : "compact2";
            string url = "https://img.vietqr.io/image/" + bankBin + "-" + account + "-" + template + ".png";
            var query = new List<string>();
            if (amount.Length > 0) query.Add("amount=" + amount);
            if (cleanMemo.Length > 0) query.Add("addInfo=" + Uri.EscapeDataString(cleanMemo));
            if (cleanAccName.Length > 0) query.Add("accountName=" + Uri.EscapeDataString(cleanAccName));
            return query.Count > 0 ? url + "?" + string.Join("&", query) : url;
        }

        public static byte[] DownloadImage(string url, out OfficeImage info)
        {
            byte[] bytes = HttpHelper.GetBytes(url, 15000);
            bool isVietQr = url.StartsWith("https://img.vietqr.io/image/", StringComparison.OrdinalIgnoreCase);
            info = OfficeImage.Read(bytes, isVietQr);
            return bytes;
        }
    }
}
