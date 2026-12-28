using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace TienIchOffice.Core.Lookup
{
    public sealed class CurrencyRateRow
    {
        public string Code { get; set; } = "";
        public string Name { get; set; } = "";
        public string BuyCash { get; set; } = "-";
        public string BuyTransfer { get; set; } = "-";
        public string Sell { get; set; } = "-";
    }

    public sealed class CurrencyRateTable
    {
        public DateTime PublishedAt { get; set; }
        public DateTime RetrievedAt { get; set; }
        public List<CurrencyRateRow> Rows { get; } = new List<CurrencyRateRow>();
    }

    public static class CurrencyService
    {
        public const string BankUrl = "https://www.vietcombank.com.vn/KHCN/Cong-cu-tien-ich/Ty-gia";
        public const string XmlUrl = "https://portal.vietcombank.com.vn/Usercontrols/TVPortal.TyGia/pXML.aspx";

        static readonly object Sync = new object();
        static CurrencyRateTable _cached;
        static DateTime _lastAttemptUtc = DateTime.MinValue;

        public static CurrencyRateTable GetRates(bool forceRefresh = false)
        {
            lock (Sync)
            {
                if (!forceRefresh && _lastAttemptUtc != DateTime.MinValue && (DateTime.UtcNow - _lastAttemptUtc).TotalSeconds < 300)
                {
                    if (_cached != null) return _cached;
                    throw new InvalidOperationException("Lần lấy tỷ giá trước thất bại. Hãy thử lại sau 5 phút.");
                }
                if (forceRefresh && _lastAttemptUtc != DateTime.MinValue && (DateTime.UtcNow - _lastAttemptUtc).TotalSeconds < 300 && _cached != null)
                {
                    // Respect Vietcombank 5-minute cache policy as in v202611.05
                    return _cached;
                }
            }

            byte[] bytes;
            try
            {
                bytes = Codes.HttpHelper.GetBytes(XmlUrl, 15000);
            }
            catch
            {
                lock (Sync) { _lastAttemptUtc = DateTime.UtcNow; _cached = null; }
                throw;
            }

            var table = ParseBankXml(Encoding.UTF8.GetString(bytes));
            lock (Sync)
            {
                _lastAttemptUtc = DateTime.UtcNow;
                _cached = table;
            }
            return table;
        }

        public static double? GetRateValue(string currencyCode, string rateType = "sell")
        {
            var table = GetRates(forceRefresh: false);
            return GetRateValueFromTable(table, currencyCode, rateType);
        }

        public static double? GetRateValueFromTable(CurrencyRateTable table, string currencyCode, string rateType = "sell")
        {
            if (table == null) return null;
            string code = (currencyCode ?? "").Trim().ToUpperInvariant();
            if (string.IsNullOrEmpty(code)) return null;

            string mode = Text.VietnameseTextTools.StripAccents(rateType ?? "")
                .Trim().ToLowerInvariant().Replace(" ", "").Replace("_", "").Replace("-", "");

            var row = table.Rows.FirstOrDefault(r => string.Equals(r.Code, code, StringComparison.OrdinalIgnoreCase));
            if (row == null) return null;

            string raw;
            if (string.IsNullOrEmpty(mode) || mode == "sell" || mode == "ban" || mode == "banra")
                raw = row.Sell;
            else if (mode == "buy" || mode == "cash" || mode == "mua" || mode == "muatm" || mode == "muatienmat")
                raw = row.BuyCash;
            else if (mode == "transfer" || mode == "ck" || mode == "muack" || mode == "muachuyenkhoan")
                raw = row.BuyTransfer;
            else
                throw new ArgumentException("Loại tỷ giá không hợp lệ. Dùng: sell (bán), buy (mua TM), transfer (mua CK).");

            if (string.IsNullOrEmpty(raw) || raw == "-") return null;
            return ValidateRateNumber(raw);
        }

        public static CurrencyRateTable ParseBankXml(string xml)
        {
            var doc = new XmlDocument { XmlResolver = null };
            using (var reader = XmlReader.Create(new StringReader(xml ?? ""), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
            {
                doc.Load(reader);
            }

            if (doc.DocumentElement == null || doc.DocumentElement.Name != "ExrateList")
                throw new InvalidDataException("Nguồn trả về không phải bảng tỷ giá Vietcombank.");

            var stampNode = doc.SelectSingleNode("/ExrateList/DateTime");
            if (stampNode == null)
                throw new InvalidDataException("Bảng tỷ giá thiếu thời điểm công bố.");

            var table = new CurrencyRateTable
            {
                PublishedAt = ParseBankTime(stampNode.InnerText),
                RetrievedAt = DateTime.Now
            };

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var nodes = doc.SelectNodes("/ExrateList/Exrate");
            if (nodes != null)
            {
                foreach (XmlElement el in nodes)
                {
                    string code = (el.GetAttribute("CurrencyCode") ?? "").Trim();
                    if (string.IsNullOrEmpty(code)) continue;
                    if (!seen.Add(code))
                        throw new InvalidDataException("Bảng tỷ giá có mã trùng: " + code);

                    string name = (el.GetAttribute("CurrencyName") ?? "").Trim();
                    if (string.IsNullOrEmpty(name)) name = code;

                    table.Rows.Add(new CurrencyRateRow
                    {
                        Code = code,
                        Name = name,
                        BuyCash = NormalizeRateDisplay(el.GetAttribute("Buy")),
                        BuyTransfer = NormalizeRateDisplay(el.GetAttribute("Transfer")),
                        Sell = NormalizeRateDisplay(el.GetAttribute("Sell"))
                    });
                }
            }

            if (!seen.Contains("USD"))
                throw new InvalidDataException("Bảng tỷ giá thiếu dữ liệu USD để xác minh nguồn.");

            return table;
        }

        static string NormalizeRateDisplay(string raw)
        {
            string s = (raw ?? "").Trim();
            if (string.IsNullOrEmpty(s) || s == "-") return "-";
            ValidateRateNumber(s);
            return s;
        }

        static double ValidateRateNumber(string text)
        {
            if (!Regex.IsMatch(text, @"^([0-9]+|[0-9]{1,3}(,[0-9]{3})+)(\.[0-9]+)?$"))
                throw new InvalidDataException("Tỷ giá nguồn không hợp lệ: " + text);
            double value = double.Parse(text.Replace(",", ""), CultureInfo.InvariantCulture);
            if (value <= 0 || value > 1e12)
                throw new InvalidDataException("Tỷ giá ngoài phạm vi cho phép.");
            return value;
        }

        static DateTime ParseBankTime(string text)
        {
            var m = Regex.Match((text ?? "").Trim(), @"^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4}) ([0-9]{1,2}):([0-9]{2}):([0-9]{2}) (AM|PM)$");
            if (!m.Success)
                throw new InvalidDataException("Định dạng thời gian tỷ giá đã thay đổi; chưa thể dùng dữ liệu.");

            int month = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
            int day = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
            int year = int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture);
            int hour = int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture);
            int minute = int.Parse(m.Groups[5].Value, CultureInfo.InvariantCulture);
            int second = int.Parse(m.Groups[6].Value, CultureInfo.InvariantCulture);
            string ampm = m.Groups[7].Value;

            if (hour < 1 || hour > 12 || minute > 59 || second > 59)
                throw new InvalidDataException("Thời gian nguồn không hợp lệ.");
            if (hour == 12) hour = 0;
            if (ampm == "PM") hour += 12;

            return new DateTime(year, month, day, hour, minute, second);
        }

        static string EscapeCell(string text)
        {
            string s = (text ?? "").Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
            if (s.Length > 0 && "=+@-".IndexOf(s[0]) >= 0) s = "'" + s;
            return s;
        }

        static string FormatRateForCopy(string display, string decimalSeparator)
        {
            if (string.IsNullOrEmpty(display) || display == "-") return "-";
            double value = ValidateRateNumber(display);
            return value.ToString("0.####", CultureInfo.InvariantCulture).Replace(".", decimalSeparator);
        }

        public static string BuildCopyTsv(CurrencyRateTable table, IEnumerable<string> selectedCodes = null, bool includeSource = true, string decimalSeparator = null)
        {
            string sep = string.IsNullOrEmpty(decimalSeparator)
                ? CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator
                : decimalSeparator;

            HashSet<string> filter = selectedCodes == null
                ? null
                : new HashSet<string>(selectedCodes, StringComparer.OrdinalIgnoreCase);

            var sb = new StringBuilder();
            if (includeSource)
            {
                sb.AppendLine("Nguồn\tVietcombank\t" + BankUrl);
                sb.AppendLine("Công bố\t" + table.PublishedAt.ToString("dd/MM/yyyy HH:mm:ss"));
                sb.AppendLine("Tải về\t" + table.RetrievedAt.ToString("dd/MM/yyyy HH:mm:ss"));
                sb.AppendLine("Đơn vị\tVND cho 1 đơn vị ngoại tệ; tỷ giá tham khảo");
                sb.AppendLine();
            }

            sb.AppendLine("Mã ngoại tệ\tTên ngoại tệ\tMua tiền mặt\tMua chuyển khoản\tBán");
            int count = 0;
            foreach (var row in table.Rows)
            {
                if (filter != null && filter.Count > 0 && !filter.Contains(row.Code)) continue;
                sb.Append(EscapeCell(row.Code)).Append('\t')
                  .Append(EscapeCell(row.Name)).Append('\t')
                  .Append(FormatRateForCopy(row.BuyCash, sep)).Append('\t')
                  .Append(FormatRateForCopy(row.BuyTransfer, sep)).Append('\t')
                  .AppendLine(FormatRateForCopy(row.Sell, sep));
                count++;
            }

            if (count == 0)
                throw new InvalidOperationException("Chưa chọn dòng tỷ giá để sao chép.");
            return sb.ToString();
        }
    }
}
