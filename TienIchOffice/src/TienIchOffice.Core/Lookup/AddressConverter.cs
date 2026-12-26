using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using TienIchOffice.Core.Text;

namespace TienIchOffice.Core.Lookup
{
    public sealed class AddressResolution
    {
        public bool Success { get; set; }
        public string NewAddress { get; set; } = "";
        public string Status { get; set; } = "";
        public string Candidates { get; set; } = "";
        public string Legal { get; set; } = "";
    }

    public sealed class AddressRow
    {
        public string OldCode;
        public string OldWard;
        public string OldDistrict;
        public string OldProvince;
        public string NewWard;
        public string NewProvince;
        public string MatchType;
        public string NewCode;
        public string Legal;
        public string SourceTag;
    }

    public static class AddressConverter
    {
        static readonly object Sync = new object();
        static AddressRow[] _rows;
        static Dictionary<string, List<int>> _index;

        static readonly string[] Prefixes =
        {
            "thanh pho ", "thi xa ", "thi tran ", "dac khu ",
            "phuong ", "huyen ", "quan ", "tinh ", "xa ",
            "tp ", "tx ", "tt ", "p ", "q ", "h ", "t ", "x "
        };

        public static string NormalizePart(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return "";
            string s = VietnameseTextTools.StripAccents(value).ToLowerInvariant();
            s = s.Replace('\u00a0', ' ').Replace('.', ' ');
            s = Regex.Replace(s, @"\s+", " ").Trim();
            foreach (string prefix in Prefixes)
            {
                if (s.StartsWith(prefix, StringComparison.Ordinal))
                {
                    s = s.Substring(prefix.Length).Trim();
                    break;
                }
            }
            if (s == "hcm" || s == "tphcm" || s == "ho chi minh city") s = "ho chi minh";
            if (s == "thua thien hue") s = "hue";
            s = s.Replace("nt moc chau", "nong truong moc chau");
            return s;
        }

        static void EnsureLoaded()
        {
            if (_index != null) return;
            lock (Sync)
            {
                if (_index != null) return;
                string json;
                using (var raw = CoreResources.Open("TienIchOffice.Core.Data.embedded-rows.json.gz"))
                using (var gz = new GZipStream(raw, CompressionMode.Decompress))
                using (var reader = new StreamReader(gz, Encoding.UTF8))
                {
                    json = reader.ReadToEnd();
                }

                var serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
                var parsed = serializer.Deserialize<string[][]>(json);
                var rows = new AddressRow[parsed.Length];
                var index = new Dictionary<string, List<int>>(parsed.Length * 3, StringComparer.Ordinal);

                for (int i = 0; i < parsed.Length; i++)
                {
                    string[] item = parsed[i];
                    var row = new AddressRow
                    {
                        OldCode = item.Length > 0 ? (item[0] ?? "") : "",
                        OldWard = item.Length > 1 ? (item[1] ?? "") : "",
                        OldDistrict = item.Length > 2 ? (item[2] ?? "") : "",
                        OldProvince = item.Length > 3 ? (item[3] ?? "") : "",
                        NewWard = item.Length > 4 ? (item[4] ?? "") : "",
                        NewProvince = item.Length > 5 ? (item[5] ?? "") : "",
                        MatchType = item.Length > 6 ? (item[6] ?? "") : "",
                        NewCode = item.Length > 7 ? (item[7] ?? "") : "",
                        Legal = item.Length > 8 ? (item[8] ?? "") : "",
                        SourceTag = item.Length > 9 ? (item[9] ?? "") : ""
                    };
                    rows[i] = row;

                    string w = NormalizePart(row.OldWard);
                    string d = NormalizePart(row.OldDistrict);
                    string p = NormalizePart(row.OldProvince);
                    AddIndex(index, "F|" + p + "|" + d + "|" + w, i);
                    AddIndex(index, "S|" + p + "|" + w, i);
                    AddIndex(index, "C|" + row.OldCode, i);
                }

                _rows = rows;
                _index = index;
            }
        }

        static void AddIndex(Dictionary<string, List<int>> index, string key, int rowIndex)
        {
            List<int> list;
            if (!index.TryGetValue(key, out list))
            {
                list = new List<int>(2);
                index[key] = list;
            }
            list.Add(rowIndex);
        }

        public static int RowCount
        {
            get { EnsureLoaded(); return _rows.Length; }
        }

        public static AddressResolution Resolve(string input)
        {
            var res = new AddressResolution();
            if (string.IsNullOrWhiteSpace(input)) return res;

            try
            {
                EnsureLoaded();
                string trimmed = input.Trim();
                List<int> matches = null;
                string[] parts = null;
                int start = 0;

                if (trimmed.Length == 5 && VietnameseTextTools.IsDigitsOnly(trimmed))
                {
                    _index.TryGetValue("C|" + trimmed, out matches);
                    if (matches == null)
                    {
                        res.Status = MissingMessage;
                        return res;
                    }
                }
                else
                {
                    parts = input.Split(',');
                    int n = parts.Length - 1;
                    while (n >= 0 && string.IsNullOrWhiteSpace(parts[n])) n--;
                    if (n < 1) { res.Status = MissingMessage; return res; }

                    string last = NormalizePart(parts[n]);
                    if (last == "viet nam" || last == "vietnam") n--;
                    if (n < 1) { res.Status = MissingMessage; return res; }

                    string p = NormalizePart(parts[n]);
                    if (n >= 2)
                    {
                        string d = NormalizePart(parts[n - 1]);
                        string w = NormalizePart(parts[n - 2]);
                        if (_index.TryGetValue("F|" + p + "|" + d + "|" + w, out matches))
                            start = n - 2;
                    }
                    if (matches == null)
                    {
                        string w = NormalizePart(parts[n - 1]);
                        if (_index.TryGetValue("S|" + p + "|" + w, out matches))
                            start = n - 1;
                    }
                    if (matches == null) { res.Status = MissingMessage; return res; }
                }

                var oldCodes = new HashSet<string>(StringComparer.Ordinal);
                var newCodes = new HashSet<string>(StringComparer.Ordinal);
                var candidateList = new List<string>();
                var legalList = new List<string>();
                bool allFull = true;
                bool hasUnknown = false;
                bool historical = false;

                foreach (int idx in matches)
                {
                    var row = _rows[idx];
                    oldCodes.Add(row.OldCode);
                    if (!string.IsNullOrEmpty(row.NewCode) && newCodes.Add(row.NewCode))
                        candidateList.Add(row.NewWard + ", " + row.NewProvince);

                    string mt = row.MatchType.ToLowerInvariant();
                    if (mt != "full") allFull = false;
                    if (mt == "unknown") hasUnknown = true;
                    if (row.SourceTag.StartsWith("NSO", StringComparison.Ordinal)) historical = true;

                    if (!string.IsNullOrEmpty(row.Legal) && !legalList.Contains(row.Legal))
                        legalList.Add(row.Legal);
                }

                res.Candidates = string.Join("\n", candidateList);
                res.Legal = string.Join(";", legalList);

                if (hasUnknown)
                {
                    res.Status = "Cần kiểm tra: chưa đủ căn cứ nối lịch sử 2024–2025; gợi ý (nếu có) chưa phải kết quả xác nhận";
                }
                else if (oldCodes.Count > 1)
                {
                    res.Status = "Cần kiểm tra: trùng tên hoặc khác thời kỳ; bổ sung quận/huyện, đối chiếu mã xã cũ và ngày hiệu lực";
                }
                else if (newCodes.Count != 1 || !allFull)
                {
                    res.Status = "Cần kiểm tra: xã/phường cũ bị chia hoặc sáp nhập một phần";
                }
                else
                {
                    var prefix = new StringBuilder();
                    if (parts != null)
                    {
                        for (int i = 0; i < start; i++)
                        {
                            if (!string.IsNullOrWhiteSpace(parts[i]))
                                prefix.Append(parts[i]).Append(',');
                        }
                    }
                    if (prefix.Length > 0) prefix.Append(' ');
                    res.NewAddress = prefix + res.Candidates;
                    res.Status = historical
                        ? "Đã đối chiếu qua lịch sử sáp nhập 2024–2025"
                        : "Đã đối chiếu: sáp nhập toàn bộ";
                    res.Success = true;
                }
            }
            catch (Exception ex)
            {
                res.Status = "Không xử lý được: " + ex.Message;
            }
            return res;
        }

        const string MissingMessage = "Chưa khớp: cần xã/phường, quận/huyện cũ, tỉnh/thành cũ, cách nhau bằng dấu phẩy; kiểm tra địa chỉ đã mới hoặc ngoài danh mục";
    }
}
