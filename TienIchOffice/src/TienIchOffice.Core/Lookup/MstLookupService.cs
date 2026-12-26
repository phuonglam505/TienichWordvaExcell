using System;
using System.Collections.Generic;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using TienIchOffice.Core.Text;

namespace TienIchOffice.Core.Lookup
{
    public sealed class MstLookupResult
    {
        public bool Success { get; set; }
        public string Mst { get; set; } = "";
        public string Company { get; set; } = "";
        public string Address { get; set; } = "";
        public string Source { get; set; } = "";
        public string Reason { get; set; } = "";
    }

    public static class MstLookupService
    {
        public static string NormalizeMst(string value)
        {
            string s = (value ?? "").Trim();
            if (s.Length == 10 && VietnameseTextTools.IsDigitsOnly(s)) return s;
            if (s.Length == 13 && VietnameseTextTools.IsDigitsOnly(s)) return s.Substring(0, 10) + "-" + s.Substring(10, 3);
            if (s.Length == 14 && s[10] == '-' && VietnameseTextTools.IsDigitsOnly(s.Substring(0, 10) + s.Substring(11, 3))) return s;
            return "";
        }

        public static string BuildCompanySlug(string company)
        {
            string s = VietnameseTextTools.StripAccents(company ?? "").ToLowerInvariant();
            s = s.Replace("&", " ");
            s = Regex.Replace(s, @"[^a-z0-9]+", "-");
            return s.Trim('-');
        }

        static string PlainHtml(string html)
        {
            if (string.IsNullOrEmpty(html)) return "";
            string cleaned = Regex.Replace(html, @"<(script|style)\b[^>]*>[\s\S]*?</\1\s*>", "", RegexOptions.IgnoreCase);
            cleaned = Regex.Replace(cleaned, @"<[^>]*>", " ");
            cleaned = WebUtility.HtmlDecode(cleaned);
            return VietnameseTextTools.CleanText(cleaned);
        }

        public static MstLookupResult ParseThongTinCongTyHtml(string html, string mst)
        {
            var result = new MstLookupResult { Mst = NormalizeMst(mst) };
            if (string.IsNullOrEmpty(result.Mst))
            {
                result.Reason = "MST không đúng định dạng.";
                return result;
            }

            var tables = Regex.Matches(html ?? "", @"<table\b[^>]*\bclass\s*=\s*[""'][^""']*\bmobile-flex\b[^""']*[""'][^>]*>([\s\S]*?)</table\s*>", RegexOptions.IgnoreCase);
            if (tables.Count != 1)
            {
                result.Reason = "Không đọc được bảng thông tin doanh nghiệp (trang bị chặn hoặc đã đổi cấu trúc).";
                return result;
            }

            string table = tables[0].Groups[1].Value;
            int codeCount = 0, nameCount = 0, addressCount = 0;
            string found = "", company = "", address = "";

            foreach (Match row in Regex.Matches(table, @"<tr\b[^>]*>([\s\S]*?)</tr\s*>", RegexOptions.IgnoreCase))
            {
                var cells = Regex.Matches(row.Groups[1].Value, @"<td\b[^>]*>([\s\S]*?)</td\s*>", RegexOptions.IgnoreCase);
                if (cells.Count != 2) continue;
                string label = VietnameseTextTools.StripAccents(PlainHtml(cells[0].Groups[1].Value)).ToLowerInvariant();
                string value = PlainHtml(cells[1].Groups[1].Value);

                if (label == "ma so thue")
                {
                    codeCount++;
                    var m = Regex.Match(value, @"^[0-9]{10}(-[0-9]{3})?(?=\s|$)");
                    if (m.Success) found = NormalizeMst(m.Value);
                }
                else if (label == "ten don vi")
                {
                    nameCount++;
                    company = value;
                }
                else if (label == "dia chi theo cqt")
                {
                    addressCount++;
                    address = value;
                }
            }

            if (codeCount != 1 || found != result.Mst)
            {
                result.Reason = "Trang tra cứu không đúng MST yêu cầu.";
                return result;
            }
            if (nameCount != 1 || addressCount != 1 || string.IsNullOrEmpty(company) || string.IsNullOrEmpty(address))
            {
                result.Reason = "Thiếu hoặc trùng trường tên/địa chỉ theo CQT; không dùng gợi ý sáp nhập thay thế.";
                return result;
            }

            result.Success = true;
            result.Company = company;
            result.Address = address;
            result.Source = "Thongtincongty.vn - Địa chỉ theo CQT";
            return result;
        }

        public static MstLookupResult ParseMaSoThueHtml(string html, string mst)
        {
            var result = new MstLookupResult { Mst = NormalizeMst(mst) };
            if (string.IsNullOrEmpty(result.Mst))
            {
                result.Reason = "MST không đúng định dạng.";
                return result;
            }

            var tables = Regex.Matches(html ?? "", @"<table\b[^>]*\bclass\s*=\s*[""'][^""']*\btable-taxinfo\b[^""']*[""'][^>]*>([\s\S]*?)</table\s*>", RegexOptions.IgnoreCase);
            if (tables.Count != 1)
            {
                result.Reason = "Không đọc được bảng thông tin MST (trang có thể bị chặn hoặc đã thay đổi).";
                return result;
            }

            string table = tables[0].Groups[1].Value;
            var headers = Regex.Matches(table, @"<th\b[^>]*\bitemprop\s*=\s*[""']name[""'][^>]*>([\s\S]*?)</th\s*>", RegexOptions.IgnoreCase);
            if (headers.Count != 1)
            {
                result.Reason = "Không xác định được tên doanh nghiệp.";
                return result;
            }

            string company = PlainHtml(headers[0].Groups[1].Value);
            string foundCode = "", address = "";

            foreach (Match row in Regex.Matches(table, @"<tr\b[^>]*>([\s\S]*?)</tr\s*>", RegexOptions.IgnoreCase))
            {
                var cells = Regex.Matches(row.Groups[1].Value, @"<td\b[^>]*>([\s\S]*?)</td\s*>", RegexOptions.IgnoreCase);
                if (cells.Count != 2) continue;
                string label = VietnameseTextTools.StripAccents(PlainHtml(cells[0].Groups[1].Value)).ToLowerInvariant();
                string value = PlainHtml(cells[1].Groups[1].Value);

                if (label == "ma so thue")
                {
                    if (!string.IsNullOrEmpty(foundCode)) { result.Reason = "Trùng trường MST."; return result; }
                    foundCode = NormalizeMst(value);
                }
                else if (label == "dia chi thue")
                {
                    if (!string.IsNullOrEmpty(address)) { result.Reason = "Trùng trường địa chỉ thuế."; return result; }
                    address = value;
                }
            }

            if (foundCode != result.Mst)
            {
                result.Reason = "Trang tra cứu không đúng MST yêu cầu.";
                return result;
            }
            if (string.IsNullOrEmpty(company) || string.IsNullOrEmpty(address))
            {
                result.Reason = "Nguồn chưa có tên hoặc trường Địa chỉ Thuế; không dùng địa chỉ cũ thay thế.";
                return result;
            }

            result.Success = true;
            result.Company = company;
            result.Address = address;
            result.Source = "MaSoThue - Địa chỉ Thuế";
            return result;
        }

        public static MstLookupResult Lookup(string rawMst)
        {
            string mst = NormalizeMst(rawMst);
            if (string.IsNullOrEmpty(mst))
                return new MstLookupResult { Reason = "MST cần 10 chữ số hoặc 10 chữ số-3 chữ số chi nhánh (lưu dạng Text)." };

            string firstReason;
            try
            {
                string url = "https://thongtincongty.vn/api/tax-code/request?taxCode=" + Uri.EscapeDataString(mst) + "&returnTo=%2Fma-so-thue";
                string html = Encoding.UTF8.GetString(Codes.HttpHelper.GetBytes(url));
                var r1 = ParseThongTinCongTyHtml(html, mst);
                if (r1.Success) return r1;
                firstReason = "Thongtincongty.vn: " + r1.Reason;
            }
            catch (Exception ex)
            {
                firstReason = "Thongtincongty.vn: " + ex.Message;
            }

            try
            {
                string hintCompany = LookupNameHint(mst, out string hintError);
                if (string.IsNullOrEmpty(hintCompany))
                    return new MstLookupResult { Mst = mst, Reason = firstReason + Environment.NewLine + "MaSoThue: " + hintError };

                string slug = BuildCompanySlug(hintCompany);
                if (string.IsNullOrEmpty(slug))
                    return new MstLookupResult { Mst = mst, Reason = firstReason + Environment.NewLine + "MaSoThue: Không tạo được liên kết doanh nghiệp." };

                string html = Encoding.UTF8.GetString(Codes.HttpHelper.GetBytes("https://masothue.com/" + mst + "-" + slug));
                var r2 = ParseMaSoThueHtml(html, mst);
                if (r2.Success) return r2;
                return new MstLookupResult { Mst = mst, Reason = firstReason + Environment.NewLine + "MaSoThue: " + r2.Reason };
            }
            catch (Exception ex)
            {
                return new MstLookupResult
                {
                    Mst = mst,
                    Reason = firstReason + Environment.NewLine +
                             "MaSoThue: " + ex.Message + ". Không tự chuyển địa chỉ; hãy đối chiếu trên tracuunnt.gdt.gov.vn."
                };
            }
        }

        static string LookupNameHint(string mst, out string error)
        {
            error = "";
            var serializer = new JavaScriptSerializer();
            string invoyError = "";
            try
            {
                string json = Encoding.UTF8.GetString(Codes.HttpHelper.GetBytes("https://invoy.io.vn/api/v1/public/lookup-mst?mst=" + Uri.EscapeDataString(mst)));
                var obj = serializer.DeserializeObject(json) as Dictionary<string, object>;
                if (obj != null)
                {
                    var data = obj.ContainsKey("data") ? obj["data"] as Dictionary<string, object> : obj;
                    if (data != null)
                    {
                        string tc = data.ContainsKey("taxCode") ? Convert.ToString(data["taxCode"]) : "";
                        string name = data.ContainsKey("name") ? Convert.ToString(data["name"]) : "";
                        if (NormalizeMst(tc) == mst && !string.IsNullOrWhiteSpace(name))
                            return VietnameseTextTools.CleanText(WebUtility.HtmlDecode(name));
                    }
                }
                invoyError = "Không có dữ liệu đúng MST yêu cầu.";
            }
            catch (Exception ex)
            {
                invoyError = ex.Message;
            }

            try
            {
                string json = Encoding.UTF8.GetString(Codes.HttpHelper.GetBytes("https://esgoo.net/api-mst/" + mst + ".htm"));
                var obj = serializer.DeserializeObject(json) as Dictionary<string, object>;
                if (obj != null && Convert.ToString(obj.ContainsKey("error") ? obj["error"] : "") == "0")
                {
                    var data = obj.ContainsKey("data") ? obj["data"] as Dictionary<string, object> : obj;
                    if (data != null)
                    {
                        string code = data.ContainsKey("mst") ? Convert.ToString(data["mst"]) : "";
                        string ten = data.ContainsKey("ten") ? Convert.ToString(data["ten"]) : "";
                        if (NormalizeMst(code) == mst && !string.IsNullOrWhiteSpace(ten))
                            return VietnameseTextTools.CleanText(WebUtility.HtmlDecode(ten));
                    }
                }
                error = "Invoy: " + invoyError + "; Esgoo: Không trả tên doanh nghiệp.";
            }
            catch (Exception ex)
            {
                error = "Invoy: " + invoyError + "; Esgoo: " + ex.Message;
            }
            return "";
        }
    }
}
