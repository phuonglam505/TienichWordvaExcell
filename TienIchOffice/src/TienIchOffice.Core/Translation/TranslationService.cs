using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using TienIchOffice.Core.Codes;

namespace TienIchOffice.Core.Translation
{
    public sealed class LanguageOption
    {
        public string Code { get; set; }
        public string Name { get; set; }
        public override string ToString() => Name;
    }

    public sealed class TranslationException : Exception
    {
        public bool IsQuota { get; }
        public TranslationException(string message, bool isQuota) : base(message)
        {
            IsQuota = isQuota;
        }
    }

    public sealed class TranslationResult
    {
        public bool Success { get; set; }
        public string TranslatedText { get; set; } = "";
        public string ProviderUsed { get; set; } = "";
        public string Error { get; set; } = "";
    }

    public static class TranslationService
    {
        public static readonly LanguageOption[] SupportedLanguages =
        {
            new LanguageOption { Code = "vi", Name = "Tiếng Việt (vi)" },
            new LanguageOption { Code = "en", Name = "Tiếng Anh (en)" },
            new LanguageOption { Code = "ja", Name = "Tiếng Nhật (ja)" },
            new LanguageOption { Code = "ko", Name = "Tiếng Hàn (ko)" },
            new LanguageOption { Code = "zh-CN", Name = "Tiếng Trung giản thể (zh-CN)" },
            new LanguageOption { Code = "zh-TW", Name = "Tiếng Trung phồn thể (zh-TW)" },
            new LanguageOption { Code = "fr", Name = "Tiếng Pháp (fr)" },
            new LanguageOption { Code = "de", Name = "Tiếng Đức (de)" },
            new LanguageOption { Code = "th", Name = "Tiếng Thái (th)" },
            new LanguageOption { Code = "es", Name = "Tiếng Tây Ban Nha (es)" },
            new LanguageOption { Code = "ru", Name = "Tiếng Nga (ru)" },
            new LanguageOption { Code = "id", Name = "Tiếng Indonesia (id)" }
        };

        static readonly HashSet<string> AllowedCodes = new HashSet<string>(
            SupportedLanguages.Select(l => l.Code),
            StringComparer.Ordinal);

        static readonly ConcurrentDictionary<string, TranslationResult> FormulaCache =
            new ConcurrentDictionary<string, TranslationResult>(StringComparer.Ordinal);

        public static bool IsValidLanguage(string code) => !string.IsNullOrEmpty(code) && AllowedCodes.Contains(code);

        public static bool IsValidEmail(string s)
        {
            if (string.IsNullOrEmpty(s)) return true;
            return s.Length <= 254 && !s.Contains("..") && Regex.IsMatch(s, @"^[^\s@]+@[^\s@.]+(?:\.[^\s@.]+)+$");
        }

        public static List<string> SplitIntoChunks(string text, int maxUtf8Bytes = 480)
        {
            var parts = new List<string>();
            int start = 0;
            while (start < text.Length)
            {
                int end = start;
                int bytes = 0;
                int lastSpace = -1;
                while (end < text.Length)
                {
                    int len = char.IsHighSurrogate(text[end]) && end + 1 < text.Length && char.IsLowSurrogate(text[end + 1]) ? 2 : 1;
                    int n = Encoding.UTF8.GetByteCount(text.Substring(end, len));
                    if (bytes + n > maxUtf8Bytes) break;
                    bytes += n;
                    if (char.IsWhiteSpace(text[end])) lastSpace = end;
                    end += len;
                }
                if (end < text.Length && lastSpace > start) end = lastSpace + 1;
                if (end == start) throw new ArgumentException("Không chia được văn bản dịch.");
                parts.Add(text.Substring(start, end - start));
                start = end;
            }
            return parts;
        }

        public static string ParseGoogleResponse(string json)
        {
            var root = new JavaScriptSerializer().DeserializeObject(json) as object[];
            if (root == null || root.Length == 0)
                throw new TranslationException("Không đọc được bản dịch Google web.", false);
            var segments = root[0] as object[];
            if (segments == null)
                throw new TranslationException("Google web không trả bản dịch.", false);
            var sb = new StringBuilder();
            foreach (object segment in segments)
            {
                var arr = segment as object[];
                if (arr != null && arr.Length > 0 && arr[0] is string s)
                    sb.Append(s);
            }
            if (sb.Length == 0)
                throw new TranslationException("Google web không trả bản dịch.", false);
            return sb.ToString();
        }

        public static string ParseMyMemoryResponse(string json)
        {
            var root = new JavaScriptSerializer().DeserializeObject(json) as Dictionary<string, object>;
            if (root == null)
                throw new TranslationException("Không đọc được bản dịch MyMemory.", false);

            root.TryGetValue("quotaFinished", out object quota);
            root.TryGetValue("responseStatus", out object status);
            if (Convert.ToString(quota).Equals("true", StringComparison.OrdinalIgnoreCase) || Convert.ToString(status) == "429")
                throw new TranslationException("MyMemory hết hạn mức hoặc giới hạn lượt gọi.", true);
            if (Convert.ToString(status) != "200")
                throw new TranslationException("MyMemory từ chối yêu cầu dịch.", false);

            root.TryGetValue("responseData", out object dataObj);
            var data = dataObj as Dictionary<string, object>;
            if (data == null || !data.TryGetValue("translatedText", out object translatedObj) || string.IsNullOrEmpty(Convert.ToString(translatedObj)))
                throw new TranslationException("MyMemory không trả bản dịch.", false);
            return WebUtility.HtmlDecode(Convert.ToString(translatedObj));
        }

        static string RequestChunk(string provider, string text, string source, string target, string email)
        {
            string url = provider == "googleweb"
                ? "https://translate.googleapis.com/translate_a/single?client=gtx&dt=t&sl=" + Uri.EscapeDataString(source) + "&tl=" + Uri.EscapeDataString(target) + "&q=" + Uri.EscapeDataString(text)
                : "https://api.mymemory.translated.net/get?q=" + Uri.EscapeDataString(text) + "&langpair=" + Uri.EscapeDataString(source + "|" + target) + (string.IsNullOrEmpty(email) ? "" : "&de=" + Uri.EscapeDataString(email));
            try
            {
                string json = Encoding.UTF8.GetString(HttpHelper.GetBytes(url, 15000));
                return provider == "googleweb" ? ParseGoogleResponse(json) : ParseMyMemoryResponse(json);
            }
            catch (WebException ex)
            {
                var resp = ex.Response as HttpWebResponse;
                bool isQuota = resp != null && (int)resp.StatusCode == 429;
                throw new TranslationException("Không kết nối được " + (provider == "googleweb" ? "Google web" : "MyMemory") + ". Thử lại sau hoặc đổi dịch vụ.", isQuota);
            }
        }

        public static string Translate(
            string text,
            string source,
            string target,
            string provider,
            string email,
            int maxChars = 20000,
            Func<bool> isCancelled = null,
            Action<int, int> onProgress = null)
        {
            if (string.IsNullOrEmpty(text) || text.Length > maxChars)
                throw new ArgumentException("Chọn từ 1 đến " + maxChars.ToString("N0") + " ký tự để dịch.");
            if (!IsValidLanguage(source) || !IsValidLanguage(target) || !IsValidEmail(email))
                throw new ArgumentException("Kiểm tra ngôn ngữ và email trong Cài đặt dịch.");

            string mode = (provider ?? "auto").Trim().ToLowerInvariant();
            if (mode != "auto" && mode != "mymemory" && mode != "googleweb")
                throw new ArgumentException("Dịch vụ dịch chưa hợp lệ.");
            if (source == target) return text;

            var parts = SplitIntoChunks(text);
            var sb = new StringBuilder();
            int done = 0;
            foreach (string part in parts)
            {
                if (isCancelled != null && isCancelled()) throw new OperationCanceledException();
                onProgress?.Invoke(done, parts.Count);

                if (string.IsNullOrWhiteSpace(part))
                {
                    sb.Append(part);
                }
                else if (mode == "googleweb")
                {
                    sb.Append(RequestChunk("googleweb", part, source, target, email));
                }
                else
                {
                    try
                    {
                        sb.Append(RequestChunk("mymemory", part, source, target, email));
                    }
                    catch (TranslationException ex)
                    {
                        if (mode == "auto" && ex.IsQuota)
                            sb.Append(RequestChunk("googleweb", part, source, target, email));
                        else
                            throw;
                    }
                }
                done++;
                if (isCancelled != null && isCancelled()) throw new OperationCanceledException();
            }
            onProgress?.Invoke(done, parts.Count);
            return sb.ToString();
        }

        public static TranslationResult TranslateCachedForFormula(string text, string source, string target, string provider, string email)
        {
            if (string.IsNullOrWhiteSpace(text))
                return new TranslationResult { Success = true, TranslatedText = "" };

            if (FormulaCache.Count > 2000) FormulaCache.Clear();
            string cacheKey = (provider ?? "auto") + "|" + source + "|" + target + "|" + text;
            if (FormulaCache.TryGetValue(cacheKey, out var cached)) return cached;

            try
            {
                string translated = Translate(text, source, target, provider, email, maxChars: 5000);
                var ok = new TranslationResult { Success = true, TranslatedText = translated, ProviderUsed = provider };
                FormulaCache[cacheKey] = ok;
                return ok;
            }
            catch (Exception ex)
            {
                return new TranslationResult { Success = false, Error = ex.Message };
            }
        }
    }
}
