using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace TienIchOffice.Core.Text
{
    public static class VietnameseTextTools
    {
        public static string StripAccents(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            var sb = new StringBuilder(input.Length);
            foreach (char c in input.Normalize(NormalizationForm.FormD))
            {
                if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                {
                    if (c == 'đ') sb.Append('d');
                    else if (c == 'Đ') sb.Append('D');
                    else sb.Append(c);
                }
            }
            return sb.ToString().Normalize(NormalizationForm.FormC);
        }

        public static string CleanText(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            string s = input
                .Replace('\u00a0', ' ')
                .Replace('\u202f', ' ')
                .Replace("\u200b", "")
                .Replace("\ufeff", "")
                .Replace('\t', ' ')
                .Replace('\r', ' ')
                .Replace('\n', ' ');
            return Regex.Replace(s, @" {2,}", " ").Trim();
        }

        public static string ToUpper(string input)
        {
            return string.IsNullOrEmpty(input) ? "" : input.ToUpperInvariant();
        }

        public static string ToLower(string input)
        {
            return string.IsNullOrEmpty(input) ? "" : input.ToLowerInvariant();
        }

        public static string ToSentenceCase(string input, bool cleanFirst = false)
        {
            if (string.IsNullOrEmpty(input)) return "";
            string source = cleanFirst ? CleanText(input) : input;
            var sb = new StringBuilder(source.ToLowerInvariant());
            bool newSentence = true;
            for (int i = 0; i < sb.Length; i++)
            {
                if (newSentence && char.IsLetter(sb[i]))
                {
                    sb[i] = char.ToUpperInvariant(sb[i]);
                    newSentence = false;
                }
                if (sb[i] == '.' || sb[i] == '!' || sb[i] == '?' || sb[i] == '\r' || sb[i] == '\n' || sb[i] == '\v')
                    newSentence = true;
            }
            return sb.ToString();
        }

        public static string ToTitleCase(string input, bool cleanFirst = false)
        {
            if (string.IsNullOrEmpty(input)) return "";
            string source = cleanFirst ? CleanText(input) : input;
            return Regex.Replace(
                source.ToLowerInvariant(),
                @"(^|[\s\-])([\p{L}])",
                m => m.Groups[1].Value + m.Groups[2].Value.ToUpperInvariant());
        }

        public static string Transform(string input, string mode, bool cleanForCase = false)
        {
            switch ((mode ?? "").ToLowerInvariant())
            {
                case "upper": return ToUpper(input);
                case "lower": return ToLower(input);
                case "sentence": return ToSentenceCase(input, cleanForCase);
                case "title": return ToTitleCase(input, cleanForCase);
                case "clean": return CleanText(input);
                case "strip":
                case "nodiacritics":
                    return StripAccents(input);
                default:
                    throw new ArgumentException("Kiểu xử lý văn bản không hợp lệ: " + mode);
            }
        }

        /// <summary>
        /// Token-preserving clean for Word formatting-safe edits (preserves paragraphs, line breaks, and tabs).
        /// </summary>
        public static string[] CleanTokensForWord(string s)
        {
            var tokens = new string[s.Length];
            int last = -1;
            bool boundary = true;
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\u200b' || c == '\ufeff') { tokens[i] = ""; continue; }
                if (c == '\u00a0' || c == '\u202f') c = ' ';
                if (c == ' ')
                {
                    tokens[i] = (boundary || (last >= 0 && tokens[last] == " ")) ? "" : " ";
                }
                else
                {
                    if (c == '\r' || c == '\n' || c == '\v' || c == '\t')
                    {
                        if (last >= 0 && tokens[last] == " ") tokens[last] = "";
                        boundary = true;
                    }
                    else boundary = false;
                    tokens[i] = c.ToString();
                }
                if (tokens[i].Length > 0) last = i;
            }
            if (last >= 0 && tokens[last] == " ") tokens[last] = "";
            return tokens;
        }

        public static string SplitSurnameAndMiddle(string fullName)
        {
            string s = CleanText(fullName);
            int pos = s.LastIndexOf(' ');
            return pos > 0 ? s.Substring(0, pos).Trim() : "";
        }

        public static string SplitGivenName(string fullName)
        {
            string s = CleanText(fullName);
            int pos = s.LastIndexOf(' ');
            return pos > 0 ? s.Substring(pos + 1).Trim() : s;
        }

        public static bool IsDigitsOnly(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            foreach (char c in s)
                if (c < '0' || c > '9') return false;
            return true;
        }
    }
}
