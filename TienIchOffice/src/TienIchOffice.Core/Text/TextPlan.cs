using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace TienIchOffice.Core.Text
{
    public sealed class TextEdit
    {
        public int Start;
        public int Length;
        public string Value;
    }

    public sealed class TextPlan
    {
        public string Original { get; }
        public string Result { get; private set; }
        public List<List<TextEdit>> Stages { get; } = new List<List<TextEdit>>();

        public TextPlan(string text)
        {
            Original = Result = text ?? "";
        }

        public void Replace(string pattern, string replacement)
        {
            var edits = Regex.Matches(Result, pattern)
                .Cast<Match>()
                .Select(m => new TextEdit { Start = m.Index, Length = m.Length, Value = m.Result(replacement) })
                .Where(e => Result.Substring(e.Start, e.Length) != e.Value)
                .ToList();
            Add(edits);
        }

        public void Add(List<TextEdit> edits)
        {
            if (edits == null || edits.Count == 0) return;
            var sb = new StringBuilder(Result.Length);
            int position = 0;
            foreach (var e in edits.OrderBy(x => x.Start))
            {
                if (e.Start < position || e.Length < 0 || e.Start + e.Length > Result.Length)
                    throw new ArgumentException("Các vùng sửa không hợp lệ.");
                sb.Append(Result, position, e.Start - position);
                sb.Append(e.Value);
                position = e.Start + e.Length;
            }
            sb.Append(Result, position, Result.Length - position);
            Result = sb.ToString();
            Stages.Add(edits);
        }
    }

    public static class TextNormalization
    {
        public static TextPlan Create(string text, bool spaces, bool punctuation, bool blankLines, bool pdf)
        {
            var plan = new TextPlan(text);
            if (pdf)
            {
                plan.Replace(@"\v", " ");
                plan.Replace(@"(?<=[\p{L}\p{N},])\r(?=\p{Ll})", " ");
            }
            if (spaces)
            {
                plan.Replace("[\u00a0\u202f]", " ");
                plan.Replace("[\u200b\ufeff]", "");
                plan.Replace(@" {2,}", " ");
                plan.Replace(@"(?m)(^|\r|\v) +", "$1");
                plan.Replace(@" +(?=\r|\v|$)", "");
            }
            if (punctuation)
            {
                plan.Replace(@" +([,;:!?])", "$1");
                plan.Replace(@"([,;:!?])(?=\p{L})", "$1 ");
                plan.Replace(@"\( +", "(");
                plan.Replace(@" +\)", ")");
            }
            if (blankLines)
            {
                plan.Replace(@"\r(?:[ \t]*\r)+", "\r");
            }
            return plan;
        }
    }
}
