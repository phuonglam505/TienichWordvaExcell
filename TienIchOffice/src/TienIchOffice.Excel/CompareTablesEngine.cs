using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;

namespace TienIchExcel
{
    public sealed class CompareColumnPair
    {
        public int ColA;
        public int ColB;
        public string HeaderA;
        public string HeaderB;
    }

    public static class CompareTablesEngine
    {
        static string NormalizeKey(object raw, bool ignoreCase, bool trimSpaces)
        {
            string s = Convert.ToString(raw ?? "");
            if (trimSpaces) s = s.Trim();
            if (ignoreCase) s = s.ToUpperInvariant();
            return s;
        }

        static bool ValuesEqual(object a, object b, bool ignoreCase, bool trimSpaces, double tolerance)
        {
            if (a == null && b == null) return true;
            if (TryNumber(a, out double na) && TryNumber(b, out double nb))
                return Math.Abs(na - nb) <= tolerance;
            return string.Equals(NormalizeKey(a, ignoreCase, trimSpaces), NormalizeKey(b, ignoreCase, trimSpaces), StringComparison.Ordinal);
        }

        static bool TryNumber(object val, out double num)
        {
            num = 0;
            if (val == null) return false;
            if (val is double d) { num = d; return true; }
            if (val is int i) { num = i; return true; }
            if (val is long l) { num = l; return true; }
            return double.TryParse(Convert.ToString(val), NumberStyles.Any, CultureInfo.InvariantCulture, out num);
        }

        static object[,] ReadValues2D(dynamic range)
        {
            object raw = range.Value2;
            if (raw is object[,] arr) return arr;
            var single = new object[1, 1];
            single[0, 0] = raw;
            return single;
        }

        public static List<CompareColumnPair> AutoSuggestPairs(dynamic rangeA, dynamic rangeB, int keyColA, int keyColB)
        {
            var valA = ReadValues2D(rangeA);
            var valB = ReadValues2D(rangeB);
            int colsA = valA.GetLength(1), colsB = valB.GetLength(1);
            int lbA0 = valA.GetLowerBound(0), lbA1 = valA.GetLowerBound(1);
            int lbB0 = valB.GetLowerBound(0), lbB1 = valB.GetLowerBound(1);

            var mapB = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int c = 1; c <= colsB; c++)
            {
                if (c == keyColB) continue;
                string h = Convert.ToString(valB[lbB0, lbB1 + c - 1] ?? "").Trim();
                if (!string.IsNullOrEmpty(h) && !mapB.ContainsKey(h)) mapB[h] = c;
            }

            var pairs = new List<CompareColumnPair>();
            for (int c = 1; c <= colsA; c++)
            {
                if (c == keyColA) continue;
                string hA = Convert.ToString(valA[lbA0, lbA1 + c - 1] ?? "").Trim();
                if (!string.IsNullOrEmpty(hA) && mapB.TryGetValue(hA, out int cB))
                {
                    pairs.Add(new CompareColumnPair
                    {
                        ColA = c,
                        ColB = cB,
                        HeaderA = hA,
                        HeaderB = Convert.ToString(valB[lbB0, lbB1 + cB - 1] ?? "").Trim()
                    });
                }
            }
            return pairs;
        }

        public static string CompareByKeyReport(
            dynamic app,
            dynamic rangeA,
            dynamic rangeB,
            int keyColA,
            int keyColB,
            List<CompareColumnPair> pairs,
            bool ignoreCase,
            bool trimSpaces,
            double tolerance)
        {
            var valA = ReadValues2D(rangeA);
            var valB = ReadValues2D(rangeB);
            int rowsA = valA.GetLength(0), colsA = valA.GetLength(1);
            int rowsB = valB.GetLength(0), colsB = valB.GetLength(1);
            int lbA0 = valA.GetLowerBound(0), lbA1 = valA.GetLowerBound(1);
            int lbB0 = valB.GetLowerBound(0), lbB1 = valB.GetLowerBound(1);

            if (rowsA < 2 || rowsB < 2)
                throw new InvalidOperationException("Mỗi bảng cần ít nhất 1 dòng tiêu đề và 1 dòng dữ liệu.");

            var mapA = new Dictionary<string, List<int>>(StringComparer.Ordinal);
            var mapB = new Dictionary<string, List<int>>(StringComparer.Ordinal);
            var issues = new List<object[]>();

            for (int r = 2; r <= rowsA; r++)
            {
                string key = NormalizeKey(valA[lbA0 + r - 1, lbA1 + keyColA - 1], ignoreCase, trimSpaces);
                if (string.IsNullOrEmpty(key)) { issues.Add(new object[] { "Bảng A", r, "(Trống)", "Mã khóa trống" }); continue; }
                if (!mapA.TryGetValue(key, out var list)) mapA[key] = list = new List<int>();
                list.Add(r);
            }
            for (int r = 2; r <= rowsB; r++)
            {
                string key = NormalizeKey(valB[lbB0 + r - 1, lbB1 + keyColB - 1], ignoreCase, trimSpaces);
                if (string.IsNullOrEmpty(key)) { issues.Add(new object[] { "Bảng B", r, "(Trống)", "Mã khóa trống" }); continue; }
                if (!mapB.TryGetValue(key, out var list)) mapB[key] = list = new List<int>();
                list.Add(r);
            }

            foreach (var kv in mapA.Where(x => x.Value.Count > 1))
                issues.Add(new object[] { "Bảng A", string.Join(", ", kv.Value), kv.Key, "Trùng mã (" + kv.Value.Count + " dòng)" });
            foreach (var kv in mapB.Where(x => x.Value.Count > 1))
                issues.Add(new object[] { "Bảng B", string.Join(", ", kv.Value), kv.Key, "Trùng mã (" + kv.Value.Count + " dòng)" });

            var onlyA = new List<object[]>();
            var onlyB = new List<object[]>();
            var diffs = new List<object[]>();
            int exactMatch = 0;

            foreach (var kv in mapA)
            {
                if (kv.Value.Count > 1) continue;
                int rA = kv.Value[0];
                if (!mapB.TryGetValue(kv.Key, out var listB))
                {
                    var row = new object[colsA + 1];
                    row[0] = rA;
                    for (int c = 1; c <= colsA; c++) row[c] = valA[lbA0 + rA - 1, lbA1 + c - 1];
                    onlyA.Add(row);
                }
                else if (listB.Count == 1)
                {
                    int rB = listB[0];
                    bool anyDiff = false;
                    foreach (var p in pairs)
                    {
                        object aObj = valA[lbA0 + rA - 1, lbA1 + p.ColA - 1];
                        object bObj = valB[lbB0 + rB - 1, lbB1 + p.ColB - 1];
                        if (!ValuesEqual(aObj, bObj, ignoreCase, trimSpaces, tolerance))
                        {
                            anyDiff = true;
                            diffs.Add(new object[] { kv.Key, p.HeaderA, aObj ?? "", bObj ?? "", rA, rB });
                        }
                    }
                    if (!anyDiff) exactMatch++;
                }
            }

            foreach (var kv in mapB)
            {
                if (kv.Value.Count > 1 || mapA.ContainsKey(kv.Key)) continue;
                int rB = kv.Value[0];
                var row = new object[colsB + 1];
                row[0] = rB;
                for (int c = 1; c <= colsB; c++) row[c] = valB[lbB0 + rB - 1, lbB1 + c - 1];
                onlyB.Add(row);
            }

            bool oldScreen = app.ScreenUpdating;
            try
            {
                app.ScreenUpdating = false;
                dynamic book = app.Workbooks.Add(-4167);
                dynamic summary = book.Worksheets[1];
                summary.Name = "TongHop";
                summary.Range["A1"].Value2 = "BÁO CÁO ĐỐI CHIẾU HAI BẢNG";
                summary.Range["A1"].Font.Size = 14;
                summary.Range["A1"].Font.Bold = true;

                var stats = new object[,]
                {
                    { "Hạng mục", "Số lượng" },
                    { "Khớp hoàn toàn", exactMatch },
                    { "Cùng mã nhưng khác thông tin (số ô lệch)", diffs.Count },
                    { "Chỉ có ở Bảng A", onlyA.Count },
                    { "Chỉ có ở Bảng B", onlyB.Count },
                    { "Mã trống / trùng cần kiểm tra", issues.Count }
                };
                summary.Range["A3:B8"].Value2 = stats;
                StyleHeader(summary.Range["A3:B3"]);
                summary.Columns["A:B"].AutoFit();

                WriteSheet(book, "KhacThongTin", new[] { "Mã khóa", "Cột so sánh", "Giá trị Bảng A", "Giá trị Bảng B", "Dòng A", "Dòng B" }, diffs);

                var headersA = new List<string> { "Dòng A" };
                for (int c = 1; c <= colsA; c++) headersA.Add(Convert.ToString(valA[lbA0, lbA1 + c - 1] ?? ("Cột " + c)));
                WriteSheet(book, "ChiCoO_A", headersA.ToArray(), onlyA);

                var headersB = new List<string> { "Dòng B" };
                for (int c = 1; c <= colsB; c++) headersB.Add(Convert.ToString(valB[lbB0, lbB1 + c - 1] ?? ("Cột " + c)));
                WriteSheet(book, "ChiCoO_B", headersB.ToArray(), onlyB);

                WriteSheet(book, "MaLoi_Trung", new[] { "Bảng", "Dòng", "Mã", "Ghi chú" }, issues);

                summary.Activate();
                book.Activate();
            }
            finally
            {
                app.ScreenUpdating = oldScreen;
            }

            return string.Format("Hoàn tất đối chiếu: Khớp {0} • Lệch {1} ô • Chỉ có ở A: {2} • Chỉ có ở B: {3} • Mã lỗi/trùng: {4}.",
                exactMatch, diffs.Count, onlyA.Count, onlyB.Count, issues.Count);
        }

        public static int HighlightDifferences(
            dynamic app,
            dynamic rangeA,
            dynamic rangeB,
            bool ignoreCase,
            bool trimSpaces,
            double tolerance)
        {
            int rowsA = (int)rangeA.Rows.Count, colsA = (int)rangeA.Columns.Count;
            int rowsB = (int)rangeB.Rows.Count, colsB = (int)rangeB.Columns.Count;
            if (rowsA != rowsB || colsA != colsB)
                throw new InvalidOperationException("Hai vùng phải có cùng số dòng và số cột để tô màu trực tiếp.");

            var valA = ReadValues2D(rangeA);
            var valB = ReadValues2D(rangeB);
            int lbA0 = valA.GetLowerBound(0), lbA1 = valA.GetLowerBound(1);
            int lbB0 = valB.GetLowerBound(0), lbB1 = valB.GetLowerBound(1);

            int highlightOle = ColorTranslator.ToOle(Color.FromArgb(254, 240, 138)); // soft amber
            var snapshots = new List<CellSnapshot>();
            int diffCount = 0;

            bool oldScreen = app.ScreenUpdating;
            try
            {
                app.ScreenUpdating = false;
                string wbA = (string)rangeA.Worksheet.Parent.Name, wsA = (string)rangeA.Worksheet.Name;
                string wbB = (string)rangeB.Worksheet.Parent.Name, wsB = (string)rangeB.Worksheet.Name;

                for (int r = 1; r <= rowsA; r++)
                {
                    for (int c = 1; c <= colsA; c++)
                    {
                        if (!ValuesEqual(valA[lbA0 + r - 1, lbA1 + c - 1], valB[lbB0 + r - 1, lbB1 + c - 1], ignoreCase, trimSpaces, tolerance))
                        {
                            diffCount++;
                            dynamic cellA = rangeA.Cells[r, c];
                            dynamic cellB = rangeB.Cells[r, c];
                            CaptureAndHighlight(cellA, wbA, wsA, highlightOle, snapshots);
                            CaptureAndHighlight(cellB, wbB, wsB, highlightOle, snapshots);
                        }
                    }
                }
                ExcelUndoManager.RecordColorSnapshots(snapshots, "Tô màu đối chiếu (" + diffCount + " ô lệch)");
            }
            finally
            {
                app.ScreenUpdating = oldScreen;
            }
            return diffCount;
        }

        static void CaptureAndHighlight(dynamic cell, string wb, string ws, int oleColor, List<CellSnapshot> list)
        {
            list.Add(new CellSnapshot
            {
                WorkbookName = wb,
                SheetName = ws,
                Address = (string)cell.Address(false, false),
                IsColorRule = true,
                BeforeColorIndex = Convert.ToInt32(cell.Interior.ColorIndex),
                BeforeInteriorColor = Convert.ToInt32(cell.Interior.Color)
            });
            cell.Interior.Color = oleColor;
        }

        static void WriteSheet(dynamic book, string name, string[] headers, List<object[]> rows)
        {
            dynamic ws = book.Worksheets.Add(Type.Missing, book.Worksheets[book.Worksheets.Count]);
            ws.Name = name;
            for (int c = 0; c < headers.Length; c++)
                ws.Cells[1, c + 1].Value2 = headers[c];
            StyleHeader(ws.Range[ws.Cells[1, 1], ws.Cells[1, headers.Length]]);

            if (rows.Count > 0)
            {
                var arr = new object[rows.Count, headers.Length];
                for (int r = 0; r < rows.Count; r++)
                    for (int c = 0; c < Math.Min(headers.Length, rows[r].Length); c++)
                        arr[r, c] = rows[r][c];
                ws.Range["A2"].Resize(rows.Count, headers.Length).Value2 = arr;
            }
            ws.Columns.AutoFit();
        }

        static void StyleHeader(dynamic headerRange)
        {
            headerRange.Font.Bold = true;
            headerRange.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(24, 106, 59));
            headerRange.Font.Color = ColorTranslator.ToOle(Color.White);
        }
    }
}
