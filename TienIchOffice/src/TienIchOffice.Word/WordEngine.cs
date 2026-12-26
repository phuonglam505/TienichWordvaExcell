using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using TienIchOffice.Core;
using TienIchOffice.Core.Codes;
using TienIchOffice.Core.Text;
using TienIchOffice.Core.UI;

namespace TienIchWord
{
    public sealed class DocumentFormatOptions
    {
        public string Font = "Times New Roman";
        public float Size = 13f;
        public float LineSpacing = 1.5f;
        public float IndentCm = 1f;
        public float LeftCm = 3f;
        public float RightCm = 2f;
        public float TopCm = 2f;
        public float BottomCm = 2f;
        public bool WholeDocument;
        public bool ApplyMargins;

        public void Validate()
        {
            if (string.IsNullOrWhiteSpace(Font) || Size < 8 || Size > 72 || LineSpacing < 1 || LineSpacing > 3 || IndentCm < 0 || IndentCm > 5)
                throw new ArgumentException("Kiểm tra phông, cỡ chữ (8–72), giãn dòng (1–3) và thụt đầu dòng (0–5 cm).");
            foreach (float v in new[] { LeftCm, RightCm, TopCm, BottomCm })
                if (v < 0.5f || v > 8f)
                    throw new ArgumentException("Lề trang cần nằm trong khoảng 0,5 đến 8 cm.");
        }
    }

    public sealed class WordEngine
    {
        readonly dynamic _app;

        public bool ShowWorkProgress { get; set; }
        public Func<bool> CancelRequested { get; set; }
        public Action<int, int> WorkProgress { get; set; }

        public WordEngine(object application)
        {
            _app = application;
        }

        public object SelectionRange() => _app.Selection.Range.Duplicate;

        public IWin32Window OwnerWindow()
        {
            try { return new OwnerWindow(new IntPtr((int)_app.ActiveWindow.Hwnd)); }
            catch { return null; }
        }

        public static void Validate(object range, bool requireText)
        {
            dynamic r = range;
            dynamic doc = r.Document;
            if ((int)r.StoryType != 1)
                throw new InvalidOperationException("Đặt con trỏ hoặc chọn văn bản trong nội dung chính của tài liệu.");
            if ((bool)doc.ReadOnly || (int)doc.ProtectionType != -1)
                throw new InvalidOperationException("Tài liệu chỉ đọc hoặc đang được bảo vệ.");
            if ((int)r.Fields.Count > 0 || (int)r.ContentControls.Count > 0 || (int)r.InlineShapes.Count > 0)
                throw new InvalidOperationException("Chỉ chọn văn bản thuần, không gồm trường, ảnh hoặc điều khiển nội dung.");
            string s = (string)r.Text ?? "";
            if (s.IndexOf('\a') >= 0)
                throw new InvalidOperationException("Chọn phần chữ bên trong ô bảng, không chọn dấu kết thúc ô hoặc nhiều ô cùng lúc.");
            if (requireText && (s.Trim().Length == 0 || s.Length > 100000))
                throw new InvalidOperationException("Chọn một đoạn văn bản từ 1 đến 100.000 ký tự.");
        }

        public object EditableSelection(bool requireText)
        {
            dynamic r = _app.Selection.Range.Duplicate;
            while (r.End > r.Start)
            {
                string s = r.Text as string;
                if (s != null && (s.EndsWith("\r") || s.EndsWith("\a"))) r.End = r.End - 1;
                else break;
            }
            Validate((object)r, requireText);
            return r;
        }

        void Edit(object range, string title, Action action)
        {
            Validate(range, false);
            bool started = false;
            try
            {
                _app.UndoRecord.StartCustomRecord(title);
                started = true;
                action();
            }
            finally
            {
                if (started) _app.UndoRecord.EndCustomRecord();
            }
        }

        public void Transform(object range, string mode)
        {
            dynamic r = range;
            Validate(range, true);
            string original = (string)r.Text;
            if (mode == "upper" || mode == "lower" || mode == "title" || mode == "sentence")
            {
                int wordCase = mode == "upper" ? 1 : mode == "lower" ? 0 : mode == "title" ? 2 : 4;
                Edit(range, "Tiện ích Word - đổi chữ", () => { r.Case = wordCase; });
                return;
            }
            if (mode != "clean")
                throw new ArgumentException("Kiểu xử lý văn bản không hợp lệ.");

            var plan = new TextPlan(original);
            var edits = new List<TextEdit>();
            string[] tokens = VietnameseTextTools.CleanTokensForWord(original);
            for (int i = 0; i < original.Length; i++)
            {
                if (tokens[i] != original[i].ToString())
                    edits.Add(new TextEdit { Start = i, Length = 1, Value = tokens[i] });
            }
            plan.Add(edits);
            ApplyPlan(range, plan, unicodeFont: false);
        }

        public string NumberToWords(object range, bool english, string unit)
        {
            dynamic r = range;
            Validate(range, true);
            long value = VietnameseNumberReader.ParseInteger((string)r.Text);
            string words = VietnameseNumberReader.Read(value, english, unit);
            Edit(range, "Tiện ích Word - đọc số", () =>
            {
                dynamic insert = r.Duplicate;
                insert.Collapse(0);
                insert.Text = " (" + words + ")";
            });
            return words;
        }

        public object InsertPicture(object range, byte[] bytes, OfficeImage imageInfo, string kind)
        {
            Validate(range, false);
            dynamic r = range;
            float available = (float)((double)r.Sections[1].PageSetup.PageWidth
                                    - (double)r.Sections[1].PageSetup.LeftMargin
                                    - (double)r.Sections[1].PageSetup.RightMargin);
            if ((bool)r.Information[12])
                available = Math.Min(available, (float)r.Cells[1].Width - 12f);

            bool barcode = kind == "code128" || kind == "code39" || kind == "ean13";
            float width = barcode ? imageInfo.Width / 4f : Math.Min(150f, available);
            if (width > available)
                throw new InvalidOperationException("Mã vạch dài hơn vùng in. Rút ngắn nội dung, đổi trang ngang hoặc dùng QR; không tự ép nhỏ làm mờ mã.");

            string file = Path.Combine(Path.GetTempPath(), "TienIchWord-" + Guid.NewGuid().ToString("N") + imageInfo.Extension);
            string fallbackFile = null;
            File.WriteAllBytes(file, bytes);
            object picture = null;
            bool changed = false;
            try
            {
                Edit(range, "Tiện ích Word - chèn mã", () =>
                {
                    dynamic insert = r.Duplicate;
                    insert.Collapse(0);
                    dynamic pic;
                    try
                    {
                        pic = r.Document.InlineShapes.AddPicture(file, false, true, insert);
                    }
                    catch when (imageInfo.IsSvg)
                    {
                        // Older Word builds without native SVG support: fallback to crisp 2x raster PNG
                        fallbackFile = Path.Combine(Path.GetTempPath(), "TienIchWord-" + Guid.NewGuid().ToString("N") + ".png");
                        File.WriteAllBytes(fallbackFile, OfficeImage.EnsurePngBytes(bytes, imageInfo, 2f));
                        pic = r.Document.InlineShapes.AddPicture(fallbackFile, false, true, insert);
                    }
                    changed = true;
                    pic.LockAspectRatio = -1;
                    pic.Width = width;
                    pic.AlternativeText = "TienIchWord:4:" + kind;
                    picture = pic;
                });
                return picture;
            }
            catch
            {
                if (changed) r.Document.Undo(1);
                throw;
            }
            finally
            {
                try { File.Delete(file); } catch { }
                try { if (fallbackFile != null) File.Delete(fallbackFile); } catch { }
            }
        }

        public void AppendTranslation(object range, string expected, string translated)
        {
            dynamic r = range;
            Validate(range, true);
            if ((string)r.Text != expected)
                throw new InvalidOperationException("Văn bản gốc đã thay đổi trong lúc dịch. Chưa chèn kết quả; hãy chọn lại và dịch.");
            Edit(range, "Tiện ích Word - chèn bản dịch", () =>
            {
                dynamic insert = r.Paragraphs.Last.Range.Duplicate;
                insert.End = insert.End - 1;
                insert.Collapse(0);
                insert.Text = "\r" + translated.Replace("\r\n", "\r").Replace("\n", "\r");
            });
        }

        public void FormatDocument(object selection, DocumentFormatOptions options)
        {
            options.Validate();
            dynamic r = selection;
            dynamic doc = r.Document;
            if ((int)r.StoryType != 1 || (bool)doc.ReadOnly || (int)doc.ProtectionType != -1)
                throw new InvalidOperationException("Chọn nội dung chính trong tài liệu có quyền chỉnh sửa.");

            if (options.WholeDocument) r = doc.Content.Duplicate;
            else if (r.Start == r.End) throw new InvalidOperationException("Hãy chọn các đoạn cần định dạng hoặc chọn Toàn bộ tài liệu.");

            const float ptPerCm = 28.3464567f;
            if (options.ApplyMargins)
            {
                foreach (dynamic section in doc.Sections)
                {
                    dynamic ps = section.PageSetup;
                    if ((options.LeftCm + options.RightCm) * ptPerCm > (double)ps.PageWidth - 72 ||
                        (options.TopCm + options.BottomCm) * ptPerCm > (double)ps.PageHeight - 72)
                        throw new InvalidOperationException("Lề quá lớn so với khổ giấy hiện tại.");
                }
            }

            bool started = false, changed = false;
            try
            {
                _app.UndoRecord.StartCustomRecord("Tiện ích Word - định dạng tài liệu");
                started = true;
                r.Font.Name = options.Font;
                changed = true;
                r.Font.Size = options.Size;
                r.ParagraphFormat.LineSpacingRule = 5;
                r.ParagraphFormat.LineSpacing = 12f * options.LineSpacing;
                r.ParagraphFormat.FirstLineIndent = options.IndentCm * ptPerCm;

                if (options.ApplyMargins)
                {
                    foreach (dynamic section in doc.Sections)
                    {
                        dynamic ps = section.PageSetup;
                        ps.LeftMargin = options.LeftCm * ptPerCm;
                        ps.RightMargin = options.RightCm * ptPerCm;
                        ps.TopMargin = options.TopCm * ptPerCm;
                        ps.BottomMargin = options.BottomCm * ptPerCm;
                    }
                }
            }
            catch
            {
                if (started) { _app.UndoRecord.EndCustomRecord(); started = false; }
                if (changed) doc.Undo(1);
                throw;
            }
            finally
            {
                if (started) _app.UndoRecord.EndCustomRecord();
            }
        }

        sealed class Segment { public int TextStart, Length, Position; }

        void MapSegments(dynamic document, int start, int end, List<Segment> segments, StringBuilder text, Action<int, int, string> tick)
        {
            tick(text.Length, end - start, "Đang xác định vùng văn bản");
            dynamic part = document.Range(start, end);
            string value = (string)part.Text ?? "";
            if (value.Length == 0) return;
            if (end - start == value.Length)
            {
                segments.Add(new Segment { TextStart = text.Length, Length = value.Length, Position = start });
                text.Append(value);
                return;
            }
            if (end - start <= 1)
                throw new InvalidOperationException("Không xác định được vị trí chữ an toàn. Hãy chọn một đoạn nhỏ hơn.");
            int middle = start + (end - start) / 2;
            MapSegments(document, start, middle, segments, text, tick);
            MapSegments(document, middle, end, segments, text, tick);
        }

        public void ApplyPlan(object range, TextPlan plan, bool unicodeFont)
        {
            dynamic r = range;
            Validate(range, true);
            if ((string)r.Text != plan.Original)
                throw new InvalidOperationException("Vùng chọn đã thay đổi. Hãy chọn lại.");
            if ((bool)r.Document.TrackRevisions || (int)r.Revisions.Count > 0)
                throw new InvalidOperationException("Vùng chọn có Theo dõi thay đổi (Track Changes). Hãy tắt theo dõi trước khi làm sạch hoặc đổi bảng mã.");
            if (plan.Stages.Count == 0 && !unicodeFont) return;

            ProgressDialog progress = null;
            var timer = Stopwatch.StartNew();
            bool changed = false;
            int done = 0;
            int total = plan.Stages.Sum(s => s.Count);

            Action<int, int, string> tick = (n, count, phase) =>
            {
                WorkProgress?.Invoke(n, count);
                if (CancelRequested != null && CancelRequested()) throw new OperationCanceledException();
                if (progress != null && timer.ElapsedMilliseconds >= 100)
                {
                    progress.ReportProgress(n, count, phase + " (" + n.ToString("N0") + " / " + count.ToString("N0") + ")");
                    Application.DoEvents();
                    timer.Restart();
                }
                if (progress != null && progress.Cancelled) throw new OperationCanceledException();
            };

            Action work = () =>
            {
                bool screen = _app.ScreenUpdating;
                try
                {
                    _app.ScreenUpdating = false;
                    Edit(range, "Tiện ích Word - chuẩn hóa / chuyển mã", () =>
                    {
                        foreach (var stage in plan.Stages)
                        {
                            int stageStart = r.Start, stageEnd = r.End, delta = 0;
                            string before = (string)r.Text;
                            var segments = new List<Segment>();
                            var text = new StringBuilder();
                            MapSegments(r.Document, stageStart, stageEnd, segments, text, tick);
                            if (text.ToString() != before)
                                throw new InvalidOperationException("Không xác định được vùng chữ an toàn. Đã hủy lượt sửa.");

                            foreach (var e in stage.OrderByDescending(x => x.Start))
                            {
                                tick(done, total, "Đang áp dụng thay đổi");
                                var parts = new List<object>();
                                int covered = 0;
                                foreach (var seg in segments)
                                {
                                    int first = Math.Max(e.Start, seg.TextStart);
                                    int last = Math.Min(e.Start + e.Length, seg.TextStart + seg.Length);
                                    if (first >= last) continue;
                                    parts.Add((object)r.Document.Range(seg.Position + first - seg.TextStart, seg.Position + last - seg.TextStart));
                                    covered += last - first;
                                }
                                if (covered != e.Length)
                                    throw new InvalidOperationException("Vùng sửa không khớp văn bản. Đã hủy lượt sửa.");

                                for (int i = parts.Count - 1; i >= 0; i--)
                                {
                                    dynamic part = parts[i];
                                    int oldLength = part.End - part.Start;
                                    part.Text = i == 0 ? e.Value : "";
                                    changed = true;
                                    delta += (int)part.End - (int)part.Start - oldLength;
                                }
                                done++;
                            }
                            r.SetRange(stageStart, stageEnd + delta);
                        }
                        tick(done, total, "Đang kiểm tra kết quả");
                        if ((string)r.Text != plan.Result)
                            throw new InvalidOperationException("Kết quả không khớp bản xem trước. Đã hủy và hoàn tác.");
                        if (unicodeFont) { r.Font.Name = "Times New Roman"; changed = true; }
                    });
                }
                catch
                {
                    if (changed) r.Document.Undo(1);
                    throw;
                }
                finally
                {
                    _app.ScreenUpdating = screen;
                }
            };

            try
            {
                if (ShowWorkProgress)
                {
                    progress = new ProgressDialog(OfficeHostKind.Word, "Đang xử lý văn bản", "Đang chuẩn bị...");
                    progress.RunModal(OwnerWindow(), _ => work());
                }
                else
                {
                    work();
                }
            }
            finally
            {
                progress?.Dispose();
            }
        }
    }
}
