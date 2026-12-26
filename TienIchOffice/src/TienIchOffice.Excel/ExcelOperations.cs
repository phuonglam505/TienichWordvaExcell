using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using TienIchOffice.Core;
using TienIchOffice.Core.Codes;
using TienIchOffice.Core.Lookup;
using TienIchOffice.Core.Text;
using TienIchOffice.Core.Translation;
using TienIchOffice.Core.UI;

namespace TienIchExcel
{
    public static class ExcelOperations
    {
        public static dynamic GetSelectionRange(dynamic app, int extraRightCols = 0, bool singleColumn = true, int maxCells = 10000)
        {
            object selObj = app.Selection;
            if (selObj == null) throw new InvalidOperationException("Hãy chọn vùng ô trước khi thực hiện.");

            dynamic sel = selObj;
            int areaCount;
            try { areaCount = (int)sel.Areas.Count; }
            catch { throw new InvalidOperationException("Vùng đang chọn không phải là vùng ô Excel."); }

            if (areaCount != 1)
                throw new InvalidOperationException("Hãy chọn một vùng ô liên tục duy nhất.");

            long count = Convert.ToInt64(sel.CountLarge);
            if (count > maxCells)
                throw new InvalidOperationException("Mỗi lần chỉ xử lý tối đa " + maxCells.ToString("N0") + " ô.");

            if (singleColumn && (int)sel.Columns.Count != 1)
                throw new InvalidOperationException("Hãy chọn dữ liệu trong đúng 1 cột liên tục.");

            var prefs = ExcelAddIn.Preferences;
            if (prefs.ShouldWarn((int)Math.Min(int.MaxValue, count)))
            {
                if (MessageBox.Show(ExcelAddIn.ExcelOwner(),
                    "Vùng chọn có " + count.ToString("N0") + " ô (vượt ngưỡng cảnh báo " + prefs.SelectionWarningLimit.ToString("N0") + "). Tiếp tục?",
                    "Xác nhận vùng chọn lớn", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                    throw new OperationCanceledException();
            }

            foreach (dynamic cell in sel.Cells)
            {
                if ((bool)cell.MergeCells)
                    throw new InvalidOperationException("Không hỗ trợ vùng có ô gộp (Merged Cells).");
            }

            if (extraRightCols > 0)
            {
                dynamic outRange = sel.Offset(0, sel.Columns.Count).Resize(sel.Rows.Count, extraRightCols);
                foreach (dynamic cell in outRange.Cells)
                {
                    if ((bool)cell.MergeCells)
                        throw new InvalidOperationException("Cột kết quả bên phải đang có ô gộp.");
                    object v = cell.Value2;
                    if (v != null && !string.IsNullOrEmpty(Convert.ToString(v)))
                        throw new InvalidOperationException("Hãy để trống " + extraRightCols + " cột ngay bên phải vùng chọn để ghi kết quả.");
                }
            }

            return sel;
        }

        public static void WriteTextCell(dynamic cell, string text)
        {
            cell.NumberFormat = "@";
            cell.Value2 = text ?? "";
        }

        public static void TransformTextInPlace(dynamic app, string mode, string title)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 0, singleColumn: false);
            ExcelUndoManager.BeginCells(sel, 0, title);
            bool oldScreen = app.ScreenUpdating;
            bool oldEvents = app.EnableEvents;
            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                foreach (dynamic cell in sel.Cells)
                {
                    object val = cell.Value2;
                    if (val == null) continue;
                    string s = Convert.ToString(val);
                    if (string.IsNullOrEmpty(s)) continue;
                    if ((bool)cell.HasFormula) continue;
                    bool cleanForCase = mode == "sentence" || mode == "title";
                    cell.Value2 = VietnameseTextTools.Transform(s, mode, cleanForCase);
                }
                ExcelUndoManager.CommitCells(app);
            }
            catch
            {
                ExcelUndoManager.CancelPending();
                throw;
            }
            finally
            {
                app.ScreenUpdating = oldScreen;
                app.EnableEvents = oldEvents;
            }
        }

        public static void SplitFullNames(dynamic app)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 2, singleColumn: true);
            ExcelUndoManager.BeginCells(sel, 2, "Tách họ tên");
            bool oldScreen = app.ScreenUpdating, oldEvents = app.EnableEvents;
            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                foreach (dynamic cell in sel.Cells)
                {
                    object val = cell.Value2;
                    if (val == null) continue;
                    string s = Convert.ToString(val);
                    if (string.IsNullOrWhiteSpace(s)) continue;
                    WriteTextCell(cell.Offset(0, 1), VietnameseTextTools.SplitSurnameAndMiddle(s));
                    WriteTextCell(cell.Offset(0, 2), VietnameseTextTools.SplitGivenName(s));
                }
                ExcelUndoManager.CommitCells(app);
            }
            catch { ExcelUndoManager.CancelPending(); throw; }
            finally { app.ScreenUpdating = oldScreen; app.EnableEvents = oldEvents; }
        }

        public static void ConvertNumbersToWords(dynamic app, bool english)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 1, singleColumn: true);
            string unit = ExcelAddIn.Preferences.NumberUnit;
            ExcelUndoManager.BeginCells(sel, 1, english ? "Đọc số tiếng Anh" : "Đọc số tiếng Việt");
            bool oldScreen = app.ScreenUpdating, oldEvents = app.EnableEvents;
            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                foreach (dynamic cell in sel.Cells)
                {
                    object val = cell.Value2;
                    if (val == null) continue;
                    long num;
                    if (val is double d)
                    {
                        if (Math.Abs(d) >= 1e15 || d != Math.Truncate(d)) continue;
                        num = (long)d;
                    }
                    else
                    {
                        string s = Convert.ToString(val);
                        if (string.IsNullOrWhiteSpace(s)) continue;
                        try { num = VietnameseNumberReader.ParseInteger(s); }
                        catch { continue; }
                    }
                    WriteTextCell(cell.Offset(0, 1), VietnameseNumberReader.Read(num, english, unit));
                }
                ExcelUndoManager.CommitCells(app);
            }
            catch { ExcelUndoManager.CancelPending(); throw; }
            finally { app.ScreenUpdating = oldScreen; app.EnableEvents = oldEvents; }
        }

        public static void AnalyzeCccd(dynamic app)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 3, singleColumn: true);
            ExcelUndoManager.BeginCells(sel, 3, "Phân tích CCCD");
            bool oldScreen = app.ScreenUpdating, oldEvents = app.EnableEvents;
            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                foreach (dynamic cell in sel.Cells)
                {
                    string s = CccdParser.Normalize(Convert.ToString(cell.Value2));
                    if (string.IsNullOrEmpty(s)) continue;
                    var info = CccdParser.Parse(s);
                    if (info.IsValid)
                    {
                        WriteTextCell(cell.Offset(0, 1), info.Gender);
                        cell.Offset(0, 2).Value2 = info.BirthYear ?? 0;
                        WriteTextCell(cell.Offset(0, 3), info.Province);
                    }
                    else
                    {
                        WriteTextCell(cell.Offset(0, 1), "CCCD không đúng cấu trúc 12 chữ số / mã tỉnh.");
                    }
                }
                ExcelUndoManager.CommitCells(app);
            }
            catch { ExcelUndoManager.CancelPending(); throw; }
            finally { app.ScreenUpdating = oldScreen; app.EnableEvents = oldEvents; }
        }

        public static void LookupMstBatch(dynamic app)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 2, singleColumn: true, maxCells: 100);
            var inputs = new List<(string Address, string Raw)>();
            foreach (dynamic cell in sel.Cells)
            {
                string raw = Convert.ToString(cell.Value2 ?? "").Trim();
                inputs.Add(((string)cell.Address(false, false), raw));
            }

            var results = new MstLookupResult[inputs.Count];
            using (var progress = new ProgressDialog(OfficeHostKind.Excel, "Đang tra cứu mã số thuế", "Đang kết nối Thongtincongty.vn / MaSoThue..."))
            {
                progress.RunAsyncModal(ExcelAddIn.ExcelOwner(), async dlg =>
                {
                    await Task.Yield();
                    for (int i = 0; i < inputs.Count; i++)
                    {
                        if (dlg.Cancelled) break;
                        string raw = inputs[i].Raw;
                        if (string.IsNullOrEmpty(raw)) continue;
                        dlg.ReportProgress(i, inputs.Count, "Đang tra MST " + (i + 1) + " / " + inputs.Count + ": " + raw);
                        results[i] = MstLookupService.Lookup(raw);
                    }
                    dlg.ReportProgress(inputs.Count, inputs.Count, "Đang ghi kết quả vào Excel...");
                });
            }

            ExcelUndoManager.BeginCells(sel, 2, "Tra cứu MST");
            bool oldScreen = app.ScreenUpdating, oldEvents = app.EnableEvents;
            int ok = 0, fail = 0;
            var sources = new HashSet<string>();
            var errors = new List<string>();
            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                int idx = 0;
                foreach (dynamic cell in sel.Cells)
                {
                    var r = results[idx];
                    if (r != null)
                    {
                        if (r.Success)
                        {
                            WriteTextCell(cell.Offset(0, 1), r.Company);
                            WriteTextCell(cell.Offset(0, 2), r.Address);
                            if (!string.IsNullOrEmpty(r.Source)) sources.Add(r.Source);
                            ok++;
                        }
                        else
                        {
                            fail++;
                            if (errors.Count < 5)
                                errors.Add(inputs[idx].Address + " (" + inputs[idx].Raw + "): " + r.Reason);
                        }
                    }
                    idx++;
                }
                ExcelUndoManager.CommitCells(app);
            }
            catch { ExcelUndoManager.CancelPending(); throw; }
            finally { app.ScreenUpdating = oldScreen; app.EnableEvents = oldEvents; }

            string summary = "Đã tra thành công: " + ok + " MST." + (fail > 0 ? " Chưa tra được: " + fail + " MST (để trống để thử lại)." : "");
            if (sources.Count > 0) summary += Environment.NewLine + "Nguồn: " + string.Join(", ", sources);
            if (errors.Count > 0) summary += Environment.NewLine + Environment.NewLine + string.Join(Environment.NewLine, errors);
            MessageBox.Show(ExcelAddIn.ExcelOwner(), summary, "Kết quả tra cứu MST", MessageBoxButtons.OK,
                fail > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        public static void ConvertAddressReport(dynamic app)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 0, singleColumn: true, maxCells: 1000);
            int rows = (int)sel.Cells.Count;
            var data = new object[rows, 6];
            int i = 0;
            foreach (dynamic cell in sel.Cells)
            {
                string raw = Convert.ToString(cell.Value2 ?? "");
                var res = AddressConverter.Resolve(raw);
                data[i, 0] = raw;
                data[i, 1] = res.NewAddress;
                data[i, 2] = res.Status;
                data[i, 3] = res.Candidates;
                data[i, 4] = res.Legal;
                data[i, 5] = (string)cell.Address(true, true, 1, true);
                i++;
            }

            bool oldScreen = app.ScreenUpdating;
            dynamic book = null;
            try
            {
                app.ScreenUpdating = false;
                book = app.Workbooks.Add(-4167); // xlWBATWorksheet
                dynamic ws = book.Worksheets[1];
                ws.Name = "Địa chỉ mới";

                ws.Range["A1:F1"].Merge();
                ws.Range["A1"].Value2 = "CHUYỂN ĐỊA CHỈ HÀNH CHÍNH CŨ → MỚI";
                ws.Range["A1"].Font.Size = 15;
                ws.Range["A1"].Font.Bold = true;

                ws.Range["A2:F2"].Merge();
                ws.Range["A2"].Value2 = "Nguồn: Cục Thống kê (lịch sử 2024–2025), NQ1191 và tinhthanhpho.com (CC BY 4.0, bản 2026.10.8) | Chỉ tự đổi khi đủ căn cứ";
                ws.Hyperlinks.Add(ws.Range["A2"], "https://danhmuchanhchinh.nso.gov.vn/Doi_Chieu_Moi.aspx");

                ws.Range["A3:F3"].Merge();
                ws.Range["A3"].Value2 = "Chỉ điền địa chỉ mới khi khớp một xã cũ và sáp nhập toàn bộ. Dòng cần kiểm tra để trống kết quả; xem gợi ý và nghị quyết.";

                ws.Range["A5"].Value2 = "Địa chỉ cũ";
                ws.Range["B5"].Value2 = "Địa chỉ mới";
                ws.Range["C5"].Value2 = "Trạng thái";
                ws.Range["D5"].Value2 = "Xã/phường, tỉnh/thành mới có thể tương ứng";
                ws.Range["E5"].Value2 = "Nghị quyết theo nguồn dữ liệu";
                ws.Range["F5"].Value2 = "Ô nguồn";

                dynamic body = ws.Range["A6"].Resize(rows, 6);
                body.NumberFormat = "@";
                body.Value2 = data;
                body.WrapText = true;
                body.VerticalAlignment = -4160; // xlTop

                ws.Columns["A:B"].ColumnWidth = 54;
                ws.Columns["C:D"].ColumnWidth = 44;
                ws.Columns["E:F"].ColumnWidth = 28;
                ws.Range["A1:F3"].WrapText = true;
                ws.Rows["1:3"].RowHeight = 28;
                ws.Range["A5:F5"].Font.Bold = true;
                ws.Range["A5:F5"].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(24, 106, 59));
                ws.Range["A5:F5"].Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);
                ws.Range["A5:F5"].WrapText = true;
                ws.Rows[5].RowHeight = 30;
                ws.Range["A5"].Resize(rows + 1, 6).AutoFilter();
                body.Rows.AutoFit();

                book.Activate();
                ws.Activate();
                ws.Range["A6"].Select();
                app.ActiveWindow.FreezePanes = true;
            }
            catch
            {
                try { if (book != null) book.Close(false); } catch { }
                throw;
            }
            finally
            {
                app.ScreenUpdating = oldScreen;
            }
        }

        public static void InsertImageIntoCell(dynamic cell, byte[] bytes, OfficeImage info, string kind)
        {
            string tempFile = Path.Combine(Path.GetTempPath(), "TienIchExcel-" + Guid.NewGuid().ToString("N") + info.Extension);
            string fallbackFile = null;
            File.WriteAllBytes(tempFile, bytes);
            try
            {
                dynamic ws = cell.Worksheet;
                double left = Convert.ToDouble(cell.Left) + 2;
                double top = Convert.ToDouble(cell.Top) + 2;
                double targetHeight = kind == "vietqr" || kind == "qr" ? 130.0 : 54.0;
                double ratio = info.Height > 0 ? (double)info.Width / info.Height : 1.0;
                double targetWidth = targetHeight * ratio;

                if (Convert.ToDouble(cell.RowHeight) < targetHeight + 6)
                    cell.RowHeight = Math.Min(409, targetHeight + 6);

                dynamic shape;
                try
                {
                    shape = ws.Shapes.AddPicture(tempFile, 0, -1, (float)left, (float)top, (float)targetWidth, (float)targetHeight);
                }
                catch when (info.IsSvg)
                {
                    fallbackFile = Path.Combine(Path.GetTempPath(), "TienIchExcel-" + Guid.NewGuid().ToString("N") + ".png");
                    File.WriteAllBytes(fallbackFile, OfficeImage.EnsurePngBytes(bytes, info, 2f));
                    shape = ws.Shapes.AddPicture(fallbackFile, 0, -1, (float)left, (float)top, (float)targetWidth, (float)targetHeight);
                }
                shape.LockAspectRatio = -1;
                shape.Placement = 1; // xlMoveAndSize
                shape.AlternativeText = "TienIchExcel:4:" + kind;
            }
            finally
            {
                try { File.Delete(tempFile); } catch { }
                try { if (fallbackFile != null) File.Delete(fallbackFile); } catch { }
            }
        }

        public static void GenerateCodesForSelection(dynamic app, string kind)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 1, singleColumn: true, maxCells: 50);
            var inputs = new List<string>();
            foreach (dynamic cell in sel.Cells)
                inputs.Add(Convert.ToString(cell.Value2 ?? "").Trim());

            int nonEmpty = inputs.Count(s => !string.IsNullOrEmpty(s));
            if (nonEmpty == 0)
                throw new InvalidOperationException("Không có ô nào chứa dữ liệu để tạo mã.");

            var images = new (byte[] Bytes, OfficeImage Info)[inputs.Count];
            using (var progress = new ProgressDialog(OfficeHostKind.Excel, "Đang tạo mã " + kind.ToUpperInvariant(), "Đang tải ảnh mã..."))
            {
                progress.RunAsyncModal(ExcelAddIn.ExcelOwner(), async dlg =>
                {
                    await Task.Yield();
                    int done = 0;
                    for (int i = 0; i < inputs.Count; i++)
                    {
                        if (dlg.Cancelled) throw new OperationCanceledException();
                        if (string.IsNullOrEmpty(inputs[i])) continue;
                        dlg.ReportProgress(done, nonEmpty, "Đang tạo mã " + (done + 1) + " / " + nonEmpty + "...");
                        string url = CodeService.BuildCodeUrl(kind, inputs[i]);
                        byte[] bytes = CodeService.DownloadImage(url, out OfficeImage info);
                        images[i] = (bytes, info);
                        done++;
                    }
                    dlg.ReportProgress(nonEmpty, nonEmpty, "Đang chèn ảnh mã vào Excel...");
                });
            }

            bool oldScreen = app.ScreenUpdating;
            try
            {
                app.ScreenUpdating = false;
                int idx = 0;
                foreach (dynamic cell in sel.Cells)
                {
                    if (images[idx].Bytes != null)
                        InsertImageIntoCell(cell.Offset(0, 1), images[idx].Bytes, images[idx].Info, kind);
                    idx++;
                }
            }
            finally
            {
                app.ScreenUpdating = oldScreen;
            }
        }

        public static int ClearCodeImages(dynamic app)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 0, singleColumn: false);
            dynamic ws = sel.Worksheet;
            int removed = 0;
            int count = (int)ws.Shapes.Count;
            for (int i = count; i >= 1; i--)
            {
                dynamic shape = ws.Shapes[i];
                string alt = Convert.ToString(shape.AlternativeText ?? "");
                if (!alt.StartsWith("TienIchExcel:", StringComparison.OrdinalIgnoreCase) &&
                    !alt.StartsWith("TienIchExcelCode:", StringComparison.OrdinalIgnoreCase))
                    continue;

                dynamic tl = shape.TopLeftCell;
                object inter = app.Intersect(tl, sel);
                if (inter != null)
                {
                    shape.Delete();
                    removed++;
                }
            }
            return removed;
        }

        public static void TranslateSelectionBatch(dynamic app)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 1, singleColumn: true, maxCells: 100);
            var prefs = ExcelAddIn.Preferences;
            var texts = new List<string>();
            int totalChars = 0;
            foreach (dynamic cell in sel.Cells)
            {
                string s = Convert.ToString(cell.Value2 ?? "");
                texts.Add(s);
                totalChars += s.Length;
            }

            if (totalChars == 0) throw new InvalidOperationException("Không có văn bản nào trong vùng chọn.");
            if (totalChars > 5000) throw new InvalidOperationException("Tổng số ký tự cần dịch vượt quá giới hạn 5.000 ký tự/lần.");

            var translated = new string[texts.Count];
            using (var progress = new ProgressDialog(OfficeHostKind.Excel, "Đang dịch ngôn ngữ", "Đang kết nối dịch vụ dịch..."))
            {
                progress.RunAsyncModal(ExcelAddIn.ExcelOwner(), async dlg =>
                {
                    await Task.Yield();
                    for (int i = 0; i < texts.Count; i++)
                    {
                        if (dlg.Cancelled) throw new OperationCanceledException();
                        if (string.IsNullOrWhiteSpace(texts[i])) { translated[i] = ""; continue; }
                        dlg.ReportProgress(i, texts.Count, "Đang dịch ô " + (i + 1) + " / " + texts.Count + " (" + prefs.TranslateSource + " → " + prefs.TranslateTarget + ")...");
                        translated[i] = TranslationService.Translate(
                            texts[i], prefs.TranslateSource, prefs.TranslateTarget,
                            prefs.TranslateProvider, prefs.TranslateEmail, maxChars: 5000,
                            isCancelled: () => dlg.Cancelled);
                    }
                    dlg.ReportProgress(texts.Count, texts.Count, "Đang ghi bản dịch vào Excel...");
                });
            }

            ExcelUndoManager.BeginCells(sel, 1, "Dịch ngôn ngữ");
            bool oldScreen = app.ScreenUpdating, oldEvents = app.EnableEvents;
            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                int idx = 0;
                foreach (dynamic cell in sel.Cells)
                {
                    if (!string.IsNullOrEmpty(translated[idx]))
                        WriteTextCell(cell.Offset(0, 1), translated[idx]);
                    idx++;
                }
                ExcelUndoManager.CommitCells(app);
            }
            catch { ExcelUndoManager.CancelPending(); throw; }
            finally { app.ScreenUpdating = oldScreen; app.EnableEvents = oldEvents; }
        }

        public static void ExportSelectionPdf(dynamic app)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 0, singleColumn: false, maxCells: 500000);
            dynamic ws = sel.Worksheet;
            EnsureSingleSheetSelected(ws);

            string folder = Convert.ToString(ws.Parent.Path ?? "");
            if (string.IsNullOrEmpty(folder) || folder.Contains("://"))
                folder = Convert.ToString(app.DefaultFilePath ?? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));

            string safeName = string.Join("_", (Convert.ToString(ws.Name) + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss")).Split(Path.GetInvalidFileNameChars()));
            string targetPath;
            using (var dlg = new SaveFileDialog
            {
                Title = "Lưu PDF vùng đã chọn",
                Filter = "PDF (*.pdf)|*.pdf",
                InitialDirectory = Directory.Exists(folder) ? folder : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                FileName = safeName + ".pdf",
                OverwritePrompt = true
            })
            {
                if (dlg.ShowDialog(ExcelAddIn.ExcelOwner()) != DialogResult.OK) return;
                targetPath = dlg.FileName;
            }

            bool wasSaved = ws.Parent.Saved;
            bool oldScreen = app.ScreenUpdating, oldEvents = app.EnableEvents;
            dynamic ps = ws.PageSetup;
            string oldArea = Convert.ToString(ps.PrintArea);
            object oldZoom = ps.Zoom, oldWide = ps.FitToPagesWide, oldTall = ps.FitToPagesTall;
            string oldTitleRows = Convert.ToString(ps.PrintTitleRows), oldTitleCols = Convert.ToString(ps.PrintTitleColumns);

            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                ps.PrintArea = (string)sel.Address;
                ps.PrintTitleRows = "";
                ps.PrintTitleColumns = "";
                ps.Zoom = false;
                ps.FitToPagesWide = 1;
                ps.FitToPagesTall = false;

                ws.ExportAsFixedFormat(0, targetPath, 0, true, false, Type.Missing, Type.Missing, true);
            }
            finally
            {
                try
                {
                    ps.PrintArea = oldArea;
                    ps.FitToPagesWide = oldWide;
                    ps.FitToPagesTall = oldTall;
                    ps.Zoom = oldZoom;
                    ps.PrintTitleRows = oldTitleRows;
                    ps.PrintTitleColumns = oldTitleCols;
                    if (wasSaved) ws.Parent.Saved = true;
                }
                catch { }
                app.ScreenUpdating = oldScreen;
                app.EnableEvents = oldEvents;
            }
        }

        public static void PreviewPrintSelection(dynamic app)
        {
            dynamic sel = GetSelectionRange(app, extraRightCols: 0, singleColumn: false, maxCells: 500000);
            dynamic ws = sel.Worksheet;
            EnsureSingleSheetSelected(ws);

            bool wasSaved = ws.Parent.Saved;
            bool oldEvents = app.EnableEvents;
            dynamic ps = ws.PageSetup;
            string oldArea = Convert.ToString(ps.PrintArea);
            object oldZoom = ps.Zoom, oldWide = ps.FitToPagesWide, oldTall = ps.FitToPagesTall;
            string oldTitleRows = Convert.ToString(ps.PrintTitleRows), oldTitleCols = Convert.ToString(ps.PrintTitleColumns);

            try
            {
                app.EnableEvents = false;
                ps.PrintArea = (string)sel.Address;
                ps.PrintTitleRows = "";
                ps.PrintTitleColumns = "";
                ps.Zoom = false;
                ps.FitToPagesWide = 1;
                ps.FitToPagesTall = false;
                app.ScreenUpdating = true;
                ws.PrintPreview(false);
            }
            finally
            {
                try
                {
                    ps.PrintArea = oldArea;
                    ps.FitToPagesWide = oldWide;
                    ps.FitToPagesTall = oldTall;
                    ps.Zoom = oldZoom;
                    ps.PrintTitleRows = oldTitleRows;
                    ps.PrintTitleColumns = oldTitleCols;
                    if (wasSaved) ws.Parent.Saved = true;
                }
                catch { }
                app.EnableEvents = oldEvents;
            }
        }

        static void EnsureSingleSheetSelected(dynamic ws)
        {
            foreach (dynamic win in ws.Parent.Windows)
            {
                if ((int)win.SelectedSheets.Count > 1)
                {
                    foreach (dynamic s in win.SelectedSheets)
                        if ((string)s.Name == (string)ws.Name)
                            throw new InvalidOperationException("Đang chọn nhóm nhiều sheet. Hãy chọn riêng 1 sheet trước khi xuất PDF / in.");
                }
            }
        }
    }
}
