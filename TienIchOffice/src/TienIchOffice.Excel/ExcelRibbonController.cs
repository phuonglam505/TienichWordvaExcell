using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using TienIchOffice.Core;
using TienIchOffice.Core.Reliability;
using TienIchOffice.Core.UI;

namespace TienIchExcel
{
    [ComVisible(true)]
    public sealed class ExcelRibbonController : ExcelRibbon
    {
        // Manual constructor prevents Excel-DNA from auto-loading the COM Ribbon on WPS Spreadsheets.
        // ExcelAddIn.AutoOpen() loads it explicitly only when running inside Microsoft Excel.
        internal ExcelRibbonController(bool manualLoad) { }

        IRibbonUI _ribbon;
        readonly Dictionary<string, Bitmap> _iconCache = new Dictionary<string, Bitmap>(StringComparer.OrdinalIgnoreCase);

        public override string GetCustomUI(string ribbonId)
        {
            using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("TienIchExcel.ribbon.xml"))
            using (var reader = new StreamReader(stream, Encoding.UTF8))
                return reader.ReadToEnd();
        }

        public void Ribbon_Load(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
            ExcelAddIn.UpdateBadgeChanged += () => { try { _ribbon?.InvalidateControl("btnCheckUpdates"); } catch { } };
        }

        public string Ribbon_UpdateLabel(IRibbonControl control) => ExcelAddIn.HasNewUpdate ? "Có bản mới!" : "Cập nhật";

        public Bitmap LoadRibbonImage(string imageId)
        {
            if (string.IsNullOrEmpty(imageId)) return null;
            if (_iconCache.TryGetValue(imageId, out Bitmap cached)) return cached;
            try
            {
                using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("TienIchExcel.icons." + imageId + ".png"))
                {
                    if (stream == null) return null;
                    var bmp = new Bitmap(stream);
                    _iconCache[imageId] = bmp;
                    return bmp;
                }
            }
            catch
            {
                return null;
            }
        }

        dynamic App => ExcelDnaUtil.Application;

        void Run(Action action)
        {
            try
            {
                action();
            }
            catch (OperationCanceledException) { }
            catch (Exception ex)
            {
                HealthLogger.LogError(OfficeHostKind.Excel, ex);
                MessageBox.Show(ExcelAddIn.ExcelOwner(), ex.Message, AppInfo.ProductTitle(OfficeHostKind.Excel), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public bool Ribbon_UnitPressed(IRibbonControl control)
        {
            return string.Equals(ExcelAddIn.Preferences.NumberUnit, control.Tag, StringComparison.OrdinalIgnoreCase);
        }

        public void Ribbon_SetUnit(IRibbonControl control, bool pressed)
        {
            Run(() =>
            {
                ExcelAddIn.Preferences.NumberUnit = control.Tag;
                ExcelAddIn.Preferences.Save(OfficeHostKind.Excel);
                _ribbon?.Invalidate();
            });
        }

        public void Ribbon_NumToWordsVN(IRibbonControl control) => Run(() => ExcelOperations.ConvertNumbersToWords(App, english: false));
        public void Ribbon_NumToWordsEN(IRibbonControl control) => Run(() => ExcelOperations.ConvertNumbersToWords(App, english: true));

        public void Ribbon_ViewRates(IRibbonControl control) => Run(() =>
        {
            using (var form = new CurrencyViewerForm())
                form.ShowDialog(ExcelAddIn.ExcelOwner());
        });

        public void Ribbon_InHoa(IRibbonControl control) => Run(() => ExcelOperations.TransformTextInPlace(App, "upper", "CHỮ HOA"));
        public void Ribbon_InThuong(IRibbonControl control) => Run(() => ExcelOperations.TransformTextInPlace(App, "lower", "chữ thường"));
        public void Ribbon_SentenceCase(IRibbonControl control) => Run(() => ExcelOperations.TransformTextInPlace(App, "sentence", "Hoa đầu câu"));
        public void Ribbon_DauMoiTu(IRibbonControl control) => Run(() => ExcelOperations.TransformTextInPlace(App, "title", "Hoa đầu từ"));
        public void Ribbon_XoaDauTV(IRibbonControl control) => Run(() => ExcelOperations.TransformTextInPlace(App, "strip", "Xóa dấu tiếng Việt"));
        public void Ribbon_CleanText(IRibbonControl control) => Run(() => ExcelOperations.TransformTextInPlace(App, "clean", "Làm sạch văn bản"));
        public void Ribbon_TachHoTen(IRibbonControl control) => Run(() => ExcelOperations.SplitFullNames(App));

        public void Ribbon_LookupMST(IRibbonControl control) => Run(() => ExcelOperations.LookupMstBatch(App));
        public void Ribbon_CheckCCCD(IRibbonControl control) => Run(() => ExcelOperations.AnalyzeCccd(App));
        public void Ribbon_ConvertAddress(IRibbonControl control) => Run(() => ExcelOperations.ConvertAddressReport(App));

        public void Ribbon_VietQR(IRibbonControl control) => Run(() =>
        {
            dynamic cell = App.ActiveCell;
            if (cell == null) throw new InvalidOperationException("Hãy chọn một ô Excel để chèn ảnh VietQR.");
            using (var form = new VietQrForm(OfficeHostKind.Excel, ExcelAddIn.Preferences, (bytes, info) => ExcelOperations.InsertImageIntoCell(cell, bytes, info, "vietqr")))
                form.ShowDialog(ExcelAddIn.ExcelOwner());
        });

        public void Ribbon_Code128(IRibbonControl control) => Run(() => ExcelOperations.GenerateCodesForSelection(App, "code128"));
        public void Ribbon_Code39(IRibbonControl control) => Run(() => ExcelOperations.GenerateCodesForSelection(App, "code39"));
        public void Ribbon_EAN13(IRibbonControl control) => Run(() => ExcelOperations.GenerateCodesForSelection(App, "ean13"));
        public void Ribbon_QRCode(IRibbonControl control) => Run(() => ExcelOperations.GenerateCodesForSelection(App, "qr"));

        public void Ribbon_ClearBarcodes(IRibbonControl control) => Run(() =>
        {
            int count = ExcelOperations.ClearCodeImages(App);
            MessageBox.Show(ExcelAddIn.ExcelOwner(), "Đã xóa " + count + " ảnh mã do tiện ích tạo trong vùng chọn.", "Xóa mã", MessageBoxButtons.OK, MessageBoxIcon.Information);
        });

        public void Ribbon_TranslateSelection(IRibbonControl control) => Run(() => ExcelOperations.TranslateSelectionBatch(App));

        public void Ribbon_TranslationSettings(IRibbonControl control) => Run(() =>
        {
            using (var form = new TranslationSettingsForm(OfficeHostKind.Excel, ExcelAddIn.Preferences))
                form.ShowDialog(ExcelAddIn.ExcelOwner());
        });

        public void Ribbon_CompareTables(IRibbonControl control) => Run(() =>
        {
            using (var form = new CompareTablesForm(App))
                form.ShowDialog(ExcelAddIn.ExcelOwner());
        });

        public void Ribbon_ExportSelectionPDF(IRibbonControl control) => Run(() => ExcelOperations.ExportSelectionPdf(App));
        public void Ribbon_PrintSelection(IRibbonControl control) => Run(() => ExcelOperations.PreviewPrintSelection(App));

        public void Ribbon_Undo(IRibbonControl control) => Run(() =>
        {
            string msg = ExcelUndoManager.UndoLast(App);
            MessageBox.Show(ExcelAddIn.ExcelOwner(), msg, "Hoàn tác", MessageBoxButtons.OK, MessageBoxIcon.Information);
        });

        public void Ribbon_Health(IRibbonControl control) => Run(() =>
        {
            string diag = "TienIchExcel " + AppInfo.DisplayVersion + " (Excel-DNA XLL) | Undo history=" + ExcelUndoManager.Count;
            using (var form = new HealthForm(OfficeHostKind.Excel, diag))
                form.ShowDialog(ExcelAddIn.ExcelOwner());
        });

        public void Ribbon_GeneralSettings(IRibbonControl control) => Run(() =>
        {
            using (var form = new GeneralSettingsForm(OfficeHostKind.Excel, ExcelAddIn.Preferences))
                form.ShowDialog(ExcelAddIn.ExcelOwner());
        });

        public void Ribbon_CheckUpdates(IRibbonControl control) => Run(() =>
        {
            using (var form = new UpdateDialog(OfficeHostKind.Excel, AppInfo.Version))
                form.ShowDialog(ExcelAddIn.ExcelOwner());
        });

        public void Ribbon_About(IRibbonControl control) => Run(() =>
        {
            using (var form = new AboutForm(OfficeHostKind.Excel, () => Ribbon_CheckUpdates(null)))
                form.ShowDialog(ExcelAddIn.ExcelOwner());
        });
    }
}
