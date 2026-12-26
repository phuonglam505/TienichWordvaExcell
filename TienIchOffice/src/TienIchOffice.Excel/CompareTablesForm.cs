using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using TienIchOffice.Core;
using TienIchOffice.Core.UI;

namespace TienIchExcel
{
    public sealed class CompareTablesForm : ModernForm
    {
        readonly dynamic _app;
        readonly RadioButton _rbKeyMode;
        readonly RadioButton _rbHighlightMode;
        readonly ComboBox _cbSheetA, _cbSheetB;
        readonly TextBox _txtRangeA, _txtRangeB;
        readonly NumericUpDown _numKeyA, _numKeyB, _numTolerance;
        readonly CheckBox _chkIgnoreCase, _chkTrim;
        readonly Label _lblStatus;

        public CompareTablesForm(dynamic app)
            : base(OfficeHostKind.Excel, "Đối chiếu hai bảng dữ liệu", "So sánh theo cột khóa (xuất báo cáo riêng) hoặc tô màu chênh lệch trực tiếp", 640, 515)
        {
            _app = app;

            var modeCard = ModernTheme.CreateCard(16, 12, 608, 68);
            ContentPanel.Controls.Add(modeCard);
            AddLabel(modeCard, "Chế độ đối chiếu:", 14, 10, 200, 20, bold: true);
            _rbKeyMode = new RadioButton { Text = "Đối chiếu theo cột khóa (xuất báo cáo riêng)", Left = 14, Top = 36, Width = 300, Checked = true };
            _rbHighlightMode = new RadioButton { Text = "Tô màu ô khác nhau (2 vùng cùng kích thước)", Left = 324, Top = 36, Width = 270 };
            modeCard.Controls.AddRange(new Control[] { _rbKeyMode, _rbHighlightMode });

            var rangeCard = ModernTheme.CreateCard(16, 92, 608, 162);
            ContentPanel.Controls.Add(rangeCard);

            AddLabel(rangeCard, "Bảng A (Sheet & Vùng ô):", 14, 14, 240, 20, bold: true);
            _cbSheetA = new ComboBox { Left = 14, Top = 38, Width = 200, DropDownStyle = ComboBoxStyle.DropDownList };
            _txtRangeA = new TextBox { Left = 224, Top = 38, Width = 210 };
            var btnPickA = ModernTheme.CreateSecondaryButton("Lấy vùng chọn", 145, 28);
            btnPickA.Left = 446; btnPickA.Top = 36;
            btnPickA.Click += (s, e) => FillFromSelection(_cbSheetA, _txtRangeA);
            rangeCard.Controls.AddRange(new Control[] { _cbSheetA, _txtRangeA, btnPickA });

            AddLabel(rangeCard, "Bảng B (Sheet & Vùng ô):", 14, 82, 240, 20, bold: true);
            _cbSheetB = new ComboBox { Left = 14, Top = 106, Width = 200, DropDownStyle = ComboBoxStyle.DropDownList };
            _txtRangeB = new TextBox { Left = 224, Top = 106, Width = 210 };
            var btnPickB = ModernTheme.CreateSecondaryButton("Lấy vùng chọn", 145, 28);
            btnPickB.Left = 446; btnPickB.Top = 104;
            btnPickB.Click += (s, e) => FillFromSelection(_cbSheetB, _txtRangeB);
            rangeCard.Controls.AddRange(new Control[] { _cbSheetB, _txtRangeB, btnPickB });

            var optCard = ModernTheme.CreateCard(16, 266, 608, 92);
            ContentPanel.Controls.Add(optCard);

            AddLabel(optCard, "Cột khóa A (thứ tự):", 14, 14, 140, 20);
            _numKeyA = new NumericUpDown { Left = 158, Top = 11, Width = 64, Minimum = 1, Maximum = 500, Value = 1 };
            AddLabel(optCard, "Cột khóa B:", 244, 14, 90, 20);
            _numKeyB = new NumericUpDown { Left = 336, Top = 11, Width = 64, Minimum = 1, Maximum = 500, Value = 1 };
            AddLabel(optCard, "Sai số số học:", 420, 14, 100, 20);
            _numTolerance = new NumericUpDown { Left = 524, Top = 11, Width = 68, DecimalPlaces = 4, Increment = 0.01m, Minimum = 0, Maximum = 1000000, Value = 0 };

            _chkIgnoreCase = new CheckBox { Text = "Không phân biệt HOA / thường", Left = 14, Top = 48, Width = 240, Checked = true };
            _chkTrim = new CheckBox { Text = "Bỏ khoảng trắng đầu / cuối khi so sánh", Left = 270, Top = 48, Width = 310, Checked = true };
            optCard.Controls.AddRange(new Control[] { _numKeyA, _numKeyB, _numTolerance, _chkIgnoreCase, _chkTrim });

            _rbKeyMode.CheckedChanged += (s, e) => { _numKeyA.Enabled = _numKeyB.Enabled = _rbKeyMode.Checked; };

            _lblStatus = AddLabel(FooterPanel, "Mẹo: Dùng nút Hoàn tác trên Ribbon nếu muốn gỡ màu đối chiếu.", 16, 18, 340, 22, muted: true);

            var btnRun = ModernTheme.CreatePrimaryButton("Bắt đầu đối chiếu", OfficeHostKind.Excel, 160);
            btnRun.Left = FooterPanel.Width - 284;
            btnRun.Top = 11;
            btnRun.Click += (s, e) => RunCompare();
            FooterPanel.Controls.Add(btnRun);
            AcceptButton = btnRun;

            var btnClose = ModernTheme.CreateSecondaryButton("Đóng", 104);
            btnClose.Left = FooterPanel.Width - 116;
            btnClose.Top = 11;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;

            LoadSheets();
        }

        void LoadSheets()
        {
            var names = new List<string>();
            dynamic wb = _app.ActiveWorkbook;
            if (wb != null)
            {
                foreach (dynamic ws in wb.Worksheets) names.Add((string)ws.Name);
            }
            _cbSheetA.Items.AddRange(names.ToArray());
            _cbSheetB.Items.AddRange(names.ToArray());
            if (names.Count > 0)
            {
                string active = (string)_app.ActiveSheet.Name;
                _cbSheetA.SelectedItem = active;
                _cbSheetB.SelectedIndex = names.Count > 1 ? (names.IndexOf(active) == 0 ? 1 : 0) : 0;
                try { _txtRangeA.Text = (string)_app.ActiveSheet.UsedRange.Address(false, false); } catch { _txtRangeA.Text = "A1:D20"; }
                try
                {
                    dynamic wsB = wb.Worksheets[(string)_cbSheetB.SelectedItem];
                    _txtRangeB.Text = (string)wsB.UsedRange.Address(false, false);
                }
                catch { _txtRangeB.Text = "A1:D20"; }
            }
        }

        void FillFromSelection(ComboBox cbSheet, TextBox txtRange)
        {
            try
            {
                dynamic sel = _app.Selection;
                cbSheet.SelectedItem = (string)sel.Worksheet.Name;
                txtRange.Text = (string)sel.Address(false, false);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Không đọc được vùng đang chọn: " + ex.Message, "Đối chiếu", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        void RunCompare()
        {
            try
            {
                dynamic wb = _app.ActiveWorkbook;
                if (wb == null) throw new InvalidOperationException("Chưa có sổ tính đang mở.");
                dynamic wsA = wb.Worksheets[(string)_cbSheetA.SelectedItem];
                dynamic wsB = wb.Worksheets[(string)_cbSheetB.SelectedItem];
                dynamic rA = wsA.Range[_txtRangeA.Text.Trim()];
                dynamic rB = wsB.Range[_txtRangeB.Text.Trim()];

                if (_rbHighlightMode.Checked)
                {
                    int diffs = CompareTablesEngine.HighlightDifferences(_app, rA, rB, _chkIgnoreCase.Checked, _chkTrim.Checked, (double)_numTolerance.Value);
                    MessageBox.Show(this, "Đã tô màu " + diffs + " cặp ô khác biệt. Bạn có thể bấm Hoàn tác trên Ribbon để khôi phục màu nền.", "Đối chiếu vùng ô", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DialogResult = DialogResult.OK;
                    Close();
                }
                else
                {
                    int kA = (int)_numKeyA.Value, kB = (int)_numKeyB.Value;
                    var pairs = CompareTablesEngine.AutoSuggestPairs(rA, rB, kA, kB);
                    string summary = CompareTablesEngine.CompareByKeyReport(_app, rA, rB, kA, kB, pairs, _chkIgnoreCase.Checked, _chkTrim.Checked, (double)_numTolerance.Value);
                    MessageBox.Show(this, summary, "Đối chiếu hai bảng", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DialogResult = DialogResult.OK;
                    Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Đối chiếu hai bảng", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
