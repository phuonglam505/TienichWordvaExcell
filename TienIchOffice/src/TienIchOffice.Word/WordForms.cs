using System;
using System.Drawing;
using System.Windows.Forms;
using TienIchOffice.Core;
using TienIchOffice.Core.Text;
using TienIchOffice.Core.UI;

namespace TienIchWord
{
    public sealed class NormalizeEncodingForm : ModernForm
    {
        readonly bool _encodingMode;
        readonly WordEngine _engine;
        readonly object _range;
        readonly string _original;
        readonly TextBox _txtPreview;
        readonly Label _lblSummary;
        readonly CheckBox _chkSpaces, _chkPunct, _chkBlank, _chkPdf, _chkUpper;
        readonly RadioButton _rbTcvn, _rbVni;
        TextPlan _currentPlan;

        public NormalizeEncodingForm(WordEngine engine, object range, bool encodingMode)
            : base(OfficeHostKind.Word,
                   encodingMode ? "Đổi bảng mã TCVN3 / VNI → Unicode" : "Chuẩn hóa văn bản",
                   encodingMode ? "Giữ nguyên định dạng, tự chuyển phông sang Times New Roman" : "Xem trước trực tiếp trước khi áp dụng • Ctrl+Z để hoàn tác",
                   700, 500, resizable: true)
        {
            _engine = engine;
            _range = range;
            _encodingMode = encodingMode;
            _original = (string)((dynamic)range).Text ?? "";

            var optCard = ModernTheme.CreateCard(16, 12, 668, encodingMode ? 96 : 112);
            optCard.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            ContentPanel.Controls.Add(optCard);

            if (encodingMode)
            {
                AddLabel(optCard, "Bảng mã nguồn (không tự đoán bảng mã):", 14, 10, 320, 20, bold: true);
                _rbTcvn = new RadioButton { Text = "TCVN3 (ABC / .VnTime, .VnArial...)", Left = 14, Top = 36, Width = 280, Checked = true };
                _rbVni = new RadioButton { Text = "VNI Windows (VNI-Times, VNI-Helve...)", Left = 310, Top = 36, Width = 320 };
                _chkUpper = new CheckBox { Text = "Nguồn là phông chữ HOA (.VnTimeH / .VnArialH)", Left = 14, Top = 64, Width = 420 };
                optCard.Controls.AddRange(new Control[] { _rbTcvn, _rbVni, _chkUpper });
                _rbTcvn.CheckedChanged += (s, e) => RefreshPreview();
                _rbVni.CheckedChanged += (s, e) => RefreshPreview();
                _chkUpper.CheckedChanged += (s, e) => RefreshPreview();
            }
            else
            {
                AddLabel(optCard, "Tùy chọn chuẩn hóa:", 14, 10, 260, 20, bold: true);
                _chkSpaces = new CheckBox { Text = "Bỏ khoảng trắng thừa / khoảng trắng ẩn", Left = 14, Top = 34, Width = 310, Checked = true };
                _chkPunct = new CheckBox { Text = "Chuẩn khoảng trắng quanh dấu câu (, ; : ! ?)", Left = 336, Top = 34, Width = 320, Checked = true };
                _chkBlank = new CheckBox { Text = "Gộp các dòng trống thừa liên tiếp", Left = 14, Top = 64, Width = 310, Checked = false };
                _chkPdf = new CheckBox { Text = "Nối dòng bị ngắt khi sao chép từ PDF", Left = 336, Top = 64, Width = 320, Checked = false };
                optCard.Controls.AddRange(new Control[] { _chkSpaces, _chkPunct, _chkBlank, _chkPdf });
                foreach (var chk in new[] { _chkSpaces, _chkPunct, _chkBlank, _chkPdf })
                    chk.CheckedChanged += (s, e) => RefreshPreview();
            }

            int previewTop = optCard.Bottom + 10;
            _lblSummary = AddLabel(ContentPanel, "Xem trước kết quả:", 16, previewTop, 668, 22, bold: true);

            _txtPreview = new TextBox
            {
                Left = 16,
                Top = previewTop + 26,
                Width = 668,
                Height = ContentPanel.ClientSize.Height - (previewTop + 42),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Both,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Times New Roman", 11f)
            };
            ContentPanel.Controls.Add(_txtPreview);

            var btnApply = ModernTheme.CreatePrimaryButton(encodingMode ? "Chuyển sang Unicode" : "Áp dụng vào tài liệu", OfficeHostKind.Word, 185);
            btnApply.Left = FooterPanel.Width - 314;
            btnApply.Top = 11;
            btnApply.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            btnApply.Click += (s, e) =>
            {
                try
                {
                    RefreshPreview();
                    if (_currentPlan == null) return;
                    _engine.ShowWorkProgress = true;
                    _engine.ApplyPlan(_range, _currentPlan, unicodeFont: _encodingMode);
                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch (OperationCanceledException)
                {
                    MessageBox.Show(this, "Đã dừng và hoàn tác thay đổi.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };
            FooterPanel.Controls.Add(btnApply);
            AcceptButton = btnApply;

            var btnClose = ModernTheme.CreateSecondaryButton("Hủy", 110);
            btnClose.Left = FooterPanel.Width - 122;
            btnClose.Top = 11;
            btnClose.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;

            RefreshPreview();
        }

        void RefreshPreview()
        {
            try
            {
                _currentPlan = _encodingMode
                    ? UniKeyConverter.Convert(_original, _rbTcvn.Checked ? "tcvn" : "vni", _chkUpper.Checked)
                    : TextNormalization.Create(_original, _chkSpaces.Checked, _chkPunct.Checked, _chkBlank.Checked, _chkPdf.Checked);

                string preview = _currentPlan.Result.Replace("\r", Environment.NewLine);
                if (preview.Length > 12000) preview = preview.Substring(0, 12000) + Environment.NewLine + "... (đang hiển thị 12.000 ký tự đầu)";
                _txtPreview.Text = preview;

                int edits = 0;
                foreach (var st in _currentPlan.Stages) edits += st.Count;
                _lblSummary.Text = edits > 0
                    ? "Xem trước kết quả (" + edits.ToString("N0") + " điểm thay đổi trên " + _original.Length.ToString("N0") + " ký tự):"
                    : "Không có thay đổi văn bản nào với tùy chọn hiện tại.";
                _lblSummary.ForeColor = ModernTheme.TextPrimary;
            }
            catch (Exception ex)
            {
                _currentPlan = null;
                _txtPreview.Text = "";
                _lblSummary.Text = "Cảnh báo: " + ex.Message;
                _lblSummary.ForeColor = ModernTheme.WarningText;
            }
        }
    }

    public sealed class DocumentFormatForm : ModernForm
    {
        public DocumentFormatForm(WordEngine engine, object selection)
            : base(OfficeHostKind.Word, "Định dạng tài liệu hành chính", "Áp dụng nhanh phông chữ, giãn dòng, thụt đầu dòng và lề trang", 540, 465)
        {
            var card1 = ModernTheme.CreateCard(16, 14, 508, 170);
            ContentPanel.Controls.Add(card1);

            AddLabel(card1, "Phông chữ:", 14, 14, 150, 20, bold: true);
            var cbFont = new ComboBox { Left = 14, Top = 38, Width = 240 };
            cbFont.Items.AddRange(new object[] { "Times New Roman", "Arial", "Calibri", "Cambria", "Segoe UI" });
            cbFont.Text = "Times New Roman";
            card1.Controls.Add(cbFont);

            AddLabel(card1, "Cỡ chữ (pt):", 276, 14, 100, 20, bold: true);
            var numSize = new NumericUpDown { Left = 276, Top = 38, Width = 96, DecimalPlaces = 1, Minimum = 8, Maximum = 72, Value = 13m };
            card1.Controls.Add(numSize);

            AddLabel(card1, "Giãn dòng:", 392, 14, 100, 20, bold: true);
            var numLine = new NumericUpDown { Left = 392, Top = 38, Width = 96, DecimalPlaces = 2, Increment = 0.05m, Minimum = 1m, Maximum = 3m, Value = 1.5m };
            card1.Controls.Add(numLine);

            AddLabel(card1, "Thụt dòng đầu (cm):", 14, 78, 160, 20, bold: true);
            var numIndent = new NumericUpDown { Left = 14, Top = 102, Width = 120, DecimalPlaces = 2, Increment = 0.25m, Minimum = 0m, Maximum = 5m, Value = 1m };
            card1.Controls.Add(numIndent);

            var rbSelection = new RadioButton { Text = "Chỉ áp dụng vùng đang chọn", Left = 160, Top = 82, Width = 320, Checked = true };
            var rbWhole = new RadioButton { Text = "Áp dụng toàn bộ nội dung chính tài liệu", Left = 160, Top = 108, Width = 320 };
            card1.Controls.AddRange(new Control[] { rbSelection, rbWhole });

            AddLabel(card1, "Mẹo: Theo NĐ 30/2020/NĐ-CP: Times New Roman 13–14pt, lề Trái 3cm, Phải 1,5–2cm, Trên/Dưới 2cm.", 14, 138, 480, 26, muted: true);

            var card2 = ModernTheme.CreateCard(16, 196, 508, 104);
            ContentPanel.Controls.Add(card2);

            var chkMargins = new CheckBox { Text = "Đồng thời đặt lại lề trang (cm) cho tất cả Section", Left = 14, Top = 12, Width = 470, Font = ModernTheme.BoldFont };
            card2.Controls.Add(chkMargins);

            AddLabel(card2, "Trái:", 14, 48, 42, 20);
            var numLeft = new NumericUpDown { Left = 56, Top = 45, Width = 68, DecimalPlaces = 1, Increment = 0.5m, Minimum = 0.5m, Maximum = 8m, Value = 3m, Enabled = false };
            AddLabel(card2, "Phải:", 136, 48, 42, 20);
            var numRight = new NumericUpDown { Left = 180, Top = 45, Width = 68, DecimalPlaces = 1, Increment = 0.5m, Minimum = 0.5m, Maximum = 8m, Value = 2m, Enabled = false };
            AddLabel(card2, "Trên:", 262, 48, 42, 20);
            var numTop = new NumericUpDown { Left = 306, Top = 45, Width = 68, DecimalPlaces = 1, Increment = 0.5m, Minimum = 0.5m, Maximum = 8m, Value = 2m, Enabled = false };
            AddLabel(card2, "Dưới:", 384, 48, 42, 20);
            var numBottom = new NumericUpDown { Left = 428, Top = 45, Width = 68, DecimalPlaces = 1, Increment = 0.5m, Minimum = 0.5m, Maximum = 8m, Value = 2m, Enabled = false };
            card2.Controls.AddRange(new Control[] { numLeft, numRight, numTop, numBottom });
            chkMargins.CheckedChanged += (s, e) =>
            {
                bool on = chkMargins.Checked;
                numLeft.Enabled = numRight.Enabled = numTop.Enabled = numBottom.Enabled = on;
            };

            var btnApply = ModernTheme.CreatePrimaryButton("Áp dụng định dạng", OfficeHostKind.Word, 165);
            btnApply.Left = FooterPanel.Width - 294;
            btnApply.Top = 11;
            btnApply.Click += (s, e) =>
            {
                try
                {
                    var opt = new DocumentFormatOptions
                    {
                        Font = cbFont.Text.Trim(),
                        Size = (float)numSize.Value,
                        LineSpacing = (float)numLine.Value,
                        IndentCm = (float)numIndent.Value,
                        WholeDocument = rbWhole.Checked,
                        ApplyMargins = chkMargins.Checked,
                        LeftCm = (float)numLeft.Value,
                        RightCm = (float)numRight.Value,
                        TopCm = (float)numTop.Value,
                        BottomCm = (float)numBottom.Value
                    };
                    engine.FormatDocument(selection, opt);
                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, ex.Message, "Định dạng tài liệu", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };
            FooterPanel.Controls.Add(btnApply);
            AcceptButton = btnApply;

            var btnClose = ModernTheme.CreateSecondaryButton("Hủy", 110);
            btnClose.Left = FooterPanel.Width - 122;
            btnClose.Top = 11;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;
        }
    }
}
