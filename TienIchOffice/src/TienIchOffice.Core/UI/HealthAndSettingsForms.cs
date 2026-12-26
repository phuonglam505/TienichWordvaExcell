using System;
using System.IO;
using System.Text;
using System.Windows.Forms;
using TienIchOffice.Core.Reliability;

namespace TienIchOffice.Core.UI
{
    public sealed class HealthForm : ModernForm
    {
        public HealthForm(OfficeHostKind host, string diagnosticsSummary)
            : base(host, "Kiểm tra tình trạng add-in", "Chẩn đoán kết nối và nhật ký mã lỗi kỹ thuật", 660, 460, resizable: true)
        {
            string report = HealthLogger.BuildReport(host, diagnosticsSummary);
            var box = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Both,
                Font = ModernTheme.MonoFont,
                BackColor = System.Drawing.Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Text = report
            };
            ContentPanel.Controls.Add(box);

            var btnExport = ModernTheme.CreatePrimaryButton("Xuất nhật ký (.txt)", host, 165);
            btnExport.Left = 16;
            btnExport.Top = 11;
            btnExport.Click += (s, e) =>
            {
                string defaultName = host == OfficeHostKind.Excel ? "TienIchExcel-chan-doan.txt" : "TienIchWord-chan-doan.txt";
                using (var dlg = new SaveFileDialog { Filter = "Text (*.txt)|*.txt", FileName = defaultName })
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        try
                        {
                            File.WriteAllText(dlg.FileName, box.Text, Encoding.UTF8);
                            MessageBox.Show(this, "Đã xuất nhật ký chẩn đoán.", "Kiểm tra add-in", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(this, ex.Message, "Lỗi xuất nhật ký", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }
                }
            };
            FooterPanel.Controls.Add(btnExport);

            var btnCopy = ModernTheme.CreateSecondaryButton("Sao chép", 110);
            btnCopy.Left = 192;
            btnCopy.Top = 11;
            btnCopy.Click += (s, e) =>
            {
                try { Clipboard.SetText(box.Text); }
                catch { }
            };
            FooterPanel.Controls.Add(btnCopy);

            var btnClose = ModernTheme.CreateSecondaryButton("Đóng", 110);
            btnClose.Left = FooterPanel.Width - 126;
            btnClose.Top = 11;
            btnClose.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;
        }
    }

    public sealed class GeneralSettingsForm : ModernForm
    {
        public GeneralSettingsForm(OfficeHostKind host, Settings.AppPreferences prefs)
            : base(host, "Cài đặt add-in", "Tùy chỉnh cảnh báo vùng chọn lớn và kiểm tra cập nhật", 520, 365)
        {
            var card = ModernTheme.CreateCard(16, 16, 488, 190);
            ContentPanel.Controls.Add(card);

            var chkWarn = new CheckBox
            {
                Text = "Cảnh báo trước khi xử lý vùng chọn lớn",
                Checked = prefs.WarnLargeSelection,
                Left = 14,
                Top = 16,
                Width = 450,
                Font = ModernTheme.BoldFont
            };
            card.Controls.Add(chkWarn);

            AddLabel(card, "Ngưỡng cảnh báo (100 – 100.000 ký tự / ô):", 34, 48, 300, 22);
            var numLimit = new NumericUpDown
            {
                Left = 340,
                Top = 45,
                Width = 120,
                Minimum = 100,
                Maximum = 100000,
                Increment = 100,
                Value = Math.Max(100, Math.Min(100000, prefs.SelectionWarningLimit)),
                Enabled = prefs.WarnLargeSelection
            };
            card.Controls.Add(numLimit);
            chkWarn.CheckedChanged += (s, e) => numLimit.Enabled = chkWarn.Checked;

            AddLabel(card, "Giúp tránh thao tác nhầm lên phạm vi quá rộng. Bạn luôn có thể bấm Hủy khi cảnh báo hiện ra.", 34, 76, 430, 36, muted: true);

            var chkAutoUpdate = new CheckBox
            {
                Text = "Tự động kiểm tra bản cập nhật mới mỗi ngày (chạy nền, không làm chậm Office)",
                Checked = prefs.AutoCheckUpdates,
                Left = 14,
                Top = 126,
                Width = 460,
                Height = 40
            };
            card.Controls.Add(chkAutoUpdate);

            var btnSave = ModernTheme.CreatePrimaryButton("Lưu cài đặt", host, 140);
            btnSave.Left = FooterPanel.Width - 270;
            btnSave.Top = 11;
            btnSave.Click += (s, e) =>
            {
                prefs.WarnLargeSelection = chkWarn.Checked;
                prefs.SelectionWarningLimit = (int)numLimit.Value;
                prefs.AutoCheckUpdates = chkAutoUpdate.Checked;
                prefs.Save(host);
                DialogResult = DialogResult.OK;
                Close();
            };
            FooterPanel.Controls.Add(btnSave);
            AcceptButton = btnSave;

            var btnClose = ModernTheme.CreateSecondaryButton("Đóng", 110);
            btnClose.Left = FooterPanel.Width - 122;
            btnClose.Top = 11;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;
        }
    }
}
