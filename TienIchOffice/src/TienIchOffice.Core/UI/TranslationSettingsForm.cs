using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using TienIchOffice.Core.Settings;
using TienIchOffice.Core.Translation;

namespace TienIchOffice.Core.UI
{
    public sealed class TranslationSettingsForm : ModernForm
    {
        public TranslationSettingsForm(OfficeHostKind host, AppPreferences prefs)
            : base(host, "Cài đặt dịch ngôn ngữ", "Chọn cặp ngôn ngữ và dịch vụ dịch mặc định", 560, host == OfficeHostKind.Excel ? 485 : 420)
        {
            var card = ModernTheme.CreateCard(16, 16, 528, host == OfficeHostKind.Excel ? 310 : 245);
            ContentPanel.Controls.Add(card);

            AddLabel(card, "Ngôn ngữ nguồn:", 14, 16, 200, 20, bold: true);
            var cbSource = new ComboBox { Left = 14, Top = 40, Width = 215, DropDownStyle = ComboBoxStyle.DropDownList };
            cbSource.Items.AddRange(TranslationService.SupportedLanguages);
            cbSource.SelectedItem = TranslationService.SupportedLanguages.FirstOrDefault(l => l.Code == prefs.TranslateSource) ?? TranslationService.SupportedLanguages[0];
            card.Controls.Add(cbSource);

            AddLabel(card, "Ngôn ngữ đích:", 296, 16, 200, 20, bold: true);
            ComboBox cbTarget = new ComboBox { Left = 296, Top = 40, Width = 215, DropDownStyle = ComboBoxStyle.DropDownList };
            cbTarget.Items.AddRange(TranslationService.SupportedLanguages);
            cbTarget.SelectedItem = TranslationService.SupportedLanguages.FirstOrDefault(l => l.Code == prefs.TranslateTarget) ?? TranslationService.SupportedLanguages[1];
            card.Controls.Add(cbTarget);

            var btnSwap = ModernTheme.CreateSecondaryButton("⇄", 44, 28);
            btnSwap.Left = 240;
            btnSwap.Top = 38;
            btnSwap.Click += (s, e) =>
            {
                var tmp = cbSource.SelectedItem;
                cbSource.SelectedItem = cbTarget.SelectedItem;
                cbTarget.SelectedItem = tmp;
            };
            card.Controls.Add(btnSwap);

            AddLabel(card, "Dịch vụ dịch:", 14, 84, 200, 20, bold: true);
            var cbProvider = new ComboBox { Left = 14, Top = 108, Width = 497, DropDownStyle = ComboBoxStyle.DropDownList };
            cbProvider.Items.AddRange(new object[]
            {
                "Tự động (Ưu tiên MyMemory, dự phòng Google web khi hết hạn mức)",
                "MyMemory (Miễn phí 5.000 ký tự/ngày; 50.000 khi có email)",
                "Google web (Không cần email, có thể bị giới hạn khi gọi dày)"
            });
            cbProvider.SelectedIndex = prefs.TranslateProvider == "mymemory" ? 1 : prefs.TranslateProvider == "googleweb" ? 2 : 0;
            card.Controls.Add(cbProvider);

            AddLabel(card, "Email MyMemory (tùy chọn):", 14, 150, 300, 20, bold: true);
            var txtEmail = new TextBox { Left = 14, Top = 174, Width = 497, Text = prefs.TranslateEmail };
            card.Controls.Add(txtEmail);
            AddLabel(card, "Để trống nếu không dùng. Nên kiểm tra lại bản dịch máy trước khi phát hành tài liệu.", 14, 206, 497, 26, muted: true);

            if (host == OfficeHostKind.Excel)
            {
                AddLabel(card, "Công thức trong ô Excel:  =Dich(A2)  |  =Dich(A2,\"vi\",\"en\")  |  =DichTrangThai(A2)", 14, 244, 497, 48, muted: false);
            }

            var btnSave = ModernTheme.CreatePrimaryButton("Lưu mặc định", host, 145);
            btnSave.Left = FooterPanel.Width - 275;
            btnSave.Top = 11;
            btnSave.Click += (s, e) =>
            {
                string email = txtEmail.Text.Trim();
                if (!TranslationService.IsValidEmail(email))
                {
                    MessageBox.Show(this, "Email MyMemory không hợp lệ.", "Cài đặt dịch", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                prefs.TranslateSource = ((LanguageOption)cbSource.SelectedItem).Code;
                prefs.TranslateTarget = ((LanguageOption)cbTarget.SelectedItem).Code;
                prefs.TranslateProvider = cbProvider.SelectedIndex == 1 ? "mymemory" : cbProvider.SelectedIndex == 2 ? "googleweb" : "auto";
                prefs.TranslateEmail = email;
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
