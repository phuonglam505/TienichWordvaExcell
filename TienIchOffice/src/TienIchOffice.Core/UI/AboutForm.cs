using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace TienIchOffice.Core.UI
{
    public sealed class AboutForm : ModernForm
    {
        public AboutForm(OfficeHostKind host, Action onCheckUpdates = null)
            : base(host, "Giới thiệu " + AppInfo.ProductTitle(host), "Phiên bản " + AppInfo.DisplayVersion + " • Nền tảng C# (.NET Framework 4.8)", 580, 545)
        {
            int y = 14;
            string headerRes = host == OfficeHostKind.Excel
                ? "TienIchOffice.Core.Branding.excel-header.png"
                : "TienIchOffice.Core.Branding.word-header.png";

            try
            {
                using (var stream = CoreResources.Open(headerRes))
                using (var rawHeader = Image.FromStream(stream))
                {
                    var picHeader = new PictureBox
                    {
                        Left = 16,
                        Top = y,
                        Width = 548,
                        Height = 96,
                        SizeMode = PictureBoxSizeMode.Zoom,
                        BackColor = Color.White,
                        Image = new Bitmap(rawHeader)
                    };
                    ContentPanel.Controls.Add(picHeader);
                    y += 108;
                }
            }
            catch { }

            var infoCard = ModernTheme.CreateCard(16, y, 316, 260);
            ContentPanel.Controls.Add(infoCard);

            AddLabel(infoCard, AppInfo.ProductTitle(host), 14, 14, 288, 24, bold: true);
            AddLabel(infoCard, "Phiên bản: " + AppInfo.DisplayVersion + " (mã phát hành " + AppInfo.Version + ")", 14, 42, 288, 22, muted: true);
            AddLabel(infoCard, "Tác giả: " + AppInfo.Author, 14, 72, 288, 22);
            AddLabel(infoCard, "Email: " + AppInfo.Email, 14, 96, 288, 22);
            AddLabel(infoCard, "Phát triển lại đồng bộ bằng C# (.NET 4.8) từ nền tảng ổn định v202611.05. Miễn phí sử dụng cho Microsoft Office Desktop trên Windows.", 14, 128, 288, 72, muted: true);

            var lnkRelease = new LinkLabel { Text = "Trang phát hành GitHub Releases", Left = 14, Top = 204, AutoSize = true };
            lnkRelease.LinkClicked += (s, e) => OpenUrl(AppInfo.ReleasePageUrl);
            infoCard.Controls.Add(lnkRelease);

            var lnkIssues = new LinkLabel { Text = "Báo lỗi / góp ý trên GitHub Issues", Left = 14, Top = 228, AutoSize = true };
            lnkIssues.LinkClicked += (s, e) => OpenUrl(AppInfo.IssuesUrl);
            infoCard.Controls.Add(lnkIssues);

            var qrCard = ModernTheme.CreateCard(344, y, 220, 260);
            ContentPanel.Controls.Add(qrCard);
            AddLabel(qrCard, "Mời tác giả ly cà phê", 12, 10, 196, 22, bold: true);
            AddLabel(qrCard, "Nhấp đúp mã để phóng to (nhúng sẵn, không cần mạng)", 12, 32, 196, 34, muted: true);

            try
            {
                using (var stream = CoreResources.Open("TienIchOffice.Core.Branding.support-momo.png"))
                using (var rawQr = Image.FromStream(stream))
                {
                    var qrImage = new Bitmap(rawQr);
                    var picQr = new PictureBox
                    {
                        Left = 22,
                        Top = 70,
                        Width = 176,
                        Height = 176,
                        SizeMode = PictureBoxSizeMode.Zoom,
                        Image = qrImage,
                        Cursor = Cursors.Hand
                    };
                    picQr.DoubleClick += (s, e) =>
                    {
                        using (var zoom = new Form
                        {
                            Text = "Mã QR ủng hộ tác giả",
                            ClientSize = new Size(460, 460),
                            StartPosition = FormStartPosition.CenterParent,
                            BackColor = Color.White
                        })
                        {
                            zoom.Controls.Add(new PictureBox
                            {
                                Dock = DockStyle.Fill,
                                SizeMode = PictureBoxSizeMode.Zoom,
                                Image = (Image)qrImage.Clone()
                            });
                            zoom.ShowDialog(this);
                        }
                    };
                    qrCard.Controls.Add(picQr);
                }
            }
            catch { }

            var btnClose = ModernTheme.CreateSecondaryButton("Đóng", 110);
            btnClose.Left = FooterPanel.Width - 126;
            btnClose.Top = 11;
            btnClose.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;

            if (onCheckUpdates != null)
            {
                var btnUpdate = ModernTheme.CreatePrimaryButton("Kiểm tra cập nhật", host, 165);
                btnUpdate.Left = 16;
                btnUpdate.Top = 11;
                btnUpdate.Click += (s, e) => { Close(); onCheckUpdates(); };
                FooterPanel.Controls.Add(btnUpdate);
            }
        }

        static void OpenUrl(string url)
        {
            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
            catch { }
        }
    }
}
