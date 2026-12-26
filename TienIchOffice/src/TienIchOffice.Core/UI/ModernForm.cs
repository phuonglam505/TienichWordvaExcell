using System;
using System.Drawing;
using System.Windows.Forms;

namespace TienIchOffice.Core.UI
{
    public sealed class OwnerWindow : IWin32Window
    {
        public IntPtr Handle { get; }
        public OwnerWindow(IntPtr handle) { Handle = handle; }
    }

    public static class ModernTheme
    {
        public static readonly Color Surface = Color.FromArgb(248, 250, 252);
        public static readonly Color Card = Color.White;
        public static readonly Color Border = Color.FromArgb(226, 232, 240);
        public static readonly Color TextPrimary = Color.FromArgb(15, 23, 42);
        public static readonly Color TextMuted = Color.FromArgb(100, 116, 139);
        public static readonly Color FooterBg = Color.FromArgb(241, 245, 249);
        public static readonly Color WarningBg = Color.FromArgb(255, 247, 237);
        public static readonly Color WarningText = Color.FromArgb(154, 52, 18);
        public static readonly Color SuccessBg = Color.FromArgb(240, 253, 244);
        public static readonly Color SuccessText = Color.FromArgb(22, 101, 52);

        public static Color AccentFor(OfficeHostKind host)
        {
            switch (host)
            {
                case OfficeHostKind.Word: return Color.FromArgb(27, 94, 158);
                case OfficeHostKind.Excel: return Color.FromArgb(24, 106, 59);
                default: return Color.FromArgb(30, 58, 95);
            }
        }

        public static Color AccentDarkFor(OfficeHostKind host)
        {
            switch (host)
            {
                case OfficeHostKind.Word: return Color.FromArgb(20, 72, 122);
                case OfficeHostKind.Excel: return Color.FromArgb(17, 79, 44);
                default: return Color.FromArgb(21, 42, 70);
            }
        }

        public static Font BodyFont => new Font("Segoe UI", 9.5f, FontStyle.Regular);
        public static Font BoldFont => new Font("Segoe UI", 9.5f, FontStyle.Bold);
        public static Font TitleFont => new Font("Segoe UI", 13.5f, FontStyle.Bold);
        public static Font SubtitleFont => new Font("Segoe UI", 9f, FontStyle.Regular);
        public static Font SmallFont => new Font("Segoe UI", 8.5f, FontStyle.Regular);
        public static Font MonoFont => new Font("Consolas", 9.5f, FontStyle.Regular);

        public static Button CreatePrimaryButton(string text, OfficeHostKind host, int width = 140, int height = 36)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = height,
                FlatStyle = FlatStyle.Flat,
                BackColor = AccentFor(host),
                ForeColor = Color.White,
                Font = BoldFont,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false,
                UseMnemonic = false
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = AccentDarkFor(host);
            return btn;
        }

        public static Button CreateSecondaryButton(string text, int width = 120, int height = 36)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = height,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = TextPrimary,
                Font = BodyFont,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false,
                UseMnemonic = false
            };
            btn.FlatAppearance.BorderColor = Border;
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(241, 245, 249);
            return btn;
        }

        public static Button CreateDangerButton(string text, int width = 135, int height = 36)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = height,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(254, 242, 242),
                ForeColor = Color.FromArgb(185, 28, 28),
                Font = BoldFont,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false
            };
            btn.FlatAppearance.BorderColor = Color.FromArgb(254, 202, 202);
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(254, 226, 226);
            return btn;
        }

        public static Panel CreateCard(int left, int top, int width, int height)
        {
            var card = new Panel
            {
                Left = left,
                Top = top,
                Width = width,
                Height = height,
                BackColor = Card,
                Padding = new Padding(12)
            };
            card.Paint += (s, e) =>
            {
                using (var pen = new Pen(Border))
                    e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
            };
            return card;
        }
    }

    public class ModernForm : Form
    {
        protected readonly OfficeHostKind HostKind;
        protected readonly Panel HeaderPanel;
        protected readonly Label HeaderTitle;
        protected readonly Label HeaderSubtitle;
        protected readonly Panel ContentPanel;
        protected readonly Panel FooterPanel;

        public ModernForm(OfficeHostKind host, string title, string subtitle, int width, int height, bool resizable = false)
        {
            HostKind = host;
            Text = title;
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = ModernTheme.BodyFont;
            BackColor = ModernTheme.Surface;
            ForeColor = ModernTheme.TextPrimary;
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = resizable ? FormBorderStyle.Sizable : FormBorderStyle.FixedDialog;
            MaximizeBox = resizable;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(width, height);
            if (resizable) MinimumSize = new Size(width, height);

            HeaderPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = string.IsNullOrWhiteSpace(subtitle) ? 54 : 68,
                BackColor = ModernTheme.AccentFor(host),
                Padding = new Padding(18, 10, 18, 10)
            };
            HeaderTitle = new Label
            {
                Text = title,
                ForeColor = Color.White,
                Font = ModernTheme.TitleFont,
                AutoSize = true,
                Left = 18,
                Top = 10,
                UseMnemonic = false
            };
            HeaderPanel.Controls.Add(HeaderTitle);

            HeaderSubtitle = new Label
            {
                Text = subtitle ?? "",
                ForeColor = Color.FromArgb(226, 232, 240),
                Font = ModernTheme.SubtitleFont,
                AutoSize = true,
                Left = 19,
                Top = 38,
                Visible = !string.IsNullOrWhiteSpace(subtitle),
                UseMnemonic = false
            };
            HeaderPanel.Controls.Add(HeaderSubtitle);

            FooterPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 58,
                BackColor = ModernTheme.FooterBg,
                Padding = new Padding(16, 11, 16, 11)
            };
            FooterPanel.Paint += (s, e) =>
            {
                using (var pen = new Pen(ModernTheme.Border))
                    e.Graphics.DrawLine(pen, 0, 0, FooterPanel.Width, 0);
            };

            ContentPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = ModernTheme.Surface,
                Padding = new Padding(16)
            };

            Controls.Add(ContentPanel);
            Controls.Add(FooterPanel);
            Controls.Add(HeaderPanel);
        }

        protected Label AddLabel(Control parent, string text, int left, int top, int width, int height = 22, bool muted = false, bool bold = false)
        {
            var lbl = new Label
            {
                Text = text,
                Left = left,
                Top = top,
                Width = width,
                Height = height,
                ForeColor = muted ? ModernTheme.TextMuted : ModernTheme.TextPrimary,
                Font = bold ? ModernTheme.BoldFont : ModernTheme.BodyFont,
                UseMnemonic = false
            };
            parent.Controls.Add(lbl);
            return lbl;
        }
    }
}
