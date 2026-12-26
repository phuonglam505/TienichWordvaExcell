using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: AssemblyTitle("Cai dat Tien Ich Office Viet Nam")]
[assembly: AssemblyDescription("Trinh cai dat Tien ich Word va Excel Viet Nam, phien ban 2027.01.01")]
[assembly: AssemblyCompany("Ho Phuong Lam")]
[assembly: AssemblyProduct("Tien Ich Office Viet Nam")]
[assembly: AssemblyVersion("4.0.0.0")]
[assembly: AssemblyFileVersion("4.0.0.0")]
[assembly: ComVisible(false)]

namespace TienIchOffice.Setup
{
    internal sealed class SetupForm : Form
    {
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr hwnd, int command);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr hwnd);

        readonly SetupPackageMode _mode = OfficeInstaller.CurrentMode;
        readonly bool _waitForOffice;
        readonly CheckBox _chkWord;
        readonly CheckBox _chkExcel;
        readonly Label _lblOfficeState;
        readonly Label _lblStatus;
        readonly Button _btnInstall;
        readonly Button _btnUninstall;
        readonly Button _btnClose;
        readonly Timer _pollTimer;

        bool _autoFinished;

        public SetupForm(bool waitForOffice)
        {
            _waitForOffice = waitForOffice;
            string productTitle = _mode == SetupPackageMode.Word
                ? "TIỆN ÍCH WORD VIỆT NAM"
                : _mode == SetupPackageMode.Excel
                    ? "TIỆN ÍCH EXCEL VIỆT NAM"
                    : "TIỆN ÍCH WORD & EXCEL VIỆT NAM";

            Color accent = _mode == SetupPackageMode.Excel
                ? Color.FromArgb(24, 106, 59)
                : _mode == SetupPackageMode.Word
                    ? Color.FromArgb(27, 94, 158)
                    : Color.FromArgb(30, 58, 95);

            Text = "Cài đặt " + productTitle + " " + OfficeInstaller.DisplayVersion;
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Segoe UI", 9.5f);
            BackColor = Color.FromArgb(248, 250, 252);
            ForeColor = Color.FromArgb(15, 23, 42);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(640, _mode == SetupPackageMode.Suite ? 450 : 405);

            var header = new Panel { Dock = DockStyle.Top, Height = 76, BackColor = accent };
            header.Controls.Add(new Label
            {
                Text = productTitle,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 15f, FontStyle.Bold),
                AutoSize = true,
                Left = 22,
                Top = 12,
                UseMnemonic = false
            });
            header.Controls.Add(new Label
            {
                Text = "Phiên bản " + OfficeInstaller.DisplayVersion + " • Nền tảng C# (.NET Framework 4.8) • Tác giả: Hồ Phương Lâm",
                ForeColor = Color.FromArgb(226, 232, 240),
                Font = new Font("Segoe UI", 9f),
                AutoSize = true,
                Left = 23,
                Top = 44
            });
            Controls.Add(header);

            int y = 92;
            var infoCard = MakeCard(20, y, 600, _mode == SetupPackageMode.Suite ? 156 : 112);
            Controls.Add(infoCard);

            bool is64 = OfficeInstaller.DetectOffice64Bit();
            infoCard.Controls.Add(new Label
            {
                Text = "Môi trường: Office " + (is64 ? "64-bit" : "32-bit") + " • " + OfficeInstaller.DetectInstalledSummary(_mode),
                Left = 14, Top = 12, Width = 572, Height = 24, Font = new Font("Segoe UI", 9.2f, FontStyle.Bold)
            });

            if (_mode == SetupPackageMode.Suite)
            {
                _chkWord = new CheckBox
                {
                    Text = "Cài đặt Tiện ích Word (COM Add-in: đọc số, chuẩn hóa, UniKey, VietQR, mã vạch/QR, dịch)",
                    Left = 14, Top = 44, Width = 572, Checked = true
                };
                _chkExcel = new CheckBox
                {
                    Text = "Cài đặt Tiện ích Excel (XLL: 15 hàm UDF, tỷ giá, MST, địa chỉ, đối chiếu, PDF)",
                    Left = 14, Top = 72, Width = 572, Checked = true, UseMnemonic = false
                };
                infoCard.Controls.AddRange(new Control[] { _chkWord, _chkExcel });
                infoCard.Controls.Add(new Label
                {
                    Text = "Nâng cấp từ v202611.05: tự động thay thế .xlam cũ bằng .xll và khôi phục mục bị Office vô hiệu hóa.",
                    Left = 14, Top = 104, Width = 572, Height = 36, ForeColor = Color.FromArgb(100, 116, 139)
                });
            }
            else
            {
                string desc = _mode == SetupPackageMode.Word
                    ? "Đổi số thành chữ • Xử lý & chuẩn hóa văn bản • Đổi bảng mã TCVN3/VNI • Định dạng tài liệu • VietQR • Mã vạch/QR • Dịch ngôn ngữ."
                    : "15 hàm công thức UDF + IntelliSense • Tỷ giá Vietcombank • Tra MST • Địa chỉ cũ–mới • CCCD • VietQR/Mã vạch • Đối chiếu hai bảng • Xuất PDF/In.";
                infoCard.Controls.Add(new Label
                {
                    Text = desc,
                    Left = 14, Top = 42, Width = 572, Height = 56, ForeColor = Color.FromArgb(71, 85, 105)
                });
            }

            y = infoCard.Bottom + 12;
            var statusCard = MakeCard(20, y, 600, 108);
            Controls.Add(statusCard);

            _lblOfficeState = new Label { Left = 14, Top = 12, Width = 572, Height = 24, Font = new Font("Segoe UI", 9.5f, FontStyle.Bold) };
            _lblStatus = new Label { Left = 14, Top = 42, Width = 572, Height = 54, ForeColor = Color.FromArgb(71, 85, 105) };
            statusCard.Controls.AddRange(new Control[] { _lblOfficeState, _lblStatus });

            var footer = new Panel { Dock = DockStyle.Bottom, Height = 60, BackColor = Color.FromArgb(241, 245, 249) };
            Controls.Add(footer);

            _btnInstall = new Button
            {
                Text = "Cài đặt / Cập nhật",
                Left = 20, Top = 12, Width = 210, Height = 36,
                FlatStyle = FlatStyle.Flat, BackColor = accent, ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), Cursor = Cursors.Hand
            };
            _btnInstall.FlatAppearance.BorderSize = 0;
            _btnInstall.Click += (s, e) => ExecuteInstall();
            footer.Controls.Add(_btnInstall);

            _btnUninstall = new Button
            {
                Text = "Gỡ cài đặt",
                Left = 244, Top = 12, Width = 140, Height = 36,
                FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Color.FromArgb(185, 28, 28),
                Font = new Font("Segoe UI", 9.5f), Cursor = Cursors.Hand
            };
            _btnUninstall.FlatAppearance.BorderColor = Color.FromArgb(254, 202, 202);
            _btnUninstall.Click += (s, e) => ExecuteUninstall();
            footer.Controls.Add(_btnUninstall);

            _btnClose = new Button
            {
                Text = "Đóng",
                Left = 510, Top = 12, Width = 110, Height = 36,
                FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Color.FromArgb(15, 23, 42),
                Cursor = Cursors.Hand
            };
            _btnClose.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            _btnClose.Click += (s, e) => Close();
            footer.Controls.Add(_btnClose);
            CancelButton = _btnClose;

            _pollTimer = new Timer { Interval = 1000 };
            _pollTimer.Tick += (s, e) => OnPollTick();
            _pollTimer.Start();
            FormClosed += (s, e) => _pollTimer.Stop();

            if (_waitForOffice)
            {
                _btnInstall.Visible = false;
                _btnUninstall.Visible = false;
                _btnClose.Visible = false;
                CancelButton = null;
                TopMost = true;
                _lblStatus.Text = "KHÔNG ĐÓNG CỬA SỔ NÀY. Hãy lưu tài liệu và đóng Office — bộ cài sẽ tự động cập nhật ngay khi tiến trình kết thúc.";
                _lblStatus.ForeColor = Color.FromArgb(154, 52, 18);
                Shown += (s, e) => BringForward();
            }
            else
            {
                _lblStatus.Text = "1. Lưu tài liệu và đóng Word/Excel.  2. Bấm Cài đặt / Cập nhật.  3. Mở lại Office để dùng tab Tiện ích.";
            }

            UpdateOfficeStatusLabel();
        }

        static Panel MakeCard(int left, int top, int width, int height)
        {
            var p = new Panel { Left = left, Top = top, Width = width, Height = height, BackColor = Color.White };
            p.Paint += (s, e) => { using (var pen = new Pen(Color.FromArgb(226, 232, 240))) e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1); };
            return p;
        }

        bool NeedWord => _mode == SetupPackageMode.Word || (_mode == SetupPackageMode.Suite && (_chkWord == null || _chkWord.Checked));
        bool NeedExcel => _mode == SetupPackageMode.Excel || (_mode == SetupPackageMode.Suite && (_chkExcel == null || _chkExcel.Checked));

        void UpdateOfficeStatusLabel()
        {
            bool wordRun = NeedWord && OfficeInstaller.IsWordRunning();
            bool excelRun = NeedExcel && OfficeInstaller.IsExcelRunning();
            if (!wordRun && !excelRun)
            {
                _lblOfficeState.Text = "Trạng thái Office: Sẵn sàng cài đặt (không có tiến trình Word/Excel đang chạy).";
                _lblOfficeState.ForeColor = Color.FromArgb(22, 101, 52);
            }
            else
            {
                string running = (wordRun && excelRun) ? "Word và Excel" : (wordRun ? "Word" : "Excel");
                _lblOfficeState.Text = "Đang chạy: Microsoft " + running + " — vui lòng lưu tệp và đóng hẳn trước khi cài.";
                _lblOfficeState.ForeColor = Color.FromArgb(180, 83, 9);
            }
        }

        void OnPollTick()
        {
            UpdateOfficeStatusLabel();
            if (_waitForOffice && !_autoFinished)
            {
                bool busy = (NeedWord && OfficeInstaller.IsWordRunning()) || (NeedExcel && OfficeInstaller.IsExcelRunning());
                if (!busy)
                {
                    _autoFinished = true;
                    _pollTimer.Stop();
                    ExecuteInstall();
                    _btnClose.Visible = true;
                    CancelButton = _btnClose;
                }
            }
        }

        void ExecuteInstall()
        {
            try
            {
                if (!NeedWord && !NeedExcel)
                    throw new InvalidOperationException("Hãy chọn ít nhất một ứng dụng (Word hoặc Excel) để cài đặt.");

                if (NeedWord) OfficeInstaller.InstallWord();
                if (NeedExcel) OfficeInstaller.InstallExcel();

                string installed = (NeedWord && NeedExcel) ? "Word và Excel" : (NeedWord ? "Word" : "Excel");
                _lblStatus.Text = "Cài đặt / cập nhật thành công cho " + installed + " (phiên bản " + OfficeInstaller.DisplayVersion + ").\nBạn có thể mở lại Office và sử dụng tab Tiện ích ngay bây giờ.";
                _lblStatus.ForeColor = Color.FromArgb(22, 101, 52);
            }
            catch (Exception ex)
            {
                _lblStatus.Text = "Chưa hoàn tất: " + ex.Message;
                _lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
                MessageBox.Show(this, ex.Message, "Cài đặt Tiện ích Office", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        void ExecuteUninstall()
        {
            try
            {
                if (!NeedWord && !NeedExcel)
                    throw new InvalidOperationException("Hãy chọn ít nhất một ứng dụng cần gỡ.");

                if (NeedWord) OfficeInstaller.UninstallWord();
                if (NeedExcel) OfficeInstaller.UninstallExcel();

                string removed = (NeedWord && NeedExcel) ? "Word và Excel" : (NeedWord ? "Word" : "Excel");
                _lblStatus.Text = "Đã gỡ hoàn toàn add-in khỏi " + removed + ". Các cấu hình cá nhân được giữ nguyên.";
                _lblStatus.ForeColor = Color.FromArgb(30, 58, 95);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Gỡ add-in", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        void BringForward()
        {
            WindowState = FormWindowState.Normal;
            ShowInTaskbar = true;
            TopMost = true;
            Show();
            BringToFront();
            Activate();
            ShowWindow(Handle, 9);
            SetForegroundWindow(Handle);
            BeginInvoke((Action)(() =>
            {
                TopMost = false;
                ShowWindow(Handle, 9);
                BringToFront();
                Activate();
                SetForegroundWindow(Handle);
            }));
        }

        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            bool wait = args != null && Array.IndexOf(args, "--wait-for-office") >= 0;
            Application.Run(new SetupForm(wait));
        }
    }
}
