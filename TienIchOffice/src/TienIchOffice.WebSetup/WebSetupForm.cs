using System;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: AssemblyTitle("Cai dat Tien Ich Excel Viet Nam")]
[assembly: AssemblyDescription("Trinh cai dat Tien ich Excel cho ONLYOFFICE va WPS Spreadsheets, phien ban 2027.01.01")]
[assembly: AssemblyCompany("Ho Phuong Lam")]
[assembly: AssemblyProduct("Tien Ich Office Viet Nam")]
[assembly: AssemblyVersion("4.0.0.0")]
[assembly: AssemblyFileVersion("4.0.0.0")]
[assembly: ComVisible(false)]

namespace TienIchOffice.WebSetup
{
    internal sealed class WebSetupForm : Form
    {
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr hwnd, int command);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr hwnd);

        readonly Label _lblEnv;
        readonly Label _lblHostState;
        readonly Label _lblStatus;
        readonly Button _btnInstall;
        readonly Button _btnUninstall;
        readonly Button _btnClose;
        readonly Timer _pollTimer;

        bool _waitingForHostClose;
        bool _autoFinished;

        public WebSetupForm(bool waitForHost = false)
        {
            _waitingForHostClose = waitForHost;
            Color accent = Color.FromArgb(24, 106, 59);
            bool isWps = WebAddinInstaller.Target == WebSetupTarget.Wps;

            Text = "Cài đặt " + WebAddinInstaller.ProductTitle + " " + WebAddinInstaller.DisplayVersion;
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Segoe UI", 9.5f);
            BackColor = Color.FromArgb(248, 250, 252);
            ForeColor = Color.FromArgb(15, 23, 42);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(640, 420);

            var header = new Panel { Dock = DockStyle.Top, Height = 76, BackColor = accent };
            header.Controls.Add(new Label
            {
                Text = WebAddinInstaller.ProductTitle,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 14f, FontStyle.Bold),
                AutoSize = true,
                Left = 22,
                Top = 12,
                UseMnemonic = false
            });
            header.Controls.Add(new Label
            {
                Text = "Phiên bản " + WebAddinInstaller.DisplayVersion + " • Tác giả: Hồ Phương Lâm • Giấy phép GPL-2.0",
                ForeColor = Color.FromArgb(226, 232, 240),
                Font = new Font("Segoe UI", 9f),
                AutoSize = true,
                Left = 23,
                Top = 44,
                UseMnemonic = false
            });
            Controls.Add(header);

            var infoCard = MakeCard(20, 92, 600, 118);
            Controls.Add(infoCard);

            _lblEnv = new Label
            {
                Text = WebAddinInstaller.DetectEnvironmentSummary(),
                Left = 14, Top = 12, Width = 572, Height = 24,
                Font = new Font("Segoe UI", 9.2f, FontStyle.Bold),
                UseMnemonic = false
            };
            string desc = isWps
                ? "Tab Ribbon \"Tiện ích\" & bảng tác vụ tách biệt cho WPS Spreadsheets: Đọc số, Văn bản, Đổi bảng mã, VietQR, Mã vạch/QR, Tra MST, Địa chỉ cũ → mới, CCCD, Tỷ giá, Đối chiếu, Dịch, Hướng dẫn công thức & Xuất PDF."
                : "Tab Ribbon \"Tiện ích Excel\" & 13 công thức UDF ngoại tuyến (=DOCSO, =DIACHIMOI, =KIEMTRACCCD, =BODAU...) cho ONLYOFFICE Spreadsheets: VietQR, Mã vạch/QR, Tỷ giá, Tra MST, Địa chỉ cũ → mới, Đối chiếu, Đổi bảng mã, Dịch & Hướng dẫn công thức.";
            infoCard.Controls.Add(_lblEnv);
            infoCard.Controls.Add(new Label
            {
                Text = desc,
                Left = 14, Top = 40, Width = 572, Height = 68,
                ForeColor = Color.FromArgb(71, 85, 105),
                UseMnemonic = false
            });

            var statusCard = MakeCard(20, infoCard.Bottom + 12, 600, 120);
            Controls.Add(statusCard);

            _lblHostState = new Label
            {
                Left = 14, Top = 12, Width = 572, Height = 24,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                UseMnemonic = false
            };
            _lblStatus = new Label
            {
                Left = 14, Top = 42, Width = 572, Height = 68,
                ForeColor = Color.FromArgb(71, 85, 105),
                UseMnemonic = false,
                Text = "1. Lưu bảng tính và đóng " + WebAddinInstaller.HostAppName + ".\n2. Bấm \"Cài đặt / Cập nhật\".\n3. Mở lại ứng dụng để sử dụng tab \"" + (isWps ? "Tiện ích" : "Tiện ích Excel") + "\"."
            };
            statusCard.Controls.AddRange(new Control[] { _lblHostState, _lblStatus });

            var footer = new Panel { Dock = DockStyle.Bottom, Height = 60, BackColor = Color.FromArgb(241, 245, 249) };
            Controls.Add(footer);

            _btnInstall = new Button
            {
                Text = "Cài đặt / Cập nhật",
                Left = 20, Top = 12, Width = 210, Height = 36,
                FlatStyle = FlatStyle.Flat, BackColor = accent, ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), Cursor = Cursors.Hand,
                UseMnemonic = false
            };
            _btnInstall.FlatAppearance.BorderSize = 0;
            _btnInstall.Click += (s, e) => ExecuteInstall();
            footer.Controls.Add(_btnInstall);

            _btnUninstall = new Button
            {
                Text = "Gỡ cài đặt",
                Left = 244, Top = 12, Width = 140, Height = 36,
                FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Color.FromArgb(185, 28, 28),
                Font = new Font("Segoe UI", 9.5f), Cursor = Cursors.Hand,
                UseMnemonic = false
            };
            _btnUninstall.FlatAppearance.BorderColor = Color.FromArgb(254, 202, 202);
            _btnUninstall.Click += (s, e) => ExecuteUninstall();
            footer.Controls.Add(_btnUninstall);

            _btnClose = new Button
            {
                Text = "Đóng",
                Left = 510, Top = 12, Width = 110, Height = 36,
                FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Color.FromArgb(15, 23, 42),
                Cursor = Cursors.Hand,
                UseMnemonic = false
            };
            _btnClose.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            _btnClose.Click += (s, e) => Close();
            footer.Controls.Add(_btnClose);
            CancelButton = _btnClose;

            _pollTimer = new Timer { Interval = 1000 };
            _pollTimer.Tick += (s, e) => OnPollTick();
            _pollTimer.Start();
            FormClosed += (s, e) => _pollTimer.Stop();

            if (_waitingForHostClose)
            {
                EnterWaitMode();
                Shown += (s, e) => BringForward();
            }

            UpdateHostState();
        }

        void EnterWaitMode()
        {
            _waitingForHostClose = true;
            _autoFinished = false;
            _btnInstall.Enabled = false;
            _btnUninstall.Enabled = false;
            TopMost = true;
            _lblStatus.Text = "ĐANG CHỜ ĐÓNG " + WebAddinInstaller.HostAppName.ToUpperInvariant() + " — KHÔNG ĐÓNG CỬA SỔ NÀY.\nHãy lưu bảng tính và đóng hẳn ứng dụng (kể cả biểu tượng dưới khay hệ thống), bộ cài sẽ tự động cập nhật ngay lập tức.";
            _lblStatus.ForeColor = Color.FromArgb(154, 52, 18);
        }

        void OnPollTick()
        {
            UpdateHostState();
            if (_waitingForHostClose && !_autoFinished && !WebAddinInstaller.IsHostRunning())
            {
                _autoFinished = true;
                _waitingForHostClose = false;
                TopMost = false;
                _btnInstall.Enabled = true;
                _btnUninstall.Enabled = true;
                ExecuteInstall();
                BringForward();
            }
        }

        void BringForward()
        {
            WindowState = FormWindowState.Normal;
            ShowInTaskbar = true;
            Show();
            BringToFront();
            Activate();
            ShowWindow(Handle, 9);
            SetForegroundWindow(Handle);
        }

        static Panel MakeCard(int left, int top, int width, int height)
        {
            var p = new Panel { Left = left, Top = top, Width = width, Height = height, BackColor = Color.White };
            p.Paint += (s, e) =>
            {
                using (var pen = new Pen(Color.FromArgb(226, 232, 240)))
                    e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1);
            };
            return p;
        }

        void UpdateHostState()
        {
            bool running = WebAddinInstaller.IsHostRunning();
            if (!running)
            {
                _lblHostState.Text = "Trạng thái: Sẵn sàng cài đặt (không có tiến trình " + WebAddinInstaller.HostAppName + " đang chạy).";
                _lblHostState.ForeColor = Color.FromArgb(22, 101, 52);
            }
            else
            {
                _lblHostState.Text = "Đang chạy: " + WebAddinInstaller.HostAppName + " — vui lòng lưu tệp và đóng hẳn trước khi cài.";
                _lblHostState.ForeColor = Color.FromArgb(180, 83, 9);
            }
        }

        void ExecuteInstall()
        {
            if (WebAddinInstaller.IsHostRunning())
            {
                var answer = MessageBox.Show(
                    this,
                    WebAddinInstaller.HostAppName + " đang chạy.\n\nBạn có muốn chuyển sang chế độ tự động chờ đóng ứng dụng rồi tự cập nhật ngay không?\n(Chỉ cần lưu tệp và đóng hẳn " + WebAddinInstaller.HostAppName + ", bộ cài sẽ tự chạy tiếp.)",
                    "Chờ đóng " + WebAddinInstaller.HostAppName,
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Information);
                if (answer == DialogResult.Yes)
                {
                    EnterWaitMode();
                }
                return;
            }

            try
            {
                string msg = WebAddinInstaller.Install();
                _lblEnv.Text = WebAddinInstaller.DetectEnvironmentSummary();
                _lblStatus.Text = msg;
                _lblStatus.ForeColor = Color.FromArgb(22, 101, 52);
            }
            catch (Exception ex)
            {
                _lblStatus.Text = "Chưa hoàn tất: " + ex.Message;
                _lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
                MessageBox.Show(this, ex.Message, "Cài đặt Tiện ích Excel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        void ExecuteUninstall()
        {
            try
            {
                string msg = WebAddinInstaller.Uninstall();
                _lblEnv.Text = WebAddinInstaller.DetectEnvironmentSummary();
                _lblStatus.Text = msg;
                _lblStatus.ForeColor = Color.FromArgb(30, 58, 95);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Gỡ cài đặt Tiện ích Excel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        [STAThread]
        static int Main(string[] args)
        {
            bool waitMode = false;
            if (args != null && args.Length > 0)
            {
                string first = args[0].Trim().ToLowerInvariant();
                if (first == "--install")
                {
                    try { WebAddinInstaller.Install(); return 0; }
                    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
                }
                if (first == "--uninstall")
                {
                    try { WebAddinInstaller.Uninstall(); return 0; }
                    catch (Exception ex) { Console.Error.WriteLine(ex.Message); return 1; }
                }
                if (first == "--wait-for-wps" || first == "--wait-for-host" || first == "--wait-for-office")
                {
                    waitMode = true;
                }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new WebSetupForm(waitMode));
            return 0;
        }
    }
}
