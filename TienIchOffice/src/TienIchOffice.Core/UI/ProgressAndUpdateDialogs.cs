using System;
using System.Diagnostics;
using System.Drawing;
using System.Net;
using System.Threading.Tasks;
using System.Windows.Forms;
using TienIchOffice.Core.Updates;

namespace TienIchOffice.Core.UI
{
    public sealed class ProgressDialog : ModernForm
    {
        readonly Label _lblStatus;
        readonly ProgressBar _bar;
        readonly Button _btnCancel;
        bool _finished;
        Exception _error;

        public bool Cancelled { get; private set; }

        public ProgressDialog(OfficeHostKind host, string title, string initialStatus)
            : base(host, title, "", 480, 215)
        {
            _lblStatus = AddLabel(ContentPanel, initialStatus, 16, 16, 448, 42);
            _bar = new ProgressBar
            {
                Left = 16,
                Top = 64,
                Width = 448,
                Height = 20,
                Style = ProgressBarStyle.Marquee,
                MarqueeAnimationSpeed = 25
            };
            ContentPanel.Controls.Add(_bar);

            _btnCancel = ModernTheme.CreateDangerButton("Dừng thao tác", 145);
            _btnCancel.Left = FooterPanel.Width - 162;
            _btnCancel.Top = 11;
            _btnCancel.Click += (s, e) =>
            {
                Cancelled = true;
                _btnCancel.Enabled = false;
                _lblStatus.Text = "Đang dừng và hoàn tác an toàn...";
            };
            FooterPanel.Controls.Add(_btnCancel);

            FormClosing += (s, e) =>
            {
                if (!_finished)
                {
                    Cancelled = true;
                    _btnCancel.Enabled = false;
                    e.Cancel = true;
                }
            };
        }

        public void ReportProgress(int done, int total, string message)
        {
            if (IsDisposed) return;
            Action update = () =>
            {
                if (IsDisposed) return;
                _lblStatus.Text = message;
                if (total > 0)
                {
                    _bar.Style = ProgressBarStyle.Continuous;
                    _bar.Minimum = 0;
                    _bar.Maximum = total;
                    _bar.Value = Math.Max(0, Math.Min(total, done));
                }
                else
                {
                    _bar.Style = ProgressBarStyle.Marquee;
                }
            };
            if (InvokeRequired) BeginInvoke(update);
            else update();
        }

        public void RunModal(IWin32Window owner, Action<ProgressDialog> work)
        {
            Shown += (s, e) => BeginInvoke((Action)(() =>
            {
                try { work(this); }
                catch (Exception ex) { _error = ex; }
                finally { _finished = true; Close(); }
            }));
            ShowDialog(owner);
            if (_error != null) throw _error;
        }

        public void RunAsyncModal(IWin32Window owner, Func<ProgressDialog, Task> work)
        {
            Shown += async (s, e) =>
            {
                try { await Task.Run(() => work(this)); }
                catch (Exception ex) { _error = ex; }
                finally { _finished = true; Close(); }
            };
            ShowDialog(owner);
            if (_error != null) throw _error;
        }
    }

    public sealed class UpdateDialog : ModernForm
    {
        readonly OfficeHostKind _host;
        readonly string _currentVersion;
        readonly Label _lblSummary;
        readonly TextBox _txtNotes;
        readonly Label _lblProgress;
        readonly ProgressBar _bar;
        readonly Button _btnAction;
        readonly Button _btnClose;

        UpdateManifestInfo _manifest;
        WebClient _client;
        Stopwatch _downloadWatch;
        bool _downloading;
        bool _checkFailed;

        public UpdateDialog(OfficeHostKind host, string currentVersion)
            : base(host, "Kiểm tra cập nhật " + AppInfo.ProductTitle(host), "Phiên bản hiện tại: " + AppInfo.FormatDisplayVersion(currentVersion), 560, 420)
        {
            _host = host;
            _currentVersion = currentVersion;

            var card = ModernTheme.CreateCard(16, 14, 528, 262);
            ContentPanel.Controls.Add(card);

            _lblSummary = AddLabel(card, "Đang kết nối tới GitHub Releases để kiểm tra phiên bản mới...", 14, 14, 500, 44, bold: true);

            AddLabel(card, "Nội dung phiên bản / ghi chú:", 14, 64, 300, 20, muted: true);
            _txtNotes = new TextBox
            {
                Left = 14,
                Top = 86,
                Width = 500,
                Height = 104,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = ModernTheme.Surface,
                BorderStyle = BorderStyle.FixedSingle,
                Text = "Đang tải thông tin phát hành..."
            };
            card.Controls.Add(_txtNotes);

            _lblProgress = AddLabel(card, "", 14, 200, 500, 22, muted: true);
            _bar = new ProgressBar
            {
                Left = 14,
                Top = 226,
                Width = 500,
                Height = 18,
                Style = ProgressBarStyle.Marquee,
                MarqueeAnimationSpeed = 25
            };
            card.Controls.Add(_bar);

            _btnAction = ModernTheme.CreatePrimaryButton("Tải & cập nhật ngay", host, 175);
            _btnAction.Left = FooterPanel.Width - 302;
            _btnAction.Top = 11;
            _btnAction.Enabled = false;
            _btnAction.Click += OnActionClick;
            FooterPanel.Controls.Add(_btnAction);

            _btnClose = ModernTheme.CreateSecondaryButton("Đóng", 110);
            _btnClose.Left = FooterPanel.Width - 118;
            _btnClose.Top = 11;
            _btnClose.Click += (s, e) =>
            {
                if (_downloading && _client != null)
                {
                    _btnClose.Enabled = false;
                    _lblProgress.Text = "Đang hủy tải...";
                    try { _client.CancelAsync(); } catch { }
                }
                else
                {
                    Close();
                }
            };
            FooterPanel.Controls.Add(_btnClose);
            CancelButton = _btnClose;

            Shown += async (s, e) => await CheckNowAsync();
        }

        async void OnActionClick(object sender, EventArgs e)
        {
            if (_checkFailed)
            {
                _checkFailed = false;
                _btnAction.Enabled = false;
                _btnAction.Text = "Tải & cập nhật ngay";
                _lblSummary.ForeColor = ModernTheme.TextPrimary;
                _lblSummary.Text = "Đang kết nối lại tới GitHub Releases...";
                _bar.Style = ProgressBarStyle.Marquee;
                await CheckNowAsync();
            }
            else
            {
                StartDownload();
            }
        }

        async Task CheckNowAsync()
        {
            try
            {
                _checkFailed = false;
                _manifest = await Task.Run(() => UpdateClient.FetchManifest(_host));
                _bar.Style = ProgressBarStyle.Continuous;
                _bar.Value = 0;

                if (!UpdateClient.IsNewerAvailable(_manifest.LatestVersion, _currentVersion))
                {
                    _lblSummary.Text = "Bạn đang sử dụng phiên bản mới nhất (" + AppInfo.FormatDisplayVersion(_currentVersion) + ").";
                    _lblSummary.ForeColor = ModernTheme.SuccessText;
                    _txtNotes.Text = string.IsNullOrWhiteSpace(_manifest.ReleaseNotes)
                        ? "Không có bản cập nhật mới hơn trên GitHub Releases."
                        : _manifest.ReleaseNotes;
                    _lblProgress.Text = "Nguồn: " + AppInfo.ReleasePageUrl;
                    _btnAction.Visible = false;
                    return;
                }

                _lblSummary.ForeColor = ModernTheme.TextPrimary;
                _lblSummary.Text = "Có phiên bản mới: " + _manifest.DisplayVersion + " (đang dùng " + AppInfo.FormatDisplayVersion(_currentVersion) + ")";
                _txtNotes.Text = string.IsNullOrWhiteSpace(_manifest.ReleaseNotes)
                    ? "Bấm 'Tải & cập nhật ngay' để tải bộ cài từ GitHub Releases, xác thực mã SHA-256 rồi tự động cài đặt sau khi bạn đóng " + (_host == OfficeHostKind.Excel ? "Excel" : "Word") + "."
                    : _manifest.ReleaseNotes;
                _lblProgress.Text = "Tệp: " + _manifest.InstallerFileName + " • Xác thực SHA-256 tự động";
                _btnAction.Visible = true;
                _btnAction.Text = "Tải & cập nhật ngay";
                _btnAction.Enabled = true;
            }
            catch (Exception ex)
            {
                _checkFailed = true;
                _bar.Style = ProgressBarStyle.Continuous;
                _bar.Value = 0;
                _lblSummary.Text = "Không kiểm tra được cập nhật từ GitHub.";
                _lblSummary.ForeColor = ModernTheme.WarningText;
                _txtNotes.Text = ex.Message + Environment.NewLine + Environment.NewLine + "Hãy kiểm tra kết nối Internet hoặc mở trực tiếp: " + AppInfo.ReleasePageUrl;
                _lblProgress.Text = "Có thể bấm Thử lại.";
                _btnAction.Visible = true;
                _btnAction.Text = "Thử lại";
                _btnAction.Enabled = true;
            }
        }

        void StartDownload()
        {
            if (_manifest == null || _downloading) return;
            _downloading = true;
            _btnAction.Enabled = false;
            _btnClose.Text = "Hủy tải";
            _bar.Style = ProgressBarStyle.Marquee;
            _lblProgress.Text = "Đang tải bộ cài từ GitHub Releases...";
            _downloadWatch = Stopwatch.StartNew();

            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            _client = new WebClient();
            _client.Headers[HttpRequestHeader.UserAgent] = "TienIchOffice-Update/" + AppInfo.Version;
            _client.DownloadProgressChanged += (s, e) =>
            {
                double secs = Math.Max(0.2, _downloadWatch.Elapsed.TotalSeconds);
                double kbps = (e.BytesReceived / 1024.0) / secs;
                string speed = kbps >= 1024 ? (kbps / 1024.0).ToString("0.0") + " MB/s" : kbps.ToString("0") + " KB/s";
                if (e.TotalBytesToReceive > 0)
                {
                    _bar.Style = ProgressBarStyle.Continuous;
                    _bar.Minimum = 0;
                    _bar.Maximum = 100;
                    _bar.Value = Math.Max(0, Math.Min(100, e.ProgressPercentage));
                    _lblProgress.Text = string.Format("Đang tải... {0}% ({1} / {2}) • {3}",
                        e.ProgressPercentage, FormatBytes(e.BytesReceived), FormatBytes(e.TotalBytesToReceive), speed);
                }
                else
                {
                    _lblProgress.Text = string.Format("Đang tải... {0} • {1}", FormatBytes(e.BytesReceived), speed);
                }
            };
            _client.DownloadDataCompleted += (s, e) =>
            {
                _downloading = false;
                _btnClose.Text = "Đóng";
                _btnClose.Enabled = true;

                if (e.Cancelled)
                {
                    _lblProgress.Text = "Đã hủy tải bộ cài.";
                    _bar.Style = ProgressBarStyle.Continuous;
                    _bar.Value = 0;
                    _btnAction.Enabled = true;
                    return;
                }
                if (e.Error != null)
                {
                    _lblProgress.Text = "Tải thất bại: " + e.Error.Message;
                    _bar.Style = ProgressBarStyle.Continuous;
                    _bar.Value = 0;
                    _btnAction.Enabled = true;
                    return;
                }

                try
                {
                    _lblProgress.Text = "Đang xác thực mã SHA-256...";
                    Refresh();
                    string savedPath = UpdateClient.SaveVerifiedInstaller(_manifest, e.Result);
                    _lblProgress.Text = "SHA-256 hợp lệ! Đang mở trình cài đặt...";
                    Process.Start(new ProcessStartInfo(savedPath, "--wait-for-office")
                    {
                        UseShellExecute = true,
                        WindowStyle = ProcessWindowStyle.Normal
                    });
                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch (Exception ex)
                {
                    _lblProgress.Text = "Xác thực thất bại.";
                    MessageBox.Show(this, ex.Message, "Cập nhật", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    _btnAction.Enabled = true;
                }
            };

            try
            {
                _client.DownloadDataAsync(new Uri(_manifest.DownloadUrl));
            }
            catch (Exception ex)
            {
                _downloading = false;
                _lblProgress.Text = "Lỗi: " + ex.Message;
                _btnAction.Enabled = true;
            }
        }

        static string FormatBytes(long bytes)
        {
            if (bytes < 1024) return bytes + " B";
            if (bytes < 1024 * 1024) return (bytes / 1024.0).ToString("0.0") + " KB";
            return (bytes / (1024.0 * 1024.0)).ToString("0.0") + " MB";
        }
    }
}
