using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using TienIchOffice.Core.Codes;
using TienIchOffice.Core.Settings;
using TienIchOffice.Core.Text;

namespace TienIchOffice.Core.UI
{
    public sealed class VietQrForm : ModernForm
    {
        readonly IReadOnlyList<BankInfo> _allBanks;
        readonly ComboBox _cbBanks;
        readonly TextBox _txtSearch;
        readonly TextBox _txtAccount;
        readonly TextBox _txtAccountName;
        readonly TextBox _txtAmount;
        readonly Label _lblAmountHint;
        readonly TextBox _txtMemo;
        readonly PictureBox _picPreview;
        readonly Label _lblStatus;
        readonly Button _btnCopyImg;

        byte[] _lastImageBytes;
        OfficeImage _lastImageInfo;
        string _lastUrl;

        public VietQrForm(OfficeHostKind host, AppPreferences prefs, Action<byte[], OfficeImage> onInsertImage)
            : base(host, "Thanh toán VietQR", "Tạo & xem trước mã QR chuyển khoản chuẩn Napas 247 (img.vietqr.io)", 760, 540)
        {
            _allBanks = CodeService.GetBanks();

            var leftCard = ModernTheme.CreateCard(16, 14, 412, 382);
            ContentPanel.Controls.Add(leftCard);

            AddLabel(leftCard, "Tìm nhanh ngân hàng (tên hoặc mã BIN):", 14, 12, 384, 20, bold: true);
            _txtSearch = new TextBox { Left = 14, Top = 35, Width = 384 };
            leftCard.Controls.Add(_txtSearch);

            AddLabel(leftCard, "Ngân hàng thụ hưởng:", 14, 66, 384, 20, bold: true);
            _cbBanks = new ComboBox { Left = 14, Top = 89, Width = 384, DropDownStyle = ComboBoxStyle.DropDownList };
            leftCard.Controls.Add(_cbBanks);

            AddLabel(leftCard, "Số tài khoản (1–19 ký tự chữ/số):", 14, 122, 384, 20, bold: true);
            _txtAccount = new TextBox { Left = 14, Top = 145, Width = 384, Text = prefs.BankAccount };
            leftCard.Controls.Add(_txtAccount);

            AddLabel(leftCard, "Tên chủ tài khoản (tùy chọn, hiện dưới mã QR):", 14, 178, 384, 20, bold: true);
            _txtAccountName = new TextBox { Left = 14, Top = 201, Width = 384, MaxLength = 60, Text = prefs.BankAccountName };
            leftCard.Controls.Add(_txtAccountName);

            AddLabel(leftCard, "Số tiền VND (tùy chọn, vd 50000 hoặc 50.000):", 14, 234, 384, 20, bold: true);
            _txtAmount = new TextBox { Left = 14, Top = 257, Width = 384 };
            _txtAmount.TextChanged += (s, e) => UpdateAmountHint();
            leftCard.Controls.Add(_txtAmount);

            _lblAmountHint = AddLabel(leftCard, "Để trống nếu muốn người chuyển tự nhập số tiền.", 14, 284, 384, 20, muted: true);

            AddLabel(leftCard, "Nội dung chuyển khoản (tối đa 50 ký tự, tự bỏ dấu):", 14, 310, 384, 20, bold: true);
            _txtMemo = new TextBox { Left = 14, Top = 333, Width = 384, MaxLength = 50 };
            leftCard.Controls.Add(_txtMemo);

            var rightCard = ModernTheme.CreateCard(440, 14, 304, 382);
            ContentPanel.Controls.Add(rightCard);
            AddLabel(rightCard, "Xem trước mã VietQR (nhấp đúp phóng to)", 12, 10, 280, 22, bold: true);

            _picPreview = new PictureBox
            {
                Left = 16,
                Top = 38,
                Width = 272,
                Height = 272,
                SizeMode = PictureBoxSizeMode.Zoom,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Cursor = Cursors.Hand
            };
            _picPreview.DoubleClick += (s, e) => ShowZoomedPreview(_picPreview.Image, "Xem trước mã VietQR");
            rightCard.Controls.Add(_picPreview);

            _lblStatus = AddLabel(rightCard, "Nhập thông tin rồi bấm Xem trước QR hoặc Tạo & chèn.", 14, 316, 276, 36, muted: true);

            _btnCopyImg = ModernTheme.CreateSecondaryButton("Sao chép ảnh QR", 140, 28);
            _btnCopyImg.Left = 148;
            _btnCopyImg.Top = 348;
            _btnCopyImg.Enabled = false;
            _btnCopyImg.Click += (s, e) => CopyPreviewImage();
            rightCard.Controls.Add(_btnCopyImg);

            BindBanks(prefs.BankBin);
            _txtSearch.TextChanged += (s, e) => BindBanks((_cbBanks.SelectedItem as BankInfo)?.Bin ?? prefs.BankBin);

            var btnSaveDefault = ModernTheme.CreateSecondaryButton("Lưu TK mặc định", 145);
            btnSaveDefault.Left = 16;
            btnSaveDefault.Top = 11;
            btnSaveDefault.Click += (s, e) =>
            {
                var bank = _cbBanks.SelectedItem as BankInfo;
                if (bank == null) return;
                prefs.BankBin = bank.Bin;
                prefs.BankAccount = _txtAccount.Text.Trim();
                prefs.BankAccountName = _txtAccountName.Text.Trim();
                prefs.Save(host);
                _lblStatus.Text = "Đã lưu ngân hàng & tài khoản mặc định.";
                _lblStatus.ForeColor = ModernTheme.SuccessText;
            };
            FooterPanel.Controls.Add(btnSaveDefault);

            var btnPreview = ModernTheme.CreateSecondaryButton("Xem trước QR", 130);
            btnPreview.Left = 172;
            btnPreview.Top = 11;
            btnPreview.Click += async (s, e) => await LoadQrAsync(insertAfter: false, onInsertImage: null);
            FooterPanel.Controls.Add(btnPreview);

            var btnInsert = ModernTheme.CreatePrimaryButton("Tạo & chèn QR", host, 155);
            btnInsert.Left = FooterPanel.Width - 280;
            btnInsert.Top = 11;
            btnInsert.Click += async (s, e) => await LoadQrAsync(insertAfter: true, onInsertImage: onInsertImage);
            FooterPanel.Controls.Add(btnInsert);
            AcceptButton = btnInsert;

            var btnClose = ModernTheme.CreateSecondaryButton("Đóng", 105);
            btnClose.Left = FooterPanel.Width - 118;
            btnClose.Top = 11;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;

            FormClosed += (s, e) =>
            {
                var img = _picPreview.Image;
                _picPreview.Image = null;
                img?.Dispose();
            };
        }

        void UpdateAmountHint()
        {
            string digits = Regex.Replace(_txtAmount.Text.Trim(), @"[\.,\s\u00a0]", "");
            if (digits.Length == 0)
            {
                _lblAmountHint.Text = "Để trống nếu muốn người chuyển tự nhập số tiền.";
                _lblAmountHint.ForeColor = ModernTheme.TextMuted;
            }
            else if (long.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out long val) && val > 0 && digits.Length <= 13)
            {
                _lblAmountHint.Text = "Số tiền: " + val.ToString("N0", CultureInfo.GetCultureInfo("vi-VN")) + " VND";
                _lblAmountHint.ForeColor = ModernTheme.SuccessText;
            }
            else
            {
                _lblAmountHint.Text = "Số tiền phải là số nguyên dương (tối đa 13 chữ số).";
                _lblAmountHint.ForeColor = ModernTheme.WarningText;
            }
        }

        void BindBanks(string preferredBin)
        {
            string q = VietnameseTextTools.StripAccents(_txtSearch.Text.Trim()).ToLowerInvariant();
            var filtered = string.IsNullOrEmpty(q)
                ? _allBanks
                : _allBanks.Where(b => VietnameseTextTools.StripAccents(b.Name).ToLowerInvariant().Contains(q) || b.Bin.Contains(q)).ToList();

            _cbBanks.BeginUpdate();
            _cbBanks.Items.Clear();
            foreach (var b in filtered) _cbBanks.Items.Add(b);
            var selected = filtered.FirstOrDefault(b => b.Bin == preferredBin) ?? filtered.FirstOrDefault();
            if (selected != null) _cbBanks.SelectedItem = selected;
            _cbBanks.EndUpdate();
        }

        void CopyPreviewImage()
        {
            if (_picPreview.Image == null) return;
            try
            {
                Clipboard.SetImage(_picPreview.Image);
                _lblStatus.Text = "Đã sao chép ảnh mã VietQR vào clipboard.";
                _lblStatus.ForeColor = ModernTheme.SuccessText;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Sao chép ảnh", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        async Task LoadQrAsync(bool insertAfter, Action<byte[], OfficeImage> onInsertImage)
        {
            try
            {
                var bank = _cbBanks.SelectedItem as BankInfo;
                if (bank == null) throw new ArgumentException("Hãy chọn ngân hàng.");
                string url = CodeService.BuildVietQrUrl(bank.Bin, _txtAccount.Text, _txtAmount.Text, _txtMemo.Text, _txtAccountName.Text);

                if (_lastUrl != url || _lastImageBytes == null)
                {
                    Enabled = false;
                    Cursor = Cursors.WaitCursor;
                    _lblStatus.ForeColor = ModernTheme.TextMuted;
                    _lblStatus.Text = "Đang tải mã VietQR từ img.vietqr.io...";
                    byte[] bytes = null;
                    OfficeImage info = null;
                    Bitmap previewBmp = null;
                    await Task.Run(() =>
                    {
                        bytes = CodeService.DownloadImage(url, out info);
                        previewBmp = OfficeImage.ToBitmap(bytes, info, svgScale: 1.5f);
                    });
                    _lastUrl = url;
                    _lastImageBytes = bytes;
                    _lastImageInfo = info;

                    var old = _picPreview.Image;
                    _picPreview.Image = previewBmp;
                    old?.Dispose();
                    _btnCopyImg.Enabled = true;

                    _lblStatus.ForeColor = ModernTheme.SuccessText;
                    _lblStatus.Text = string.Format("Sẵn sàng ({0} • {1}×{2}). Nhấp đúp để phóng to.",
                        info.IsSvg ? "SVG sắc nét" : "PNG", info.Width, info.Height);
                }

                if (insertAfter && onInsertImage != null)
                {
                    onInsertImage(_lastImageBytes, _lastImageInfo);
                    DialogResult = DialogResult.OK;
                    Close();
                }
            }
            catch (Exception ex)
            {
                _lblStatus.ForeColor = ModernTheme.WarningText;
                _lblStatus.Text = "Lỗi: " + ex.Message;
                MessageBox.Show(this, ex.Message, "VietQR", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                Cursor = Cursors.Default;
                Enabled = true;
            }
        }

        internal static void ShowZoomedPreview(Image source, string title)
        {
            if (source == null) return;
            using (var zoom = new Form
            {
                Text = title,
                ClientSize = new Size(520, 580),
                StartPosition = FormStartPosition.CenterParent,
                BackColor = Color.White
            })
            using (var clone = new Bitmap(source))
            {
                zoom.Controls.Add(new PictureBox
                {
                    Dock = DockStyle.Fill,
                    SizeMode = PictureBoxSizeMode.Zoom,
                    Image = clone
                });
                zoom.ShowDialog();
            }
        }
    }

    public sealed class BarcodeQrForm : ModernForm
    {
        readonly ComboBox _cbKind;
        readonly TextBox _txtData;
        readonly PictureBox _picPreview;
        readonly Label _lblHint;
        readonly Label _lblStatus;
        readonly Button _btnCopyImg;
        byte[] _lastBytes;
        OfficeImage _lastInfo;
        string _lastUrl;

        static readonly (string Code, string Label, string Hint)[] Kinds =
        {
            ("code128", "Code 128", "Nhận ký tự ASCII (32–126), tối đa 80 ký tự. Nguồn: bwipjs-api.metafloor.com."),
            ("code39", "Code 39", "Nhận chữ HOA A–Z, số 0–9 và - . khoảng trắng $ / + %, tối đa 80 ký tự."),
            ("ean13", "EAN-13", "Nhận đúng 12 chữ số (tự tính số kiểm tra) hoặc 13 chữ số hợp lệ."),
            ("qr", "QR tiếng Việt", "Hỗ trợ tiếng Việt UTF-8, tối đa 2.000 byte. Nguồn: api.qrserver.com.")
        };

        public BarcodeQrForm(OfficeHostKind host, string initialKind, string initialText, Action<string, byte[], OfficeImage> onInsert)
            : base(host, "Tạo mã vạch & mã QR", "Xem trước và chèn ảnh mã độ phân giải cao vào tài liệu", 680, 460)
        {
            var left = ModernTheme.CreateCard(16, 14, 344, 305);
            ContentPanel.Controls.Add(left);

            AddLabel(left, "Loại mã:", 14, 14, 316, 20, bold: true);
            _cbKind = new ComboBox { Left = 14, Top = 38, Width = 316, DropDownStyle = ComboBoxStyle.DropDownList };
            foreach (var k in Kinds) _cbKind.Items.Add(k.Label);
            int idx = Array.FindIndex(Kinds, k => k.Code == (initialKind ?? "").ToLowerInvariant());
            _cbKind.SelectedIndex = idx >= 0 ? idx : 0;
            left.Controls.Add(_cbKind);

            AddLabel(left, "Nội dung mã:", 14, 76, 316, 20, bold: true);
            _txtData = new TextBox
            {
                Left = 14,
                Top = 100,
                Width = 316,
                Height = 115,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                Text = initialText ?? ""
            };
            left.Controls.Add(_txtData);

            _lblHint = AddLabel(left, Kinds[_cbKind.SelectedIndex].Hint, 14, 224, 316, 66, muted: true);
            _cbKind.SelectedIndexChanged += (s, e) => _lblHint.Text = Kinds[_cbKind.SelectedIndex].Hint;

            var right = ModernTheme.CreateCard(372, 14, 292, 305);
            ContentPanel.Controls.Add(right);
            AddLabel(right, "Xem trước (nhấp đúp phóng to)", 12, 10, 268, 20, bold: true);
            _picPreview = new PictureBox
            {
                Left = 14,
                Top = 36,
                Width = 264,
                Height = 204,
                SizeMode = PictureBoxSizeMode.Zoom,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Cursor = Cursors.Hand
            };
            _picPreview.DoubleClick += (s, e) => VietQrForm.ShowZoomedPreview(_picPreview.Image, "Xem trước mã");
            right.Controls.Add(_picPreview);

            _lblStatus = AddLabel(right, "Bấm Xem trước hoặc Tạo & chèn mã.", 14, 246, 264, 22, muted: true);
            _btnCopyImg = ModernTheme.CreateSecondaryButton("Sao chép ảnh", 126, 28);
            _btnCopyImg.Left = 152;
            _btnCopyImg.Top = 270;
            _btnCopyImg.Enabled = false;
            _btnCopyImg.Click += (s, e) =>
            {
                if (_picPreview.Image != null)
                {
                    try { Clipboard.SetImage(_picPreview.Image); _lblStatus.Text = "Đã sao chép ảnh mã."; }
                    catch { }
                }
            };
            right.Controls.Add(_btnCopyImg);

            var btnPreview = ModernTheme.CreateSecondaryButton("Xem trước", 120);
            btnPreview.Left = 16;
            btnPreview.Top = 11;
            btnPreview.Click += async (s, e) => await GenerateAsync(false, null);
            FooterPanel.Controls.Add(btnPreview);

            var btnInsert = ModernTheme.CreatePrimaryButton("Tạo & chèn mã", host, 150);
            btnInsert.Left = FooterPanel.Width - 274;
            btnInsert.Top = 11;
            btnInsert.Click += async (s, e) => await GenerateAsync(true, onInsert);
            FooterPanel.Controls.Add(btnInsert);
            AcceptButton = btnInsert;

            var btnClose = ModernTheme.CreateSecondaryButton("Đóng", 105);
            btnClose.Left = FooterPanel.Width - 118;
            btnClose.Top = 11;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;

            FormClosed += (s, e) =>
            {
                var img = _picPreview.Image;
                _picPreview.Image = null;
                img?.Dispose();
            };
        }

        async Task GenerateAsync(bool insertAfter, Action<string, byte[], OfficeImage> onInsert)
        {
            try
            {
                string kind = Kinds[_cbKind.SelectedIndex].Code;
                string url = CodeService.BuildCodeUrl(kind, _txtData.Text.Trim());
                if (_lastUrl != url || _lastBytes == null)
                {
                    Enabled = false;
                    Cursor = Cursors.WaitCursor;
                    _lblStatus.Text = "Đang tạo mã...";
                    byte[] bytes = null;
                    OfficeImage info = null;
                    Bitmap bmp = null;
                    await Task.Run(() =>
                    {
                        bytes = CodeService.DownloadImage(url, out info);
                        bmp = OfficeImage.ToBitmap(bytes, info, svgScale: 1.5f);
                    });
                    _lastUrl = url;
                    _lastBytes = bytes;
                    _lastInfo = info;

                    var old = _picPreview.Image;
                    _picPreview.Image = bmp;
                    old?.Dispose();
                    _btnCopyImg.Enabled = true;
                    _lblStatus.Text = "Sẵn sàng (" + info.Width + "×" + info.Height + " px).";
                }
                if (insertAfter && onInsert != null)
                {
                    onInsert(kind, _lastBytes, _lastInfo);
                    DialogResult = DialogResult.OK;
                    Close();
                }
            }
            catch (Exception ex)
            {
                _lblStatus.Text = "Lỗi tạo mã.";
                MessageBox.Show(this, ex.Message, "Tạo mã", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                Cursor = Cursors.Default;
                Enabled = true;
            }
        }
    }
}
