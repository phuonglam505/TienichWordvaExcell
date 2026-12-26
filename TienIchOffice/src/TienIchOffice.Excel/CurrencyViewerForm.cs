using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using TienIchOffice.Core;
using TienIchOffice.Core.Lookup;
using TienIchOffice.Core.Text;
using TienIchOffice.Core.UI;

namespace TienIchExcel
{
    public sealed class CurrencyViewerForm : ModernForm
    {
        readonly TextBox _txtSearch;
        readonly Label _lblMeta;
        readonly CheckBox _chkIncludeSource;
        readonly DataGridView _grid;
        readonly Button _btnCopySelected;
        readonly Button _btnCopyAll;
        readonly Button _btnRefresh;

        CurrencyRateTable _table;

        public CurrencyViewerForm()
            : base(OfficeHostKind.Excel, "Tỷ giá ngoại tệ Vietcombank", "Nguồn chính thức Vietcombank • Đơn vị: VND cho 1 ngoại tệ (chỉ để tham khảo)", 760, 540, resizable: true)
        {
            var topBar = new Panel { Dock = DockStyle.Top, Height = 56, BackColor = ModernTheme.Surface };
            ContentPanel.Controls.Add(topBar);

            AddLabel(topBar, "Tìm nhanh mã / tên ngoại tệ:", 0, 14, 212, 22, bold: true);
            _txtSearch = new TextBox { Left = 216, Top = 11, Width = 196 };
            _txtSearch.TextChanged += (s, e) => RenderRows();
            topBar.Controls.Add(_txtSearch);

            _lblMeta = AddLabel(topBar, "Đang tải tỷ giá từ Vietcombank...", 426, 6, 300, 44, muted: true);
            _lblMeta.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            _grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = true,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                GridColor = ModernTheme.Border,
                EnableHeadersVisualStyles = false
            };
            _grid.ColumnHeadersDefaultCellStyle.BackColor = ModernTheme.AccentFor(OfficeHostKind.Excel);
            _grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            _grid.ColumnHeadersDefaultCellStyle.Font = ModernTheme.BoldFont;
            _grid.ColumnHeadersHeight = 42;
            _grid.DefaultCellStyle.Font = ModernTheme.BodyFont;
            _grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(220, 252, 231);
            _grid.DefaultCellStyle.SelectionForeColor = ModernTheme.TextPrimary;
            _grid.RowTemplate.Height = 28;

            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Code", HeaderText = "Mã", FillWeight = 12 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Name", HeaderText = "Tên ngoại tệ", FillWeight = 34 });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "BuyCash", HeaderText = "Mua tiền mặt", FillWeight = 18, DefaultCellStyle = { Alignment = DataGridViewContentAlignment.MiddleRight } });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "BuyTransfer", HeaderText = "Mua chuyển khoản", FillWeight = 18, DefaultCellStyle = { Alignment = DataGridViewContentAlignment.MiddleRight } });
            _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Sell", HeaderText = "Bán", FillWeight = 18, DefaultCellStyle = { Alignment = DataGridViewContentAlignment.MiddleRight } });

            _grid.KeyDown += (s, e) =>
            {
                if (e.Control && e.KeyCode == Keys.C)
                {
                    CopyRates(selectedOnly: true);
                    e.Handled = true;
                }
            };

            ContentPanel.Controls.Add(_grid);
            _grid.BringToFront();

            _chkIncludeSource = new CheckBox
            {
                Text = "Kèm nguồn & thời điểm công bố",
                Checked = true,
                Left = 16,
                Top = 18,
                AutoSize = true,
                UseMnemonic = false
            };
            FooterPanel.Controls.Add(_chkIncludeSource);

            _btnRefresh = ModernTheme.CreateSecondaryButton("Cập nhật", 96);
            _btnRefresh.Left = 248;
            _btnRefresh.Top = 11;
            _btnRefresh.Click += async (s, e) => await LoadRatesAsync(force: true);
            FooterPanel.Controls.Add(_btnRefresh);

            _btnCopySelected = ModernTheme.CreateSecondaryButton("Chép dòng chọn", 132);
            _btnCopySelected.Left = FooterPanel.Width - 394;
            _btnCopySelected.Top = 11;
            _btnCopySelected.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            _btnCopySelected.Click += (s, e) => CopyRates(selectedOnly: true);
            FooterPanel.Controls.Add(_btnCopySelected);

            _btnCopyAll = ModernTheme.CreatePrimaryButton("Chép toàn bảng", OfficeHostKind.Excel, 138);
            _btnCopyAll.Left = FooterPanel.Width - 254;
            _btnCopyAll.Top = 11;
            _btnCopyAll.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            _btnCopyAll.Click += (s, e) => CopyRates(selectedOnly: false);
            FooterPanel.Controls.Add(_btnCopyAll);

            var btnClose = ModernTheme.CreateSecondaryButton("Đóng", 96);
            btnClose.Left = FooterPanel.Width - 108;
            btnClose.Top = 11;
            btnClose.Anchor = AnchorStyles.Right | AnchorStyles.Top;
            btnClose.Click += (s, e) => Close();
            FooterPanel.Controls.Add(btnClose);
            CancelButton = btnClose;

            Shown += async (s, e) => await LoadRatesAsync(force: false);
        }

        async Task LoadRatesAsync(bool force)
        {
            try
            {
                _btnRefresh.Enabled = false;
                _lblMeta.Text = "Đang tải tỷ giá từ Vietcombank...";
                _table = await Task.Run(() => CurrencyService.GetRates(force));
                _lblMeta.Text = "Công bố: " + _table.PublishedAt.ToString("dd/MM/yyyy HH:mm:ss") + Environment.NewLine
                              + "Tải lúc: " + _table.RetrievedAt.ToString("HH:mm:ss") + " (cache 5 phút)";
                RenderRows();
            }
            catch (Exception ex)
            {
                _lblMeta.Text = "Lỗi tải tỷ giá.";
                MessageBox.Show(this, ex.Message, "Xem tỷ giá Vietcombank", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                _btnRefresh.Enabled = true;
            }
        }

        void RenderRows()
        {
            if (_table == null) return;
            string q = VietnameseTextTools.StripAccents(_txtSearch.Text.Trim()).ToLowerInvariant();
            var major = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "USD", "EUR", "JPY", "GBP", "AUD" };

            _grid.Rows.Clear();
            foreach (var r in _table.Rows)
            {
                if (!string.IsNullOrEmpty(q) &&
                    !r.Code.ToLowerInvariant().Contains(q) &&
                    !VietnameseTextTools.StripAccents(r.Name).ToLowerInvariant().Contains(q))
                    continue;

                int idx = _grid.Rows.Add(r.Code, r.Name, r.BuyCash, r.BuyTransfer, r.Sell);
                if (major.Contains(r.Code))
                {
                    _grid.Rows[idx].DefaultCellStyle.BackColor = Color.FromArgb(240, 253, 244);
                    _grid.Rows[idx].DefaultCellStyle.Font = ModernTheme.BoldFont;
                }
            }
        }

        void CopyRates(bool selectedOnly)
        {
            if (_table == null) return;
            try
            {
                List<string> codes = null;
                if (selectedOnly)
                {
                    codes = _grid.SelectedRows
                        .Cast<DataGridViewRow>()
                        .Select(r => Convert.ToString(r.Cells["Code"].Value))
                        .Where(c => !string.IsNullOrEmpty(c))
                        .ToList();
                    if (codes.Count == 0)
                    {
                        MessageBox.Show(this, "Hãy chọn ít nhất 1 dòng tỷ giá để sao chép.", "Xem tỷ giá", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                }
                string tsv = CurrencyService.BuildCopyTsv(_table, codes, _chkIncludeSource.Checked);
                Clipboard.SetText(tsv);
                _lblMeta.Text = selectedOnly
                    ? "Đã sao chép " + codes.Count + " dòng vào clipboard. Dán (Ctrl+V) vào Excel."
                    : "Đã sao chép toàn bộ bảng tỷ giá vào clipboard. Dán (Ctrl+V) vào Excel.";
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Sao chép tỷ giá", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
