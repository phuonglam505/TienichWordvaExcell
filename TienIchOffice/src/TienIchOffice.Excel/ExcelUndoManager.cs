using System;
using System.Collections.Generic;

namespace TienIchExcel
{
    public sealed class CellSnapshot
    {
        public string WorkbookName;
        public string SheetName;
        public string Address;
        public object BeforeValue;
        public object AfterValue;
        public string BeforeNumberFormat;
        public bool IsColorRule;
        public int BeforeColorIndex;
        public int BeforeInteriorColor;
    }

    public sealed class UndoEntry
    {
        public string Title;
        public List<CellSnapshot> Cells = new List<CellSnapshot>();
    }

    public static class ExcelUndoManager
    {
        const int MaxHistory = 20;
        static readonly List<UndoEntry> History = new List<UndoEntry>();
        static UndoEntry _pending;

        public static int Count => History.Count;

        public static void BeginCells(dynamic range, int extraRightColumns, string title)
        {
            _pending = new UndoEntry { Title = title };
            dynamic target = extraRightColumns > 0 ? range.Resize(range.Rows.Count, range.Columns.Count + extraRightColumns) : range;
            string wbName = (string)target.Worksheet.Parent.Name;
            string wsName = (string)target.Worksheet.Name;
            foreach (dynamic cell in target.Cells)
            {
                _pending.Cells.Add(new CellSnapshot
                {
                    WorkbookName = wbName,
                    SheetName = wsName,
                    Address = (string)cell.Address(false, false),
                    BeforeValue = cell.Formula,
                    BeforeNumberFormat = Convert.ToString(cell.NumberFormat)
                });
            }
        }

        public static void CommitCells(dynamic app)
        {
            if (_pending == null) return;
            try
            {
                foreach (var snap in _pending.Cells)
                {
                    dynamic cell = ResolveCell(app, snap);
                    if (cell != null) snap.AfterValue = cell.Formula;
                }
                History.Add(_pending);
                if (History.Count > MaxHistory) History.RemoveAt(0);
            }
            finally
            {
                _pending = null;
            }
        }

        public static void CancelPending() => _pending = null;

        public static void RecordColorSnapshots(List<CellSnapshot> snapshots, string title)
        {
            if (snapshots == null || snapshots.Count == 0) return;
            History.Add(new UndoEntry { Title = title, Cells = snapshots });
            if (History.Count > MaxHistory) History.RemoveAt(0);
        }

        public static string UndoLast(dynamic app)
        {
            if (History.Count == 0)
                throw new InvalidOperationException("Chưa có thao tác nào của Tiện ích Excel để hoàn tác trong phiên này.");

            UndoEntry entry = History[History.Count - 1];

            // Verify target cells still exist and were not modified after add-in action
            foreach (var snap in entry.Cells)
            {
                dynamic cell = ResolveCell(app, snap);
                if (cell == null)
                    throw new InvalidOperationException("Không tìm thấy sổ tính hoặc trang tính chứa vùng đã sửa (" + snap.WorkbookName + " / " + snap.SheetName + ").");
                if (!snap.IsColorRule)
                {
                    string current = Convert.ToString(cell.Formula) ?? "";
                    string expected = Convert.ToString(snap.AfterValue) ?? "";
                    if (!string.Equals(current, expected, StringComparison.Ordinal))
                        throw new InvalidOperationException("Ô " + snap.Address + " đã bị chỉnh sửa sau thao tác tiện ích; đã dừng hoàn tác để tránh mất dữ liệu mới.");
                }
            }

            bool oldScreen = app.ScreenUpdating;
            bool oldEvents = app.EnableEvents;
            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                foreach (var snap in entry.Cells)
                {
                    dynamic cell = ResolveCell(app, snap);
                    if (snap.IsColorRule)
                    {
                        if (snap.BeforeColorIndex == -4142) cell.Interior.ColorIndex = -4142;
                        else cell.Interior.Color = snap.BeforeInteriorColor;
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(snap.BeforeNumberFormat))
                            cell.NumberFormat = snap.BeforeNumberFormat;
                        cell.Formula = snap.BeforeValue;
                    }
                }
                History.RemoveAt(History.Count - 1);
                return "Đã hoàn tác: " + entry.Title + " (còn " + History.Count + " bước trong lịch sử).";
            }
            finally
            {
                app.ScreenUpdating = oldScreen;
                app.EnableEvents = oldEvents;
            }
        }

        static dynamic ResolveCell(dynamic app, CellSnapshot snap)
        {
            try
            {
                dynamic wb = app.Workbooks[snap.WorkbookName];
                dynamic ws = wb.Worksheets[snap.SheetName];
                return ws.Range[snap.Address];
            }
            catch { return null; }
        }
    }
}
