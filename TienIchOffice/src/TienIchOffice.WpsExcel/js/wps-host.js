// SPDX-License-Identifier: GPL-2.0-or-later
// WPS Spreadsheets (ET) Host Bridge for TienIchOffice.WebCore v202701.01
(function (root) {
  'use strict';

  const UNDO_KEY = 'tienich_wps_undo_stack_v202701';
  const PREFS_KEY = 'tienich_excel_web_prefs_v202701';
  const UPDATE_KEY = 'tienich_wps_update_state_v202701';
  const TP_ID_KEY = 'tienich_wps_taskpane_id';
  const TP_NAV_KEY = 'tienich_wps_taskpane_nav';
  const MAX_UNDO = 20;

  function getWps() {
    if (root.wps) return root.wps;
    if (typeof window !== 'undefined' && window.wps) return window.wps;
    return null;
  }

  function getEtApp() {
    const w = getWps();
    if (w && typeof w.EtApplication === 'function') {
      const app = w.EtApplication();
      if (app) return app;
    }
    if (root.Application) return root.Application;
    throw new Error('Không kết nối được với WPS Spreadsheets (EtApplication).');
  }

  function storageGet(key) {
    try {
      const w = getWps();
      if (w && w.PluginStorage && typeof w.PluginStorage.getItem === 'function') {
        const v = w.PluginStorage.getItem(key);
        if (v !== null && v !== undefined && v !== '') return v;
      }
    } catch (_) {}
    try {
      if (typeof localStorage !== 'undefined') return localStorage.getItem(key);
    } catch (_) {}
    return null;
  }

  function storageSet(key, value) {
    try {
      const w = getWps();
      if (w && w.PluginStorage && typeof w.PluginStorage.setItem === 'function') {
        w.PluginStorage.setItem(key, value);
      }
    } catch (_) {}
    try {
      if (typeof localStorage !== 'undefined') localStorage.setItem(key, value);
    } catch (_) {}
  }

  function loadUndoStack() {
    try {
      const raw = storageGet(UNDO_KEY);
      if (!raw) return [];
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? parsed : [];
    } catch (_) {
      return [];
    }
  }

  function saveUndoStack(stack) {
    const trimmed = stack.slice(-MAX_UNDO);
    storageSet(UNDO_KEY, JSON.stringify(trimmed));
  }

  function loadPrefs() {
    const def = {
      unit: 'dong', bankBin: '970422', bankAccount: '', bankAccountName: '',
      trSource: 'vi', trTarget: 'en', trProvider: 'auto', trEmail: ''
    };
    try {
      const raw = storageGet(PREFS_KEY);
      if (raw) return Object.assign(def, JSON.parse(raw));
    } catch (_) {}
    return def;
  }

  function savePrefs(p) {
    storageSet(PREFS_KEY, JSON.stringify(p));
  }

  function getCell(rangeObj, r, c) {
    if (rangeObj.Cells && typeof rangeObj.Cells.Item === 'function') {
      return rangeObj.Cells.Item(r, c);
    }
    if (typeof rangeObj.Cells === 'function') {
      return rangeObj.Cells(r, c);
    }
    throw new Error('Không truy cập được ô trong vùng chọn WPS.');
  }

  function getRangeAt(sheet, r1, c1, r2, c2) {
    const tl = getCell(sheet, r1, c1);
    const br = getCell(sheet, r2, c2);
    if (typeof sheet.Range === 'function') return sheet.Range(tl, br);
    if (sheet.Range && typeof sheet.Range.Item === 'function') return sheet.Range.Item(tl, br);
    throw new Error('Không tạo được vùng Range trên trang tính WPS.');
  }

  function getWorksheetByIndex(wb, idx) {
    if (wb.Worksheets && typeof wb.Worksheets.Item === 'function') return wb.Worksheets.Item(idx);
    if (typeof wb.Worksheets === 'function') return wb.Worksheets(idx);
    return null;
  }

  function readRangeMatrix(rangeObj) {
    if (!rangeObj) return [];
    const rows = rangeObj.Rows ? Number(rangeObj.Rows.Count) : 1;
    const cols = rangeObj.Columns ? Number(rangeObj.Columns.Count) : 1;
    if (!rows || !cols) return [];

    // Fast path if Value2 is already populated as a scalar (1x1) or matching 2D JS array
    const v2 = rangeObj.Value2;
    if (rows === 1 && cols === 1 && v2 !== undefined && !Array.isArray(v2)) {
      return [[v2 === null ? '' : v2]];
    }
    if (Array.isArray(v2) && v2.length === rows && Array.isArray(v2[0]) && v2[0].length === cols) {
      return v2.map(row => row.map(c => (c === undefined || c === null ? '' : c)));
    }

    const out = [];
    for (let r = 1; r <= rows; r++) {
      const rowArr = [];
      for (let c = 1; c <= cols; c++) {
        const val = getCell(rangeObj, r, c).Value2;
        rowArr.push(val === undefined || val === null ? '' : val);
      }
      out.push(rowArr);
    }
    return out;
  }

  function writeRangeMatrix(app, sheet, r0, c0, matrix, recordUndo) {
    if (!matrix || !matrix.length || !matrix[0].length) return;
    const rows = matrix.length;
    const cols = matrix[0].length;
    const target = getRangeAt(sheet, r0, c0, r0 + rows - 1, c0 + cols - 1);

    if (recordUndo) {
      const prev = readRangeMatrix(target);
      const stack = loadUndoStack();
      stack.push({
        sheetName: sheet.Name,
        r0: r0,
        c0: c0,
        rows: rows,
        cols: cols,
        prev: prev
      });
      saveUndoStack(stack);
    }

    const prevUpdating = app.ScreenUpdating;
    try {
      app.ScreenUpdating = false;
      for (let r = 1; r <= rows; r++) {
        for (let c = 1; c <= cols; c++) {
          getCell(target, r, c).Value2 = matrix[r - 1][c - 1];
        }
      }
    } finally {
      try { app.ScreenUpdating = prevUpdating === undefined ? true : prevUpdating; } catch (_) {}
    }
  }

  async function rasterizeToBase64Png(url) {
    if (typeof Image === 'undefined' || typeof document === 'undefined') {
      return null;
    }
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.crossOrigin = 'anonymous';
      img.onload = () => {
        try {
          const canvas = document.createElement('canvas');
          canvas.width = img.naturalWidth || 540;
          canvas.height = img.naturalHeight || 540;
          const ctx = canvas.getContext('2d');
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          ctx.drawImage(img, 0, 0);
          const dataUrl = canvas.toDataURL('image/png');
          const b64 = dataUrl.split(',')[1] || '';
          resolve({ base64: b64, w: canvas.width, h: canvas.height });
        } catch (err) {
          reject(err);
        }
      };
      img.onerror = () => reject(new Error('Không tải được ảnh từ dịch vụ tạo mã.'));
      img.src = url;
    });
  }

  function saveTempPngFromBase64(base64) {
    const w = getWps();
    if (!w || !w.FileSystem || typeof w.FileSystem.writeAsBinaryString !== 'function') {
      return null;
    }
    let tempDir = '';
    try {
      if (w.Env && typeof w.Env.GetTempPath === 'function') tempDir = w.Env.GetTempPath();
    } catch (_) {}
    if (!tempDir) return null;
    const sep = tempDir.endsWith('\\') || tempDir.endsWith('/') ? '' : '\\';
    const filePath = tempDir + sep + 'tienich_code_' + Date.now() + '.png';
    const bin = atob(base64);
    w.FileSystem.writeAsBinaryString(filePath, bin);
    return filePath;
  }

  function findWorksheetByName(wb, name) {
    if (!wb || !wb.Worksheets) return null;
    const count = Number(wb.Worksheets.Count) || 0;
    for (let i = 1; i <= count; i++) {
      const ws = getWorksheetByIndex(wb, i);
      if (ws && ws.Name === name) return ws;
    }
    return null;
  }

  function getAddonBaseUrl() {
    if (typeof window === 'undefined' || !window.location) return '';
    const href = window.location.href.split('#')[0].split('?')[0];
    return href.replace(/[^/\\]+$/, '');
  }

  function getCachedUpdate() {
    try {
      const raw = storageGet(UPDATE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch (_) {
      return null;
    }
  }

  function saveUpdateState(info) {
    if (!info) return;
    storageSet(UPDATE_KEY, JSON.stringify(info));
    try {
      const w = getWps();
      if (w && w.ribbonUI && typeof w.ribbonUI.InvalidateControl === 'function') {
        w.ribbonUI.InvalidateControl('btnCheckUpdates');
      }
    } catch (_) {}
  }

  function openExternalUrl(url) {
    if (!url) return;
    try {
      const w = getWps();
      if (w && w.OAAssist && typeof w.OAAssist.ShellExecute === 'function') {
        w.OAAssist.ShellExecute(url);
        return;
      }
    } catch (_) {}
    if (typeof window !== 'undefined' && typeof window.open === 'function') {
      window.open(url, '_blank');
    }
  }

  function openTaskPane(tabId, notice, isError, extra) {
    const w = getWps();
    const tab = tabId || 'quick';
    const checkUpdate = !!(extra && extra.checkUpdate);
    const payload = { tab: tab, notice: notice || '', err: !!isError, checkUpdate: checkUpdate, at: Date.now() };
    storageSet(TP_NAV_KEY, JSON.stringify(payload));

    const params = new URLSearchParams({ tab: tab });
    if (notice) {
      params.set('notice', notice);
      params.set('err', isError ? '1' : '0');
    }
    if (checkUpdate) params.set('checkUpdate', '1');
    const url = getAddonBaseUrl() + 'panel.html#' + params.toString();

    if (!w) return url;
    let tp = null;
    const existingId = storageGet(TP_ID_KEY);
    if (existingId && typeof w.GetTaskPane === 'function') {
      try { tp = w.GetTaskPane(existingId); } catch (_) { tp = null; }
    }
    if (!tp && typeof w.CreateTaskPane === 'function') {
      tp = w.CreateTaskPane(url);
      if (tp && tp.ID) storageSet(TP_ID_KEY, tp.ID);
    } else if (tp) {
      try {
        if (typeof tp.Navigate === 'function') tp.Navigate(url);
      } catch (_) {}
    }
    if (tp) {
      try { tp.Width = 460; } catch (_) {}
      try { tp.Visible = true; } catch (_) {}
    }
    return url;
  }

  const hostAdapter = {
    hostLabel: 'WPS Spreadsheets',
    loadPrefs,
    savePrefs,
    getCachedUpdate,
    saveUpdateState,
    openExternalUrl,

    async readSelectionMatrix() {
      const app = getEtApp();
      const sel = app.Selection;
      if (!sel) return [];
      return readRangeMatrix(sel);
    },

    async writeSelectionMatrix(matrix) {
      const app = getEtApp();
      const sheet = app.ActiveSheet;
      const sel = app.Selection;
      if (!sheet || !sel) throw new Error('Không tìm thấy vùng đang chọn trên trang tính.');
      writeRangeMatrix(app, sheet, Number(sel.Row) || 1, Number(sel.Column) || 1, matrix, true);
    },

    async writeRightMatrix(matrix, offsetCols) {
      const app = getEtApp();
      const sheet = app.ActiveSheet;
      const sel = app.Selection;
      if (!sheet || !sel) throw new Error('Không tìm thấy vùng đang chọn trên trang tính.');
      const offset = offsetCols || 1;
      const r0 = Number(sel.Row) || 1;
      const c0 = (Number(sel.Column) || 1) + offset;
      writeRangeMatrix(app, sheet, r0, c0, matrix, true);
    },

    async insertImageUrl(url, kind, options) {
      const app = getEtApp();
      const sheet = app.ActiveSheet;
      const sel = app.Selection;
      if (!sheet || !sel) throw new Error('Không xác định được vị trí chèn ảnh.');

      const opts = options || {};
      const rowOffset = Number(opts.rowOffset) || 0;
      const colOffset = Number(opts.colOffset) || 0;
      const baseRow = (Number(sel.Row) || 1) + rowOffset;
      const baseCol = (Number(sel.Column) || 1) + colOffset;
      const targetCell = getCell(sheet, baseRow, baseCol);

      const isVietQr = kind === 'vietqr';
      const isQr = isVietQr || kind === 'qr';
      let imgSource = url;
      let heightPt = isVietQr ? 150 : (isQr ? 92 : 52);
      let widthPt = isQr ? heightPt : 165;

      try {
        const png = await rasterizeToBase64Png(url);
        if (png && png.base64) {
          const savedPath = saveTempPngFromBase64(png.base64);
          if (savedPath) imgSource = savedPath;
          if (png.h > 0 && png.w > 0) {
            heightPt = isVietQr ? 155 : (isQr ? 92 : 52);
            widthPt = Math.round(heightPt * (png.w / png.h));
          }
        }
      } catch (_) {
        // Fallback to URL directly if canvas rasterize is blocked
      }

      // Auto-fit row height so barcode/QR sits cleanly inside the target cell
      try {
        const curH = Number(targetCell.RowHeight) || 0;
        if (curH < heightPt + 6) {
          targetCell.RowHeight = Math.min(409, heightPt + 6);
        }
      } catch (_) {}

      const left = (Number(targetCell.Left) || Number(sel.Left) || 10) + 2;
      const top = (Number(targetCell.Top) || Number(sel.Top) || 10) + 2;
      const shape = sheet.Shapes.AddPicture(imgSource, false, true, left, top, widthPt, heightPt);
      if (shape) {
        try { shape.Name = 'TienIch_Code_' + baseRow + '_' + baseCol + '_' + Date.now(); } catch (_) {}
        try { shape.AlternativeText = 'TienIchExcel:4:' + kind; } catch (_) {}
        try { shape.Placement = 1; } catch (_) {}
      }
      return { row: baseRow, col: baseCol };
    },

    clearCodesNearSelection() {
      const app = getEtApp();
      const sheet = app.ActiveSheet;
      const sel = app.Selection;
      if (!sheet || !sel || !sheet.Shapes) return 0;

      const r1 = Number(sel.Row) || 1;
      const c1 = Number(sel.Column) || 1;
      const r2 = r1 + (sel.Rows ? Number(sel.Rows.Count) : 1) - 1;
      const c2 = c1 + (sel.Columns ? Number(sel.Columns.Count) : 1) - 1;
      // Cover both selected cells and the adjacent column to the right
      const targetC2 = c2 + 1;

      let removed = 0;
      const total = Number(sheet.Shapes.Count) || 0;
      for (let i = total; i >= 1; i--) {
        let sh = null;
        try {
          sh = typeof sheet.Shapes.Item === 'function' ? sheet.Shapes.Item(i) : sheet.Shapes(i);
        } catch (_) { continue; }
        if (!sh) continue;
        const alt = String(sh.AlternativeText || '');
        const nm = String(sh.Name || '');
        if (alt.indexOf('TienIchExcel:') !== 0 && nm.indexOf('TienIch_Code_') !== 0) continue;

        let match = false;
        try {
          if (sh.TopLeftCell) {
            const sr = Number(sh.TopLeftCell.Row) || 0;
            const sc = Number(sh.TopLeftCell.Column) || 0;
            if (sr >= r1 && sr <= r2 && sc >= c1 && sc <= targetC2) match = true;
          }
        } catch (_) {}
        if (!match && nm.indexOf('TienIch_Code_') === 0) {
          const parts = nm.split('_');
          const sr = Number(parts[2]) || 0;
          const sc = Number(parts[3]) || 0;
          if (sr >= r1 && sr <= r2 && sc >= c1 && sc <= targetC2) match = true;
        }
        if (match) {
          try { sh.Delete(); removed++; } catch (_) {}
        }
      }
      return removed;
    },

    async createReportSheet(baseName, headers, rows) {
      const app = getEtApp();
      const wb = app.ActiveWorkbook;
      if (!wb) throw new Error('Không có sổ tính đang mở.');

      let unique = baseName;
      let idx = 1;
      while (findWorksheetByName(wb, unique)) {
        unique = baseName + '_' + (++idx);
      }

      const ws = wb.Worksheets.Add();
      ws.Name = unique;

      const all = [headers].concat(rows || []);
      writeRangeMatrix(app, ws, 1, 1, all, false);

      try {
        const headerRng = getRangeAt(ws, 1, 1, 1, headers.length);
        if (headerRng.Font) {
          headerRng.Font.Bold = true;
          headerRng.Font.Color = 0xFFFFFF;
        }
        if (headerRng.Interior) {
          // Dark green #186A3B in BGR integer (0x3B6A18)
          headerRng.Interior.Color = 0x3B6A18;
        }
        if (ws.Columns && typeof ws.Columns.AutoFit === 'function') {
          ws.Columns.AutoFit();
        }
      } catch (_) {}
      return unique;
    },

    async undoLast() {
      const stack = loadUndoStack();
      if (!stack.length) throw new Error('Chưa có thao tác nào để hoàn tác trong phiên này.');
      const last = stack.pop();
      saveUndoStack(stack);

      const app = getEtApp();
      const wb = app.ActiveWorkbook;
      const sheet = (wb && findWorksheetByName(wb, last.sheetName)) || app.ActiveSheet;
      if (!sheet) throw new Error('Không tìm thấy trang tính để hoàn tác.');
      writeRangeMatrix(app, sheet, last.r0, last.c0, last.prev, false);
      return 'Đã hoàn tác (còn ' + stack.length + ' bước).';
    },

    exportSelectionToPdf() {
      const app = getEtApp();
      const sheet = app.ActiveSheet;
      const sel = app.Selection;
      if (!sheet || !sel) throw new Error('Hãy chọn vùng cần xuất PDF.');

      let pdfPath = '';
      try {
        // msoFileDialogSaveAs = 2
        const dlg = app.FileDialog ? app.FileDialog(2) : null;
        if (dlg) {
          dlg.Title = 'Xuất vùng chọn ra PDF';
          dlg.InitialFileName = (sheet.Name || 'BangTinh') + '.pdf';
          if (dlg.Show() === -1 && dlg.SelectedItems && dlg.SelectedItems.Count > 0) {
            pdfPath = dlg.SelectedItems.Item(1);
          } else {
            return 'Đã hủy xuất PDF.';
          }
        }
      } catch (_) {}

      if (!pdfPath) {
        const w = getWps();
        const dir = (w && w.Env && typeof w.Env.GetTempPath === 'function') ? w.Env.GetTempPath() : '';
        const sep = dir && !dir.endsWith('\\') && !dir.endsWith('/') ? '\\' : '';
        pdfPath = dir + sep + (sheet.Name || 'BangTinh') + '_' + Date.now() + '.pdf';
      }
      if (!pdfPath.toLowerCase().endsWith('.pdf')) pdfPath += '.pdf';

      if (typeof sel.ExportAsFixedFormat === 'function') {
        sel.ExportAsFixedFormat(0, pdfPath);
      } else {
        if (sheet.PageSetup && typeof sel.Address === 'function') {
          sheet.PageSetup.PrintArea = sel.Address();
        }
        sheet.ExportAsFixedFormat(0, pdfPath);
      }
      return 'Đã xuất PDF: ' + pdfPath;
    },

    printSelectionPreview() {
      const app = getEtApp();
      const sheet = app.ActiveSheet;
      const sel = app.Selection;
      if (!sheet || !sel) throw new Error('Hãy chọn vùng cần in.');
      if (sheet.PageSetup && typeof sel.Address === 'function') {
        sheet.PageSetup.PrintArea = sel.Address();
      }
      if (typeof sheet.PrintPreview === 'function') {
        sheet.PrintPreview();
      }
      return 'Đã đặt vùng in và mở xem trước khi in.';
    }
  };

  const api = {
    hostAdapter,
    openTaskPane,
    loadPrefs,
    savePrefs,
    getCachedUpdate,
    saveUpdateState,
    openExternalUrl,
    storageGet,
    storageSet,
    TP_NAV_KEY
  };

  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  } else {
    root.TienIchWpsHost = api;
  }
})(typeof self !== 'undefined' ? self : this);
