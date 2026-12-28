// SPDX-License-Identifier: GPL-2.0-or-later
// WPS Spreadsheets Ribbon callback entry point (loaded by index.html)
(function (root) {
  'use strict';

  const ICON_FALLBACK = {
    btnUniKey: 'mnuDoiCase',
    btnFormulas: 'unitNumber',
    btnOpenBarcodePanel: 'btnQRCode'
  };

  function getCore() {
    return root.TienIchCore;
  }

  function getHost() {
    return root.TienIchWpsHost;
  }

  function scheduleQuietUpdateCheck() {
    const Core = getCore();
    const Host = getHost();
    if (!Core || !Core.UpdateService || !Host) return;
    if (typeof fetch !== 'function') return;
    try {
      const cached = Host.getCachedUpdate();
      if (cached && cached.checkedAt && (Date.now() - Number(cached.checkedAt)) < Core.UpdateService.CHECK_INTERVAL_MS) {
        return;
      }
      Promise.resolve(Core.UpdateService.checkForUpdates('wps')).then(info => {
        if (info) Host.saveUpdateState(info);
      }).catch(() => {});
    } catch (_) {}
  }

  function OnAddinLoad(ribbonUI) {
    if (root.wps) root.wps.ribbonUI = ribbonUI;
    if (typeof setTimeout === 'function') {
      setTimeout(scheduleQuietUpdateCheck, 1500);
    }
    return true;
  }

  function GetUpdateLabel() {
    try {
      const Host = getHost();
      const cached = Host ? Host.getCachedUpdate() : null;
      if (cached && cached.hasUpdate) return 'Có bản mới!';
    } catch (_) {}
    return 'Cập nhật';
  }

  function GetImage(control) {
    const id = control && control.Id ? String(control.Id) : 'btnAbout';
    const file = ICON_FALLBACK[id] || id;
    return 'images/' + file + '.png';
  }

  function GetEnabled() {
    return true;
  }

  function GetVisible() {
    return true;
  }

  async function OnAction(control) {
    const id = control && control.Id ? String(control.Id) : '';
    const Core = getCore();
    const Host = getHost();
    const adapter = Host.hostAdapter;
    const prefs = Host.loadPrefs();

    try {
      // Unit menu selection
      if (id === 'unitDong' || id === 'unitNumber' || id === 'unitUSD') {
        prefs.unit = id === 'unitDong' ? 'dong' : (id === 'unitUSD' ? 'usd' : 'number');
        Host.savePrefs(prefs);
        const label = prefs.unit === 'dong' ? 'Đồng (VNĐ)' : (prefs.unit === 'usd' ? 'Đô la Mỹ (USD)' : 'Chỉ đọc số');
        Host.openTaskPane('numbers', 'Đã chọn đơn vị đọc số mặc định: ' + label);
        return;
      }

      // Number to words (VN / EN)
      if (id === 'btnNumVN' || id === 'btnNumEN') {
        const mat = await adapter.readSelectionMatrix();
        if (!mat.length) {
          Host.openTaskPane('numbers', 'Hãy chọn cột chứa số cần đọc trước.', true);
          return;
        }
        const en = id === 'btnNumEN';
        const out = mat.map(row => {
          const raw = row[0];
          if (raw === '' || raw === null || raw === undefined) return [''];
          try { return [Core.NumberReader.read(raw, en, prefs.unit)]; }
          catch (_) { return ['']; }
        });
        await adapter.writeRightMatrix(out, 1);
        return;
      }

      // Direct text transforms
      const txMap = {
        btnInHoa: 'upper',
        btnInThuong: 'lower',
        btnSentenceCase: 'sentence',
        btnDauMoiTu: 'title',
        btnXoaDau: 'strip',
        btnClean: 'clean'
      };
      if (txMap[id]) {
        const mat = await adapter.readSelectionMatrix();
        if (!mat.length) {
          Host.openTaskPane('text', 'Hãy chọn vùng ô văn bản trước.', true);
          return;
        }
        const mode = txMap[id];
        const cleanForCase = mode === 'sentence' || mode === 'title';
        const out = mat.map(row => row.map(v => (v === '' || v == null) ? '' : Core.TextTools.transform(v, mode, cleanForCase)));
        await adapter.writeSelectionMatrix(out);
        return;
      }

      // Split Vietnamese full name
      if (id === 'btnTachTen') {
        const mat = await adapter.readSelectionMatrix();
        if (!mat.length) {
          Host.openTaskPane('text', 'Hãy chọn cột họ tên trước.', true);
          return;
        }
        const out = mat.map(row => {
          const s = String(row[0] ?? '');
          return s.trim()
            ? [Core.TextTools.splitSurnameAndMiddle(s), Core.TextTools.splitGivenName(s)]
            : ['', ''];
        });
        await adapter.writeRightMatrix(out, 1);
        return;
      }

      // MST direct lookup from selected cell(s) -> write [Company, Address] into next 2 columns
      if (id === 'btnLookupMST') {
        const mat = await adapter.readSelectionMatrix();
        const limit = Math.min(mat.length, 50);
        let hasValidMst = false;
        for (let i = 0; i < limit; i++) {
          if (Core.MstLookupService.normalizeMst(mat[i][0])) { hasValidMst = true; break; }
        }
        if (!hasValidMst) {
          Host.openTaskPane('mst', 'Hãy chọn ô chứa MST 10 hoặc 13 số rồi bấm lại Tra cứu MST (hoặc nhập trực tiếp tại đây).');
          return;
        }
        const out = [];
        let ok = 0;
        let firstErr = '';
        for (let i = 0; i < limit; i++) {
          const raw = String(mat[i][0] ?? '').trim();
          if (!raw) { out.push(['', '']); continue; }
          const r = await Core.MstLookupService.lookup(raw);
          if (r.success) {
            out.push([r.company, r.address]);
            ok++;
          } else {
            out.push(['', '']);
            if (!firstErr) firstErr = r.reason || ('Không tìm thấy MST ' + raw);
          }
        }
        await adapter.writeRightMatrix(out, 1);
        if (ok > 0) {
          Host.openTaskPane('mst', 'Đã tra xong ' + ok + '/' + limit + ' MST và điền Tên công ty, Địa chỉ sang 2 cột bên phải.');
        } else {
          Host.openTaskPane('mst', 'Không tra được MST: ' + firstErr, true);
        }
        return;
      }

      // CCCD batch analysis
      if (id === 'btnCheckCCCD') {
        const mat = await adapter.readSelectionMatrix();
        if (!mat.length) {
          Host.openTaskPane('cccd', 'Hãy chọn cột CCCD 12 chữ số trước.', true);
          return;
        }
        const out = mat.map(row => {
          const s = Core.CccdParser.normalize(row[0]);
          if (!s) return ['', '', ''];
          const info = Core.CccdParser.parse(s);
          return info.isValid ? [info.gender, info.birthYear, info.province] : ['CCCD không hợp lệ', '', ''];
        });
        await adapter.writeRightMatrix(out, 1);
        return;
      }

      // Direct barcode / QR generation into the adjacent cell to the right (supports single cell or column!)
      const codeKindMap = {
        btnQRCode: 'qr',
        btnCode128: 'code128',
        btnCode39: 'code39',
        btnEAN13: 'ean13'
      };
      if (codeKindMap[id]) {
        const kind = codeKindMap[id];
        const mat = await adapter.readSelectionMatrix();
        const nonEmpty = [];
        for (let i = 0; i < Math.min(mat.length, 50); i++) {
          const val = String(mat[i][0] ?? '').trim();
          if (val) nonEmpty.push({ rowOffset: i, val: val });
        }
        if (!nonEmpty.length) {
          Host.openTaskPane('barcode', 'Ô đang chọn trống — hãy chọn ô có dữ liệu hoặc nhập nội dung tại đây.', true);
          return;
        }
        let inserted = 0;
        let firstErr = '';
        for (const item of nonEmpty) {
          try {
            const url = Core.CodeService.buildCodeUrl(kind, item.val);
            await adapter.insertImageUrl(url, kind, { rowOffset: item.rowOffset, colOffset: 1 });
            inserted++;
          } catch (err) {
            if (!firstErr) firstErr = err && err.message ? err.message : String(err);
          }
        }
        if (inserted === 0 && firstErr) {
          Host.openTaskPane('barcode', firstErr, true);
        } else {
          const summary = 'Đã chèn ' + inserted + ' mã ' + kind.toUpperCase() + ' vào ô kế bên phải.'
            + (firstErr ? ' (Một số dòng lỗi: ' + firstErr + ')' : '');
          Host.openTaskPane('barcode', summary, false);
        }
        return;
      }

      if (id === 'btnClearBarcode') {
        const removed = adapter.clearCodesNearSelection();
        Host.openTaskPane('barcode', removed > 0 ? ('Đã xóa ' + removed + ' hình mã vạch / QR.') : 'Không tìm thấy hình mã vạch / QR nào tại vùng chọn hoặc cột bên phải.');
        return;
      }

      // Export PDF & Print Selection
      if (id === 'btnExportPDF') {
        const msg = adapter.exportSelectionToPdf();
        Host.openTaskPane('text', msg);
        return;
      }
      if (id === 'btnPrintSelection') {
        const msg = adapter.printSelectionPreview();
        Host.openTaskPane('text', msg);
        return;
      }

      // Undo last add-in action
      if (id === 'btnUndoAddin') {
        const msg = await adapter.undoLast();
        Host.openTaskPane('text', msg);
        return;
      }

      // Check for updates -> open About/Update panel & run live check
      if (id === 'btnCheckUpdates') {
        Host.openTaskPane('about', '', false, { checkUpdate: true });
        return;
      }

      // Open interactive TaskPane directly to the dedicated separated tab
      const tabMap = {
        btnUniKey: 'unikey',
        btnVietQR: 'vietqr',
        btnOpenBarcodePanel: 'barcode',
        btnViewRates: 'rates',
        btnConvertAddress: 'address',
        btnCompareTables: 'compare',
        btnTranslateSelection: 'translate',
        btnFormulas: 'formulas',
        btnAbout: 'about'
      };
      Host.openTaskPane(tabMap[id] || 'numbers');
    } catch (e) {
      Host.openTaskPane('numbers', e && e.message ? e.message : String(e), true);
    }
  }

  root.OnAddinLoad = OnAddinLoad;
  root.GetImage = GetImage;
  root.GetUpdateLabel = GetUpdateLabel;
  root.GetEnabled = GetEnabled;
  root.GetVisible = GetVisible;
  root.OnAction = OnAction;

  if (typeof module === 'object' && module.exports) {
    module.exports = { OnAddinLoad, GetImage, GetUpdateLabel, GetEnabled, GetVisible, OnAction };
  }
})(typeof self !== 'undefined' ? self : this);
