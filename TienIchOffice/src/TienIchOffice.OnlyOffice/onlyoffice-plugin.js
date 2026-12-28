// ONLYOFFICE Spreadsheets Plugin Bridge for TienIchOffice.WebCore v202701.01
(function () {
  'use strict';

  const Core = window.TienIchCore;
  const GUID = 'asc.{8BA3C1D5-61D8-4E7E-8F44-6C5F2F2131A9}';
  const undoStack = [];
  let ribbonRegistered = false;
  let udfsRegistered = false;
  let panelApi = null;

  function callCmd(fn, scopeVars) {
    return new Promise((resolve, reject) => {
      if (!window.Asc || !Asc.plugin || !Asc.plugin.callCommand) {
        reject(new Error('Không kết nối được với API bảng tính ONLYOFFICE.'));
        return;
      }
      if (scopeVars) {
        for (const k of Object.keys(scopeVars)) Asc.scope[k] = scopeVars[k];
      }
      Asc.plugin.callCommand(fn, false, true, function (res) {
        if (res && res.onlyoffice_id_error_message) reject(new Error(res.onlyoffice_id_error_message));
        else resolve(res);
      });
    });
  }

  function normalizeMatrix(val) {
    if (val === null || val === undefined || val === '') return [];
    if (Array.isArray(val)) {
      return val.map(row => Array.isArray(row) ? row.map(c => c == null ? '' : c) : [row == null ? '' : row]);
    }
    return [[val]];
  }

  const hostAdapter = {
    hostLabel: 'ONLYOFFICE Spreadsheets',

    async readSelectionMatrix() {
      const val = await callCmd(function () {
        var sel = Api.GetSelection();
        return sel ? sel.GetValue() : '';
      });
      return normalizeMatrix(val);
    },

    async writeSelectionMatrix(matrix) {
      const prev = await hostAdapter.readSelectionMatrix();
      const info = await callCmd(function () {
        var sheet = Api.GetActiveSheet();
        var sel = Api.GetSelection();
        var out = Asc.scope.tiOut;
        if (!sel || !out || !out.length) return null;
        var r0 = sel.GetRow() - 1;
        var c0 = sel.GetCol() - 1;
        var r1 = r0 + out.length - 1;
        var c1 = c0 + out[0].length - 1;
        var target = sheet.GetRangeByNumber(r0, c0, r1, c1);
        target.SetValue(out);
        return { sheetName: sheet.GetName(), r0: r0, c0: c0, r1: r1, c1: c1 };
      }, { tiOut: matrix });
      if (info && prev.length) {
        undoStack.push({ info: info, prev: prev });
        if (undoStack.length > 20) undoStack.shift();
      }
    },

    async writeRightMatrix(matrix, offsetCols) {
      const offset = offsetCols || 1;
      const snap = await callCmd(function () {
        var sheet = Api.GetActiveSheet();
        var sel = Api.GetSelection();
        var out = Asc.scope.tiOut;
        var off = Asc.scope.tiOffset;
        if (!sel || !out || !out.length) return null;
        var r0 = sel.GetRow() - 1;
        var c0 = sel.GetCol() - 1 + off;
        var r1 = r0 + out.length - 1;
        var c1 = c0 + out[0].length - 1;
        var target = sheet.GetRangeByNumber(r0, c0, r1, c1);
        var prev = target.GetValue();
        target.SetValue(out);
        return { sheetName: sheet.GetName(), r0: r0, c0: c0, r1: r1, c1: c1, prev: prev };
      }, { tiOut: matrix, tiOffset: offset });
      if (snap) {
        undoStack.push({ info: snap, prev: normalizeMatrix(snap.prev) });
        if (undoStack.length > 20) undoStack.shift();
      }
    },

    async insertImageUrl(url, kind, options) {
      const opts = options || {};
      const rowOffset = Number(opts.rowOffset) || 0;
      const colOffset = Number(opts.colOffset) || 0;
      // Rasterize SVG/PNG to PNG data URL via Canvas so ONLYOFFICE embeds cleanly offline
      const dataUrl = await new Promise((resolve, reject) => {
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
            resolve({ url: canvas.toDataURL('image/png'), w: canvas.width, h: canvas.height });
          } catch (_) {
            resolve({ url: url, w: 540, h: 540 });
          }
        };
        img.onerror = () => reject(new Error('Không tải được ảnh từ dịch vụ tạo mã.'));
        img.src = url;
      });

      const isVietQr = kind === 'vietqr';
      const isQr = isVietQr || kind === 'qr';
      const heightEmu = (isVietQr ? 54 : (isQr ? 32 : 19)) * 36000;
      const ratio = dataUrl.h > 0 ? dataUrl.w / dataUrl.h : 1;
      const widthEmu = Math.round(heightEmu * ratio);

      await callCmd(function () {
        var sheet = Api.GetActiveSheet();
        var sel = Api.GetSelection();
        var r = (sel ? sel.GetRow() - 1 : 0) + (Asc.scope.tiRowOff || 0);
        var c = (sel ? sel.GetCol() - 1 : 0) + (Asc.scope.tiColOff || 0);
        sheet.AddImage(Asc.scope.tiImgUrl, Asc.scope.tiImgW, Asc.scope.tiImgH, c, 0, r, 0);
      }, { tiImgUrl: dataUrl.url, tiImgW: widthEmu, tiImgH: heightEmu, tiRowOff: rowOffset, tiColOff: colOffset });
    },

    async createReportSheet(baseName, headers, rows) {
      await callCmd(function () {
        var name = Asc.scope.tiSheetName;
        var hdr = Asc.scope.tiHeaders;
        var data = Asc.scope.tiRows || [];
        var unique = name;
        var idx = 1;
        while (Api.GetSheet(unique)) { unique = name + '_' + (++idx); }
        Api.AddSheet(unique);
        var sheet = Api.GetSheet(unique);
        sheet.SetActive();
        var all = [hdr].concat(data);
        var rng = sheet.GetRangeByNumber(0, 0, all.length - 1, hdr.length - 1);
        rng.SetValue(all);
        var hRng = sheet.GetRangeByNumber(0, 0, 0, hdr.length - 1);
        hRng.SetBold(true);
        hRng.SetFillColor(Api.CreateColorFromRGB(24, 106, 59));
        hRng.SetFontColor(Api.CreateColorFromRGB(255, 255, 255));
        for (var c = 0; c < hdr.length; c++) {
          sheet.SetColumnWidth(c, c < 2 ? 32 : 24);
        }
      }, { tiSheetName: baseName, tiHeaders: headers, tiRows: rows });
    },

    async undoLast() {
      if (!undoStack.length) throw new Error('Chưa có thao tác nào để hoàn tác trong phiên này.');
      const last = undoStack.pop();
      await callCmd(function () {
        var snap = Asc.scope.tiUndo;
        var sheet = Api.GetSheet(snap.info.sheetName) || Api.GetActiveSheet();
        var target = sheet.GetRangeByNumber(snap.info.r0, snap.info.c0, snap.info.r1, snap.info.c1);
        target.SetValue(snap.prev);
      }, { tiUndo: last });
      return 'Đã hoàn tác (còn ' + undoStack.length + ' bước).';
    }
  };

  function showToolWindow(tabId, notice, isError, checkUpdate) {
    const frameId = 'iframe_' + (Asc.plugin.guid || GUID);
    const params = new URLSearchParams({ tab: tabId || 'numbers' });
    if (notice) { params.set('notice', notice); params.set('err', isError ? '1' : '0'); }
    if (checkUpdate) params.set('checkUpdate', '1');
    try { localStorage.setItem('tienich_oo_open', JSON.stringify({ tab: tabId || 'numbers', notice: notice || '', err: !!isError, checkUpdate: !!checkUpdate, at: Date.now() })); } catch (_) {}
    const url = window.location.href.split('#')[0] + '#' + params.toString();
    const variation = {
      url: url,
      description: 'Tiện ích Excel Việt Nam',
      icons: ['icon.png'],
      isVisual: true,
      isModal: false,
      isViewer: false,
      EditorsSupport: ['cell'],
      size: [580, 700],
      buttons: [],
      type: 'window'
    };
    Asc.plugin.executeMethod('ShowWindow', [frameId, variation]);
    Asc.plugin.executeMethod('ActivateWindow', [frameId]);
  }

  async function handleRibbonAction(id) {
    try {
      const prefs = window.TienIchPanel.loadPrefs();
      if (id === 'btnNumVN' || id === 'btnNumEN') {
        const mat = await hostAdapter.readSelectionMatrix();
        if (!mat.length) { showToolWindow('quick', 'Hãy chọn cột chứa số trước.', true); return; }
        const en = id === 'btnNumEN';
        const out = mat.map(r => {
          if (r[0] === '' || r[0] == null) return [''];
          try { return [Core.NumberReader.read(r[0], en, prefs.unit)]; } catch (_) { return ['']; }
        });
        await hostAdapter.writeRightMatrix(out, 1);
        return;
      }
      const txMap = { btnInHoa: 'upper', btnInThuong: 'lower', btnXoaDau: 'strip', btnClean: 'clean' };
      if (txMap[id]) {
        const mat = await hostAdapter.readSelectionMatrix();
        if (!mat.length) { showToolWindow('quick', 'Hãy chọn ô văn bản trước.', true); return; }
        const mode = txMap[id];
        await hostAdapter.writeSelectionMatrix(mat.map(r => r.map(v => v === '' || v == null ? '' : Core.TextTools.transform(v, mode))));
        return;
      }
      if (id === 'btnTachTen') {
        const mat = await hostAdapter.readSelectionMatrix();
        if (!mat.length) { showToolWindow('quick', 'Hãy chọn cột họ tên trước.', true); return; }
        await hostAdapter.writeRightMatrix(mat.map(r => {
          const s = String(r[0] ?? '');
          return s.trim() ? [Core.TextTools.splitSurnameAndMiddle(s), Core.TextTools.splitGivenName(s)] : ['', ''];
        }), 1);
        return;
      }
      if (id === 'btnLookupMST') {
        const mat = await hostAdapter.readSelectionMatrix();
        const limit = Math.min(mat.length, 50);
        let hasValid = false;
        for (let i = 0; i < limit; i++) {
          if (Core.MstLookupService.normalizeMst(mat[i][0])) { hasValid = true; break; }
        }
        if (!hasValid) { showToolWindow('mst', 'Hãy chọn ô chứa MST 10 hoặc 13 số rồi bấm lại, hoặc tra trực tiếp tại đây.'); return; }
        const out = [];
        let ok = 0;
        for (let i = 0; i < limit; i++) {
          const raw = String(mat[i][0] ?? '').trim();
          if (!raw) { out.push(['', '']); continue; }
          const r = await Core.MstLookupService.lookup(raw);
          if (r.success) { out.push([r.company, r.address]); ok++; }
          else out.push(['', '']);
        }
        await hostAdapter.writeRightMatrix(out, 1);
        if (!ok) showToolWindow('mst', 'Không tìm thấy thông tin MST đang chọn.', true);
        return;
      }
      if (id === 'btnCheckCCCD') {
        const mat = await hostAdapter.readSelectionMatrix();
        if (!mat.length) { showToolWindow('lookup', 'Hãy chọn cột CCCD 12 số trước.', true); return; }
        await hostAdapter.writeRightMatrix(mat.map(r => {
          const s = Core.CccdParser.normalize(r[0]);
          if (!s) return ['', '', ''];
          const info = Core.CccdParser.parse(s);
          return info.isValid ? [info.gender, info.birthYear, info.province] : ['CCCD không hợp lệ', '', ''];
        }), 1);
        return;
      }
      const codeKindMap = { btnQRCode: 'qr', btnCode128: 'code128', btnCode39: 'code39', btnEAN13: 'ean13' };
      if (codeKindMap[id]) {
        const kind = codeKindMap[id];
        const mat = await hostAdapter.readSelectionMatrix();
        let inserted = 0;
        for (let i = 0; i < Math.min(mat.length, 50); i++) {
          const val = String(mat[i][0] ?? '').trim();
          if (!val) continue;
          const url = Core.CodeService.buildCodeUrl(kind, val);
          await hostAdapter.insertImageUrl(url, kind, { rowOffset: i, colOffset: 1 });
          inserted++;
        }
        if (!inserted) showToolWindow('barcode', 'Ô đang chọn trống — hãy chọn ô có dữ liệu hoặc nhập nội dung tại đây.', true);
        return;
      }
      if (id === 'btnCheckUpdates') {
        showToolWindow('about', '', false, true);
        return;
      }
      if (id === 'btnUndoAddin') {
        await hostAdapter.undoLast();
        return;
      }
      const tabMap = {
        btnVietQR: 'vietqr',
        btnOpenBarcodePanel: 'barcode',
        btnViewRates: 'rates',
        btnLookupMST: 'mst',
        btnConvertAddress: 'address',
        btnCompareTables: 'compare',
        btnTranslateSelection: 'translate',
        btnFormulas: 'formulas',
        btnAbout: 'about'
      };
      showToolWindow(tabMap[id] || 'numbers');
    } catch (e) {
      showToolWindow('numbers', e && e.message ? e.message : String(e), true);
    }
  }

  function installRibbonTab() {
    if (ribbonRegistered || !window.Asc || !Asc.plugin || !Asc.plugin.executeMethod) return false;
    const defs = [
      ['btnNumVN', 'Đọc số VN', 'Đọc số tiếng Việt sang cột phải', false],
      ['btnNumEN', 'Đọc số EN', 'Đọc số tiếng Anh sang cột phải', false],
      ['btnViewRates', 'Xem tỷ giá', 'Bảng tỷ giá Vietcombank', false],
      ['btnInHoa', 'CHỮ HOA', 'Đổi vùng chọn sang CHỮ HOA', true],
      ['btnInThuong', 'chữ thường', 'Đổi vùng chọn sang chữ thường', false],
      ['btnXoaDau', 'Bỏ dấu TV', 'Xóa dấu tiếng Việt', false],
      ['btnClean', 'Làm sạch', 'Xóa khoảng trắng thừa và ký tự ẩn', false],
      ['btnTachTen', 'Tách họ tên', 'Tách Họ đệm và Tên sang 2 cột phải', false],
      ['btnLookupMST', 'Tra cứu MST', 'Tra mã số thuế doanh nghiệp', true],
      ['btnCheckCCCD', 'Phân tích CCCD', 'Tách Giới tính, Năm sinh, Tỉnh/TP', false],
      ['btnConvertAddress', 'Địa chỉ cũ → mới', 'Chuyển địa chỉ hành chính ngoại tuyến', false],
      ['btnVietQR', 'VietQR', 'Tạo và xem trước mã thanh toán VietQR', true],
      ['btnQRCode', 'Mã vạch / QR', 'Tạo Code 128, Code 39, EAN-13, QR', false],
      ['btnTranslateSelection', 'Dịch ngôn ngữ', 'Dịch văn bản MyMemory / Google web', true],
      ['btnCompareTables', 'Đối chiếu bảng', 'Đối chiếu hai bảng theo cột khóa', false],
      ['btnUndoAddin', 'Hoàn tác', 'Hoàn tác thao tác gần nhất của tiện ích', true],
      ['btnFormulas', 'HD Công thức', 'Hướng dẫn sử dụng 15 công thức bảng tính', false],
      ['btnCheckUpdates', 'Cập nhật', 'Kiểm tra bản cập nhật mới từ GitHub', false],
      ['btnAbout', 'Giới thiệu', 'Thông tin phiên bản & website', false]
    ];
    const items = defs.map(([id, text, hint, separator]) => ({
      id,
      type: 'big-button',
      text,
      hint,
      data: id,
      separator: !!separator,
      icons: 'resources/icons/' + id + '.png',
      enableToggle: false,
      lockInViewMode: false,
      lockInResizeMode: false
    }));
    Asc.plugin.event_onToolbarMenuClick = id => handleRibbonAction(id);
    Asc.plugin.executeMethod('AddToolbarMenuItem', [{
      guid: Asc.plugin.guid || GUID,
      tabs: [{ id: 'tabTienIchExcel', text: 'Tiện ích Excel', items }]
    }]);
    ribbonRegistered = true;
    return true;
  }

  function registerCustomFunctions() {
    if (udfsRegistered || !window.Asc || !Asc.plugin || !Asc.plugin.callCommand) return;
    udfsRegistered = true;
    // Pass compact address rows to spreadsheet calculation sandbox
    Asc.scope.tiAddrRows = window.TIENICH_ADDRESS_ROWS || [];
    Asc.plugin.callCommand(function () {
      if (typeof Api.AddCustomFunctionLibrary !== 'function') return;
      var ADDR_ROWS = Asc.scope.tiAddrRows || [];
      Api.AddCustomFunctionLibrary('TienIchExcel', function () {
        var VI = ['không','một','hai','ba','bốn','năm','sáu','bảy','tám','chín'];
        var E1 = ['','one','two','three','four','five','six','seven','eight','nine','ten','eleven','twelve','thirteen','fourteen','fifteen','sixteen','seventeen','eighteen','nineteen'];
        var ET = ['','','twenty','thirty','forty','fifty','sixty','seventy','eighty','ninety'];
        var PROV = {'001':'Hà Nội','002':'Hà Giang','004':'Cao Bằng','006':'Bắc Kạn','008':'Tuyên Quang','010':'Lào Cai','011':'Điện Biên','012':'Lai Châu','014':'Sơn La','015':'Yên Bái','017':'Hòa Bình','019':'Thái Nguyên','020':'Lạng Sơn','022':'Quảng Ninh','024':'Bắc Giang','025':'Phú Thọ','026':'Vĩnh Phúc','027':'Bắc Ninh','030':'Hải Dương','031':'Hải Phòng','033':'Hà Nội','034':'Thái Bình','035':'Hà Nam','036':'Nam Định','037':'Ninh Bình','038':'Thanh Hóa','040':'Nghệ An','042':'Hà Tĩnh','044':'Quảng Bình','045':'Quảng Trị','046':'Huế','048':'Đà Nẵng','049':'Quảng Nam','051':'Quảng Ngãi','052':'Bình Định','054':'Phú Yên','056':'Khánh Hòa','058':'Ninh Thuận','060':'Bình Thuận','062':'Kon Tum','064':'Gia Lai','066':'Đắk Lắk','067':'Đắk Nông','068':'Lâm Đồng','070':'Bình Phước','072':'Tây Ninh','074':'Bình Dương','075':'Đồng Nai','077':'Bà Rịa – Vũng Tàu','079':'TP. Hồ Chí Minh','080':'Long An','082':'Tiền Giang','083':'Bến Tre','084':'Trà Vinh','086':'Vĩnh Long','087':'Đồng Tháp','089':'An Giang','091':'Kiên Giang','092':'Cần Thơ','093':'Hậu Giang','094':'Sóc Trăng','095':'Bạc Liêu','096':'Cà Mau'};
        var LEG = {'033':'Hà Tây (cũ)','046':'Thừa Thiên Huế','077':'Bà Rịa - Vũng Tàu','079':'Gia Định / Sài Gòn','092':'Cần Thơ (tỉnh cũ)'};

        function stripAcc(s) {
          return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').normalize('NFC');
        }
        function cleanTxt(s) {
          return String(s == null ? '' : s).replace(/[\u00a0\u202f\t\r\n]/g, ' ').replace(/[\u200b\ufeff]/g, '').replace(/ {2,}/g, ' ').trim();
        }
        function normPart(v) {
          var s = stripAcc(v).toLowerCase().replace(/\u00a0/g, ' ').replace(/\./g, ' ').replace(/\s+/g, ' ').trim();
          var pf = ['thanh pho ','thi xa ','thi tran ','dac khu ','phuong ','huyen ','quan ','tinh ','xa ','tp ','tx ','tt ','p ','q ','h ','t ','x '];
          for (var i = 0; i < pf.length; i++) if (s.indexOf(pf[i]) === 0) { s = s.slice(pf[i].length).trim(); break; }
          if (s === 'hcm' || s === 'tphcm' || s === 'ho chi minh city') s = 'ho chi minh';
          if (s === 'thua thien hue') s = 'hue';
          return s.replace(/nt moc chau/g, 'nong truong moc chau');
        }
        var addrIdx = null;
        function ensureAddr() {
          if (addrIdx) return;
          addrIdx = {};
          for (var i = 0; i < ADDR_ROWS.length; i++) {
            var r = ADDR_ROWS[i];
            var w = normPart(r[1]), d = normPart(r[2]), p = normPart(r[3]);
            var keys = ['F|'+p+'|'+d+'|'+w, 'S|'+p+'|'+w, 'C|'+String(r[0]||'')];
            for (var k = 0; k < keys.length; k++) {
              if (!addrIdx[keys[k]]) addrIdx[keys[k]] = [];
              addrIdx[keys[k]].push(i);
            }
          }
        }
        function resolveAddr(val) {
          var out = { addr: '', status: '', cand: '' };
          if (val == null || String(val).trim() === '') return out;
          ensureAddr();
          var s = String(val), tr = s.trim(), matches = null, parts = null, start = 0;
          if (tr.length === 5 && /^[0-9]{5}$/.test(tr)) {
            matches = addrIdx['C|' + tr] || null;
          } else {
            parts = s.split(',');
            var n = parts.length - 1;
            while (n >= 0 && !parts[n].trim()) n--;
            if (n >= 1 && (normPart(parts[n]) === 'viet nam' || normPart(parts[n]) === 'vietnam')) n--;
            if (n >= 1) {
              var p = normPart(parts[n]);
              if (n >= 2 && addrIdx['F|'+p+'|'+normPart(parts[n-1])+'|'+normPart(parts[n-2])]) { matches = addrIdx['F|'+p+'|'+normPart(parts[n-1])+'|'+normPart(parts[n-2])]; start = n - 2; }
              else if (addrIdx['S|'+p+'|'+normPart(parts[n-1])]) { matches = addrIdx['S|'+p+'|'+normPart(parts[n-1])]; start = n - 1; }
            }
          }
          if (!matches) { out.status = 'Chưa khớp danh mục địa chỉ cũ'; return out; }
          var oldC = {}, newC = {}, cands = [], allFull = true, hasUnk = false, hist = false;
          for (var i = 0; i < matches.length; i++) {
            var r = ADDR_ROWS[matches[i]];
            oldC[r[0]] = 1;
            if (r[7] && !newC[r[7]]) { newC[r[7]] = 1; cands.push(r[4] + ', ' + r[5]); }
            var mt = String(r[6] || '').toLowerCase();
            if (mt !== 'full') allFull = false;
            if (mt === 'unknown') hasUnk = true;
            if (String(r[9] || '').indexOf('NSO') === 0) hist = true;
          }
          out.cand = cands.join('\n');
          if (hasUnk) out.status = 'Cần kiểm tra: chưa đủ căn cứ nối lịch sử 2024–2025';
          else if (Object.keys(oldC).length > 1) out.status = 'Cần kiểm tra: trùng tên hoặc khác thời kỳ';
          else if (Object.keys(newC).length !== 1 || !allFull) out.status = 'Cần kiểm tra: bị chia hoặc sáp nhập một phần';
          else {
            var pref = '';
            if (parts) for (var j = 0; j < start; j++) if (parts[j].trim()) pref += parts[j] + ',';
            if (pref) pref += ' ';
            out.addr = pref + out.cand;
            out.status = hist ? 'Đã đối chiếu qua lịch sử sáp nhập 2024–2025' : 'Đã đối chiếu: sáp nhập toàn bộ';
          }
          return out;
        }
        function readNum(raw, en, unit) {
          if (raw == null || raw === '') return '';
          var n = typeof raw === 'number' ? raw : Number(String(raw).trim().replace(/[.,\s]/g, ''));
          if (!Number.isFinite(n) || Math.trunc(n) !== n || Math.abs(n) >= 1e15) return '#NUM!';
          var neg = n < 0, v = Math.abs(n), res = '';
          if (v === 0) res = en ? 'zero' : 'không';
          else {
            var g = [0,0,0,0,0]; for (var i = 0; i < 5; i++) { g[i] = v % 1000; v = Math.floor(v / 1000); }
            var sc = en ? ['','thousand','million','billion','trillion'] : ['','nghìn','triệu','tỷ','nghìn tỷ'];
            var first = true, acc = [];
            for (var j = 4; j >= 0; j--) if (g[j] > 0) {
              var seg = '';
              if (en) {
                var a = []; if (g[j] >= 100) a.push(E1[Math.floor(g[j]/100)], 'hundred');
                var rem = g[j] % 100; if (rem >= 20) { a.push(ET[Math.floor(rem/10)]); if (rem%10) a.push(E1[rem%10]); } else if (rem > 0) a.push(E1[rem]);
                seg = a.join(' ');
              } else {
                var h = Math.floor(g[j]/100), t = Math.floor((g[j]%100)/10), u = g[j]%10, b = [];
                if (h > 0 || !first) b.push(VI[h], 'trăm');
                if (t > 1) { b.push(VI[t], 'mươi'); if (u === 1) b.push('mốt'); else if (u === 5) b.push('lăm'); else if (u > 0) b.push(VI[u]); }
                else if (t === 1) { b.push('mười'); if (u === 5) b.push('lăm'); else if (u > 0) b.push(VI[u]); }
                else if (u > 0) { if (h > 0 || !first) b.push('lẻ'); b.push(VI[u]); }
                seg = b.join(' ');
              }
              acc.push(sc[j] ? seg + ' ' + sc[j] : seg); first = false;
            }
            res = acc.join(' ');
          }
          if (neg) res = (en ? 'negative ' : 'âm ') + res;
          res = res.charAt(0).toUpperCase() + res.slice(1);
          var m = unit == null ? 'dong' : String(unit).trim().toLowerCase();
          var suf = (m === 'number' || m === '') ? '' : m === 'dong' ? (en ? ' dong.' : ' đồng.') : m === 'usd' ? (en ? ' US dollars.' : ' đô la Mỹ.') : String(unit);
          return res + suf;
        }

        /**
         * Đọc số nguyên thành chữ tiếng Việt.
         * @customfunction
         * @param {any} so Ô chứa số nguyên.
         * @param {string} [donVi] Đơn vị: "dong", "number", "usd" hoặc hậu tố tự nhập.
         * @returns {string}
         */
        Api.AddCustomFunction(function DOCSO(so, donVi) { return readNum(so, false, donVi === undefined ? 'dong' : donVi); });

        /**
         * Đọc số nguyên thành chữ tiếng Anh.
         * @customfunction
         * @param {any} so Ô chứa số nguyên.
         * @param {string} [donVi] Đơn vị: "dong", "number", "usd" hoặc hậu tố tự nhập.
         * @returns {string}
         */
        Api.AddCustomFunction(function DOCSOEN(so, donVi) { return readNum(so, true, donVi === undefined ? 'dong' : donVi); });

        /**
         * Chuyển địa chỉ hành chính cũ sang địa chỉ mới (ngoại tuyến).
         * @customfunction
         * @param {string} diaChi Địa chỉ cũ hoặc mã xã 5 chữ số.
         * @returns {string}
         */
        Api.AddCustomFunction(function DIACHIMOI(diaChi) { return resolveAddr(diaChi).addr; });

        /**
         * Trạng thái đối chiếu địa chỉ hành chính cũ sang mới.
         * @customfunction
         * @param {string} diaChi Địa chỉ cũ.
         * @returns {string}
         */
        Api.AddCustomFunction(function DIACHIMOITRANGTHAI(diaChi) { return resolveAddr(diaChi).status; });

        /**
         * Gợi ý các đơn vị hành chính mới có thể tương ứng.
         * @customfunction
         * @param {string} diaChi Địa chỉ cũ.
         * @returns {string}
         */
        Api.AddCustomFunction(function DIACHIMOIGOIY(diaChi) { return resolveAddr(diaChi).cand; });

        function validCccd(cccd) { var s = String(cccd == null ? '' : cccd).trim(); return (s.length === 12 && /^[0-9]{12}$/.test(s) && !!PROV[s.slice(0, 3)]) ? s : ''; }

        /**
         * Kiểm tra cấu trúc số CCCD 12 chữ số.
         * @customfunction
         * @param {any} cccd Chuỗi CCCD.
         * @returns {boolean}
         */
        Api.AddCustomFunction(function KIEMTRACCCD(cccd) { return !!validCccd(cccd); });

        /**
         * Lấy giới tính từ số CCCD 12 chữ số.
         * @customfunction
         * @param {any} cccd Chuỗi CCCD.
         * @returns {string}
         */
        Api.AddCustomFunction(function CCCD_GIOITINH(cccd) { var s = validCccd(cccd); if (!s) return ''; return Number(s[3]) % 2 === 0 ? 'Nam' : 'Nữ'; });

        /**
         * Lấy năm sinh từ số CCCD 12 chữ số.
         * @customfunction
         * @param {any} cccd Chuỗi CCCD.
         * @returns {any}
         */
        Api.AddCustomFunction(function CCCD_NAMSINH(cccd) { var s = validCccd(cccd); if (!s) return ''; return 1900 + Math.floor(Number(s[3]) / 2) * 100 + Number(s.slice(4, 6)); });

        /**
         * Lấy tên tỉnh/thành theo mã đầu CCCD.
         * @customfunction
         * @param {any} cccd Chuỗi CCCD.
         * @param {boolean} [layTenCu] TRUE để lấy tên cũ.
         * @returns {string}
         */
        Api.AddCustomFunction(function CCCD_TINHTHANH(cccd, layTenCu) { var s = validCccd(cccd); if (!s) return ''; var c = s.slice(0, 3); return (layTenCu && LEG[c]) ? LEG[c] : PROV[c]; });

        /**
         * Xóa toàn bộ dấu tiếng Việt trong chuỗi Unicode.
         * @customfunction
         * @param {any} vanBan Chuỗi tiếng Việt.
         * @returns {string}
         */
        Api.AddCustomFunction(function BODAU(vanBan) { return stripAcc(vanBan); });

        /**
         * Làm sạch khoảng trắng thừa, tab, xuống dòng và ký tự ẩn.
         * @customfunction
         * @param {any} vanBan Chuỗi văn bản.
         * @returns {string}
         */
        Api.AddCustomFunction(function LAMSACHTEXT(vanBan) { return cleanTxt(vanBan); });

        /**
         * Tách phần Họ và tên đệm.
         * @customfunction
         * @param {any} hoTen Họ tên đầy đủ.
         * @returns {string}
         */
        Api.AddCustomFunction(function TACHHODEM(hoTen) { var s = cleanTxt(hoTen), p = s.lastIndexOf(' '); return p > 0 ? s.slice(0, p).trim() : ''; });

        /**
         * Tách phần Tên từ họ tên đầy đủ.
         * @customfunction
         * @param {any} hoTen Họ tên đầy đủ.
         * @returns {string}
         */
        Api.AddCustomFunction(function TACHTEN(hoTen) { var s = cleanTxt(hoTen), p = s.lastIndexOf(' '); return p > 0 ? s.slice(p + 1).trim() : s; });
      });
    }, false, true);
  }

  function bootUiIfWindow() {
    const hash = window.location.hash ? window.location.hash.slice(1) : '';
    const params = new URLSearchParams(hash);
    let tab = params.get('tab');
    let notice = params.get('notice');
    let err = params.get('err') === '1';
    let checkUpdate = params.get('checkUpdate') === '1';
    try {
      const raw = localStorage.getItem('tienich_oo_open');
      if (raw) {
        const pending = JSON.parse(raw);
        if (pending && Date.now() - pending.at < 30000) {
          tab = tab || pending.tab;
          notice = notice || pending.notice;
          err = err || !!pending.err;
          checkUpdate = checkUpdate || !!pending.checkUpdate;
        }
        localStorage.removeItem('tienich_oo_open');
      }
    } catch (_) {}

    if (tab || document.getElementById('appRoot')) {
      if (!panelApi) {
        panelApi = window.TienIchPanel.mountPanel(document.getElementById('appRoot'), hostAdapter);
      }
      if (tab) panelApi.activateTab(tab);
      if (notice) panelApi.setStatus(notice, err);
      if (checkUpdate && panelApi.runUpdateCheck) panelApi.runUpdateCheck();
    }
  }

  function startBackgroundServices() {
    if (!installRibbonTab()) {
      let tries = 0;
      const timer = setInterval(() => {
        if (installRibbonTab() || ++tries >= 30) clearInterval(timer);
      }, 250);
    }
    registerCustomFunctions();
  }

  if (window.Asc && window.Asc.plugin) {
    window.Asc.plugin.init = function () {
      const isPopup = window.location.hash && window.location.hash.includes('tab=');
      if (isPopup) {
        bootUiIfWindow();
        window.addEventListener('hashchange', bootUiIfWindow);
        window.addEventListener('storage', function (ev) {
          if (ev.key === 'tienich_oo_open') bootUiIfWindow();
        });
      } else {
        startBackgroundServices();
      }
    };
    window.Asc.plugin.onTranslate = function () {
      const isPopup = window.location.hash && window.location.hash.includes('tab=');
      if (!isPopup) startBackgroundServices();
    };
    window.Asc.plugin.event_onDocumentContentReady = function () {
      const isPopup = window.location.hash && window.location.hash.includes('tab=');
      if (!isPopup) startBackgroundServices();
    };
    window.Asc.plugin.button = function () {
      this.executeCommand('close', '');
    };
  } else {
    // Standalone browser preview fallback
    window.addEventListener('DOMContentLoaded', bootUiIfWindow);
  }
})();
