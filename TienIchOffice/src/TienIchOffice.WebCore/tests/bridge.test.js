const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const rootDir = path.resolve(__dirname, '..', '..', '..');
const webCoreDir = path.resolve(__dirname, '..');
const ooStageDir = path.join(rootDir, 'build', 'staging-onlyoffice');
const wpsStageDir = path.join(rootDir, 'build', 'staging-wps');

function loadDataGlobals(target) {
  vm.runInNewContext(fs.readFileSync(path.join(webCoreDir, 'data', 'banks-data.js'), 'utf8'), target);
  vm.runInNewContext(fs.readFileSync(path.join(webCoreDir, 'data', 'unikey-data.js'), 'utf8'), target);
  vm.runInNewContext(fs.readFileSync(path.join(webCoreDir, 'data', 'address-data.js'), 'utf8'), target);
  vm.runInNewContext(fs.readFileSync(path.join(webCoreDir, 'core.js'), 'utf8'), target);
}

// =========================================================================
// 1. WPS Spreadsheets Host Bridge & Ribbon Mock Tests
// =========================================================================
function createMockWpsEnv() {
  const storage = new Map();
  const sheets = [];
  const exportedPdfs = [];
  let printPreviewCount = 0;
  let lastTaskPaneUrl = '';

  function makeSheet(name) {
    const grid = new Map();
    const key = (r, c) => `${r},${c}`;
    const cellObj = (r, c) => ({
      Row: r,
      Column: c,
      Left: (c - 1) * 80,
      Top: (r - 1) * 20,
      RowHeight: 18,
      get Value2() { return grid.has(key(r, c)) ? grid.get(key(r, c)) : ''; },
      set Value2(v) { grid.set(key(r, c), v); }
    });
    const makeRange = (r1, c1, r2, c2) => ({
      Row: r1,
      Column: c1,
      Left: 20,
      Top: 30,
      Rows: { Count: r2 - r1 + 1 },
      Columns: { Count: c2 - c1 + 1 },
      Cells: { Item: (dr, dc) => cellObj(r1 + dr - 1, c1 + dc - 1) },
      Font: { Bold: false, Color: 0 },
      Interior: { Color: 0 },
      Address: () => `R${r1}C${c1}:R${r2}C${c2}`,
      ExportAsFixedFormat: (type, filePath) => { exportedPdfs.push({ type, filePath }); }
    });
    return {
      Name: name,
      _grid: grid,
      Cells: { Item: (r, c) => cellObj(r, c) },
      Range: (tl, br) => {
        // Locate coordinates via cell probes if needed, or track directly
        return makeRange(tl._r, tl._c, br._r, br._c);
      },
      _makeRange: makeRange,
      Shapes: {
        _added: [],
        get Count() { return this._added.length; },
        Item(i) { return this._added[i - 1]; },
        AddPicture(src, link, save, left, top, w, h) {
          const arr = this._added;
          const sh = {
            src, link, save, left, top, w, h,
            Name: '', AlternativeText: '', Placement: 0,
            TopLeftCell: { Row: Math.floor(top / 20) + 1, Column: Math.floor(left / 80) + 1 },
            Delete() { const idx = arr.indexOf(sh); if (idx >= 0) arr.splice(idx, 1); }
          };
          arr.push(sh);
          return sh;
        }
      },
      PageSetup: { PrintArea: '' },
      Columns: { AutoFit() {} },
      PrintPreview() { printPreviewCount++; }
    };
  }

  // Wrap makeSheet so Cells.Item carries _r/_c
  function createSheet(name) {
    const s = makeSheet(name);
    const origCell = s.Cells.Item;
    s.Cells.Item = (r, c) => {
      const o = origCell(r, c);
      o._r = r;
      o._c = c;
      return o;
    };
    return s;
  }

  const sheet1 = createSheet('Sheet1');
  sheets.push(sheet1);

  const wb = {
    Worksheets: {
      get Count() { return sheets.length; },
      Item: i => sheets[i - 1],
      Add() {
        const ws = createSheet('Sheet' + (sheets.length + 1));
        sheets.push(ws);
        return ws;
      }
    }
  };

  let currentSel = sheet1._makeRange(1, 1, 1, 1);
  const app = {
    ScreenUpdating: true,
    ActiveWorkbook: wb,
    ActiveSheet: sheet1,
    get Selection() { return currentSel; },
    setSelection(r1, c1, r2, c2) { currentSel = sheet1._makeRange(r1, c1, r2, c2); },
    FileDialog: () => ({
      Title: '',
      InitialFileName: '',
      Show: () => -1,
      SelectedItems: { Count: 1, Item: () => 'C:\\Temp\\export-test.pdf' }
    })
  };

  const taskPanes = new Map();
  const wps = {
    EtApplication: () => app,
    PluginStorage: {
      getItem: k => storage.has(k) ? storage.get(k) : null,
      setItem: (k, v) => storage.set(k, String(v))
    },
    Env: { GetTempPath: () => 'C:\\Temp' },
    FileSystem: { writeAsBinaryString: () => {} },
    CreateTaskPane: url => {
      lastTaskPaneUrl = url;
      const tp = { ID: 'tp_1', Width: 0, Visible: false, Navigate: u => { lastTaskPaneUrl = u; } };
      taskPanes.set(tp.ID, tp);
      return tp;
    },
    GetTaskPane: id => taskPanes.get(id) || null
  };

  const sandbox = {
    console,
    Date,
    URLSearchParams,
    window: { location: { href: 'file:///C:/Users/Test/AppData/Roaming/kingsoft/wps/jsaddons/TienIchExcelVN_202701.01/index.html' } },
    wps
  };
  sandbox.self = sandbox;
  sandbox.window.wps = wps;
  loadDataGlobals(sandbox);
  vm.runInNewContext(fs.readFileSync(path.join(rootDir, 'src', 'TienIchOffice.WpsExcel', 'js', 'wps-host.js'), 'utf8'), sandbox);
  vm.runInNewContext(fs.readFileSync(path.join(rootDir, 'src', 'TienIchOffice.WpsExcel', 'js', 'wps-ribbon.js'), 'utf8'), sandbox);

  return {
    sandbox, app, sheet1, sheets, exportedPdfs,
    getPrintPreviewCount: () => printPreviewCount,
    getLastTaskPaneUrl: () => lastTaskPaneUrl
  };
}

test('WPS Ribbon: number reading, text transform, split name, CCCD, undo, PDF, print, report sheet', async () => {
  const env = createMockWpsEnv();
  const { sandbox, app, sheet1, sheets, exportedPdfs } = env;

  let invalidatedControl = '';
  assert.equal(sandbox.OnAddinLoad({ InvalidateControl: id => { invalidatedControl = id; } }), true);
  assert.equal(sandbox.GetUpdateLabel(), 'Cập nhật');
  sandbox.TienIchWpsHost.saveUpdateState({ hasUpdate: true, latestVersion: '202702.01', checkedAt: Date.now() });
  assert.equal(sandbox.GetUpdateLabel(), 'Có bản mới!');
  assert.equal(invalidatedControl, 'btnCheckUpdates');
  assert.equal(sandbox.GetImage({ Id: 'btnVietQR' }), 'images/btnVietQR.png');
  assert.equal(sandbox.GetImage({ Id: 'btnUniKey' }), 'images/mnuDoiCase.png');

  // 1. Read numbers VN -> right column + Undo
  sheet1.Cells.Item(1, 1).Value2 = 1250000;
  sheet1.Cells.Item(2, 1).Value2 = 50000;
  app.setSelection(1, 1, 2, 1);
  await sandbox.OnAction({ Id: 'btnNumVN' });
  assert.equal(sheet1.Cells.Item(1, 2).Value2, 'Một triệu hai trăm năm mươi nghìn đồng.');
  assert.equal(sheet1.Cells.Item(2, 2).Value2, 'Năm mươi nghìn đồng.');

  // 1b. Select "Chỉ đọc số" (number) via Ribbon & via hostAdapter.savePrefs -> must NOT append "đồng."
  await sandbox.OnAction({ Id: 'unitNumber' });
  sheet1.Cells.Item(1, 1).Value2 = 12345678;
  app.setSelection(1, 1, 1, 1);
  await sandbox.OnAction({ Id: 'btnNumVN' });
  assert.equal(sheet1.Cells.Item(1, 2).Value2, 'Mười hai triệu ba trăm bốn mươi lăm nghìn sáu trăm bảy mươi tám');

  // Also simulate panel dropdown updating prefs via hostAdapter.savePrefs
  sandbox.TienIchWpsHost.hostAdapter.savePrefs({ unit: 'usd' });
  await sandbox.OnAction({ Id: 'btnNumVN' });
  assert.equal(sheet1.Cells.Item(1, 2).Value2, 'Mười hai triệu ba trăm bốn mươi lăm nghìn sáu trăm bảy mươi tám đô la Mỹ.');

  // Undo restores previous value
  await sandbox.OnAction({ Id: 'btnUndoAddin' });
  assert.equal(sheet1.Cells.Item(1, 2).Value2, 'Mười hai triệu ba trăm bốn mươi lăm nghìn sáu trăm bảy mươi tám');

  // 2. Text transform in place
  sheet1.Cells.Item(3, 1).Value2 = '  việt nam  ';
  app.setSelection(3, 1, 3, 1);
  await sandbox.OnAction({ Id: 'btnDauMoiTu' });
  assert.equal(sheet1.Cells.Item(3, 1).Value2, 'Việt Nam');

  // 3. Split full name into 2 right columns
  sheet1.Cells.Item(4, 1).Value2 = 'Hồ Phương Lâm';
  app.setSelection(4, 1, 4, 1);
  await sandbox.OnAction({ Id: 'btnTachTen' });
  assert.equal(sheet1.Cells.Item(4, 2).Value2, 'Hồ Phương');
  assert.equal(sheet1.Cells.Item(4, 3).Value2, 'Lâm');

  // 4. CCCD batch analysis
  sheet1.Cells.Item(5, 1).Value2 = '001095001234';
  app.setSelection(5, 1, 5, 1);
  await sandbox.OnAction({ Id: 'btnCheckCCCD' });
  assert.equal(sheet1.Cells.Item(5, 2).Value2, 'Nam');
  assert.equal(sheet1.Cells.Item(5, 3).Value2, 1995);
  assert.equal(sheet1.Cells.Item(5, 4).Value2, 'Hà Nội');

  // 5. Export PDF & Print Preview
  app.setSelection(1, 1, 5, 4);
  await sandbox.OnAction({ Id: 'btnExportPDF' });
  assert.equal(exportedPdfs.length, 1);
  assert.equal(exportedPdfs[0].type, 0);
  assert.equal(exportedPdfs[0].filePath, 'C:\\Temp\\export-test.pdf');

  await sandbox.OnAction({ Id: 'btnPrintSelection' });
  assert.equal(env.getPrintPreviewCount(), 1);
  assert.equal(sheet1.PageSetup.PrintArea, 'R1C1:R5C4');

  // 6. Direct barcode insertion into the adjacent right cell + Clear Barcode + TaskPane navigation
  sheet1.Cells.Item(6, 1).Value2 = '1234567';
  app.setSelection(6, 1, 6, 1);
  await sandbox.OnAction({ Id: 'btnCode128' });
  assert.equal(sheet1.Shapes._added.length, 1);
  assert.equal(sheet1.Shapes._added[0].left, 82); // Column 2 (80) + 2pt padding
  assert.equal(sheet1.Shapes._added[0].AlternativeText, 'TienIchExcel:4:code128');

  await sandbox.OnAction({ Id: 'btnClearBarcode' });
  assert.equal(sheet1.Shapes._added.length, 0);

  // 6b. 1-click Ribbon MST lookup writes [Company, Address] into the next 2 right columns
  sandbox.fetch = async url => {
    assert.ok(url.includes('api.vietqr.io/v2/business/1201538248'));
    return {
      ok: true,
      json: async () => ({
        code: '00',
        data: { id: '1201538248', name: 'CÔNG TY TNHH BELLINTURF', address: 'Đồng Tháp' }
      })
    };
  };
  sheet1.Cells.Item(7, 1).Value2 = '1201538248';
  app.setSelection(7, 1, 7, 1);
  await sandbox.OnAction({ Id: 'btnLookupMST' });
  assert.equal(sheet1.Cells.Item(7, 2).Value2, 'CÔNG TY TNHH BELLINTURF');
  assert.equal(sheet1.Cells.Item(7, 3).Value2, 'Đồng Tháp');

  // Empty cell on btnLookupMST opens MST panel without error
  app.setSelection(9, 1, 9, 1);
  await sandbox.OnAction({ Id: 'btnLookupMST' });
  assert.match(env.getLastTaskPaneUrl(), /panel\.html#tab=mst/);

  await sandbox.OnAction({ Id: 'btnVietQR' });
  assert.match(env.getLastTaskPaneUrl(), /panel\.html#tab=vietqr/);
  await sandbox.OnAction({ Id: 'btnOpenBarcodePanel' });
  assert.match(env.getLastTaskPaneUrl(), /panel\.html#tab=barcode/);
  await sandbox.OnAction({ Id: 'btnConvertAddress' });
  assert.match(env.getLastTaskPaneUrl(), /panel\.html#tab=address/);
  await sandbox.OnAction({ Id: 'btnUniKey' });
  assert.match(env.getLastTaskPaneUrl(), /panel\.html#tab=unikey/);
  await sandbox.OnAction({ Id: 'btnFormulas' });
  assert.match(env.getLastTaskPaneUrl(), /panel\.html#tab=formulas/);
  await sandbox.OnAction({ Id: 'btnCheckUpdates' });
  assert.match(env.getLastTaskPaneUrl(), /panel\.html#tab=about&checkUpdate=1/);

  // 7. Create formatted report sheet with unique naming
  const name1 = await sandbox.TienIchWpsHost.hostAdapter.createReportSheet('DoiChieu', ['A', 'B'], [['x', 'y']]);
  const name2 = await sandbox.TienIchWpsHost.hostAdapter.createReportSheet('DoiChieu', ['A', 'B'], [['z', 'w']]);
  assert.equal(name1, 'DoiChieu');
  assert.equal(name2, 'DoiChieu_2');
  assert.equal(sheets.length, 3);
});

test('WPS staged package: ribbon.xml icons & escaped ampersands verified', () => {
  assert.ok(fs.existsSync(wpsStageDir), 'WPS staging directory must exist');
  const xml = fs.readFileSync(path.join(wpsStageDir, 'ribbon.xml'), 'utf8');
  assert.ok(xml.includes('id="tabTienIchExcel" label="Tiện ích"'), 'WPS tab label must be "Tiện ích"');
  assert.ok(xml.includes('id="btnUniKey" label="Đổi bảng mã"'), 'WPS UniKey button must be labeled "Đổi bảng mã"');
  assert.ok(xml.includes('id="btnFormulas"'), 'WPS ribbon must include formula guide button');

  // Every button and menu must have both screentip and supertip hover usage guides
  const controls = [...xml.matchAll(/<(?:button|menu)\s+([^>]+)>/g)].map(m => m[1]);
  assert.ok(controls.length >= 25);
  for (const attrs of controls) {
    assert.ok(/screentip="[^"]+"/.test(attrs), `Missing screentip on WPS Ribbon control: ${attrs}`);
    assert.ok(/supertip="[^"]+"/.test(attrs), `Missing supertip on WPS Ribbon control: ${attrs}`);
  }

  // Ensure no single unescaped '&' in label attributes (must be &amp;&amp; for literal &)
  const labels = [...xml.matchAll(/label="([^"]+)"/g)].map(m => m[1]);
  assert.ok(labels.length >= 20);
  for (const lbl of labels) {
    if (lbl.includes('&')) {
      assert.ok(lbl.includes('&amp;&amp;'), `Label should double-escape ampersand for RibbonX: ${lbl}`);
    }
  }

  // Every control with getImage="GetImage" must map to an existing PNG in staged images/
  const ids = [...xml.matchAll(/<(?:button|menu)\s+id="([^"]+)"[^>]*getImage="GetImage"/g)].map(m => m[1]);
  assert.ok(ids.length >= 20);
  for (const id of ids) {
    const iconFile = path.join(wpsStageDir, 'images', `${id}.png`);
    assert.ok(fs.existsSync(iconFile), `Missing staged WPS icon: ${iconFile}`);
  }
});

// =========================================================================
// 2. ONLYOFFICE Spreadsheets Plugin Manifest, Ribbon & 13 UDF Sandbox Tests
// =========================================================================
test('ONLYOFFICE staged plugin: config.json, Ribbon icons, and all 13 offline UDFs work', () => {
  assert.ok(fs.existsSync(ooStageDir), 'ONLYOFFICE staging directory must exist');
  const cfg = JSON.parse(fs.readFileSync(path.join(ooStageDir, 'config.json'), 'utf8'));
  assert.equal(cfg.guid, 'asc.{8BA3C1D5-61D8-4E7E-8F44-6C5F2F2131A9}');
  assert.equal(cfg.variations[0].type, 'background');
  assert.ok(cfg.variations[0].EditorsSupport.includes('cell'));
  assert.ok(fs.existsSync(path.join(ooStageDir, cfg.variations[0].icons[0])), 'Plugin root icon.png must exist');
  assert.ok(fs.existsSync(path.join(ooStageDir, 'plugins.js')), 'ONLYOFFICE SDK plugins.js must exist');

  // Mock ONLYOFFICE Asc.plugin + Api calculation engine
  let registeredToolbar = null;
  const customFuncs = {};
  const mockApi = {
    AddCustomFunctionLibrary(libName, fn) {
      assert.equal(libName, 'TienIchExcel');
      fn();
    },
    AddCustomFunction(fn) {
      customFuncs[fn.name] = fn;
    }
  };

  const Asc = {
    scope: {},
    plugin: {
      guid: cfg.guid,
      executeMethod(method, args) {
        if (method === 'AddToolbarMenuItem') registeredToolbar = args[0];
      },
      callCommand(fn, isClose, isCalc, cb) {
        const res = fn.call({});
        if (typeof cb === 'function') cb(res);
      }
    }
  };

  const sandbox = {
    console,
    Date,
    URLSearchParams,
    Asc,
    Api: mockApi,
    window: {
      location: { href: 'file:///plugin/index.html', hash: '' },
      addEventListener() {},
      Asc
    },
    document: { getElementById: () => null }
  };
  sandbox.self = sandbox;
  sandbox.window.Api = mockApi;

  loadDataGlobals(sandbox);
  sandbox.window.TienIchCore = sandbox.window.TienIchCore || sandbox.TienIchCore;
  sandbox.window.TIENICH_ADDRESS_ROWS = sandbox.window.TIENICH_ADDRESS_ROWS || sandbox.TIENICH_ADDRESS_ROWS;

  vm.runInNewContext(fs.readFileSync(path.join(ooStageDir, 'onlyoffice-plugin.js'), 'utf8'), sandbox);

  // Trigger ONLYOFFICE plugin init
  sandbox.window.Asc.plugin.init();

  // Verify Ribbon tab & all 19 button icons exist in staged folder
  assert.ok(registeredToolbar, 'AddToolbarMenuItem must be called');
  const tab = registeredToolbar.tabs[0];
  assert.equal(tab.text, 'Tiện ích Excel');
  assert.equal(tab.items.length, 19);
  for (const item of tab.items) {
    assert.equal(item.type, 'big-button', `Missing big-button type on ONLYOFFICE item: ${item.id}`);
    const iconPath = path.join(ooStageDir, item.icons);
    assert.ok(fs.existsSync(iconPath), `Missing ONLYOFFICE Ribbon icon: ${item.icons}`);
  }

  // Verify all 13 UDFs registered and return exact expected values
  const expectedNames = [
    'DOCSO', 'DOCSOEN', 'DIACHIMOI', 'DIACHIMOITRANGTHAI', 'DIACHIMOIGOIY',
    'KIEMTRACCCD', 'CCCD_GIOITINH', 'CCCD_NAMSINH', 'CCCD_TINHTHANH',
    'BODAU', 'LAMSACHTEXT', 'TACHHODEM', 'TACHTEN'
  ];
  for (const name of expectedNames) {
    assert.equal(typeof customFuncs[name], 'function', `Missing UDF: ${name}`);
  }

  assert.equal(customFuncs.DOCSO(1000000), 'Một triệu đồng.');
  assert.equal(customFuncs.DOCSOEN(25, 'usd'), 'Twenty five US dollars.');
  assert.equal(customFuncs.KIEMTRACCCD('001095001234'), true);
  assert.equal(customFuncs.KIEMTRACCCD('001A95001234'), false);
  assert.equal(customFuncs.CCCD_GIOITINH('001095001234'), 'Nam');
  assert.equal(customFuncs.CCCD_GIOITINH('001A95001234'), '');
  assert.equal(customFuncs.CCCD_NAMSINH('001095001234'), 1995);
  assert.equal(customFuncs.CCCD_NAMSINH('001A95001234'), '');
  assert.equal(customFuncs.CCCD_TINHTHANH('001095001234'), 'Hà Nội');
  assert.equal(customFuncs.CCCD_TINHTHANH('001A95001234'), '');
  assert.equal(customFuncs.BODAU('Tiếng Việt'), 'Tieng Viet');
  assert.equal(customFuncs.LAMSACHTEXT('  a\u00a0  b  '), 'a b');
  assert.equal(customFuncs.TACHHODEM('Hồ Phương Lâm'), 'Hồ Phương');
  assert.equal(customFuncs.TACHTEN('Hồ Phương Lâm'), 'Lâm');
  assert.ok(customFuncs.DIACHIMOI('Phường Trúc Bạch, Quận Ba Đình, Hà Nội').includes('Ba Đình'));
  assert.ok(customFuncs.DIACHIMOITRANGTHAI('Phường Trúc Bạch, Quận Ba Đình, Hà Nội').startsWith('Đã đối chiếu'));
  assert.ok(customFuncs.DIACHIMOIGOIY('Phường Trúc Bạch, Quận Ba Đình, Hà Nội').length > 0);
});

test('Shared Panel: every feature tab has a contextual guide and valid formula links', () => {
  const panelBox = { console };
  panelBox.self = panelBox;
  vm.runInNewContext(fs.readFileSync(path.join(webCoreDir, 'ui-panel.js'), 'utf8'), panelBox);
  const { FORMULA_DOCS, TAB_GUIDES } = panelBox.TienIchPanel;
  const expectedTabs = ['numbers', 'text', 'unikey', 'vietqr', 'barcode', 'mst', 'address', 'cccd', 'compare', 'translate'];
  const docNames = new Set(FORMULA_DOCS.map(f => f.name));
  assert.equal(TAB_GUIDES.rates, undefined, 'Rates tab should stay view-only without formula guide');
  assert.equal(docNames.has('TYGIAVCB'), false, 'TYGIAVCB formula must not be listed');
  for (const t of expectedTabs) {
    assert.ok(TAB_GUIDES[t], `Missing contextual guide for tab: ${t}`);
    assert.ok(TAB_GUIDES[t].steps.length >= 2, `Tab guide should have clear steps: ${t}`);
    for (const fnName of TAB_GUIDES[t].formulas) {
      assert.ok(docNames.has(fnName), `Tab ${t} references unknown formula ${fnName}`);
    }
  }

  // Exact 1-to-1 parity check between ExcelFunctions.cs [ExcelFunction(Name = "...")] and FORMULA_DOCS
  const cs = fs.readFileSync(path.join(rootDir, 'src', 'TienIchOffice.Excel', 'ExcelFunctions.cs'), 'utf8');
  const xllNames = new Set([...cs.matchAll(/\[ExcelFunction\([^)]*Name\s*=\s*"([^"]+)"/g)].map(m => m[1].toUpperCase()));
  assert.equal(xllNames.size, 15, 'ExcelFunctions.cs must register exactly 15 UDFs');
  assert.deepEqual([...docNames].sort(), [...xllNames].sort(), 'FORMULA_DOCS must match all 15 XLL UDFs 1-to-1');
});
