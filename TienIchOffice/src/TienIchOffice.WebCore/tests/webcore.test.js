const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const Core = require('../core.js');

const dataDir = path.join(__dirname, '..', 'data');
const unikeyTables = JSON.parse(fs.readFileSync(path.join(dataDir, 'unikey-data.json'), 'utf8'));
const addressRows = JSON.parse(fs.readFileSync(path.join(dataDir, 'address-data.json'), 'utf8'));
Core.UniKeyConverter.init(unikeyTables);
Core.AddressConverter.init(addressRows);

test('NumberReader: Vietnamese & English cases match C# Core', () => {
  assert.equal(Core.NumberReader.readVietnamese(0, 'dong'), 'Không đồng.');
  assert.equal(Core.NumberReader.readVietnamese(15, 'number'), 'Mười lăm');
  assert.equal(Core.NumberReader.readVietnamese(21, 'number'), 'Hai mươi mốt');
  assert.equal(Core.NumberReader.readVietnamese(105, 'number'), 'Một trăm lẻ năm');
  assert.equal(Core.NumberReader.readVietnamese(1234567, 'dong'), 'Một triệu hai trăm ba mươi bốn nghìn năm trăm sáu mươi bảy đồng.');
  assert.equal(Core.NumberReader.readVietnamese(-2500, 'usd'), 'Âm hai nghìn năm trăm đô la Mỹ.');
  assert.equal(Core.NumberReader.readEnglish(42, 'number'), 'Forty two');
  assert.equal(Core.NumberReader.readEnglish(1234, 'usd'), 'One thousand two hundred thirty four US dollars.');
  assert.equal(Core.NumberReader.parseInteger('1.234.567'), 1234567);
  assert.throws(() => Core.NumberReader.parseInteger('12.34'));
});

test('TextTools & UniKeyConverter', () => {
  assert.equal(Core.TextTools.stripAccents('Tiếng Việt có dấu Đđ'), 'Tieng Viet co dau Dd');
  assert.equal(Core.TextTools.cleanText('  Xin\u00a0\t chào   Việt\u200b  Nam  '), 'Xin chào Việt Nam');
  assert.equal(Core.TextTools.splitSurnameAndMiddle('  Nguyễn   Văn  An '), 'Nguyễn Văn');
  assert.equal(Core.TextTools.splitGivenName('  Nguyễn   Văn  An '), 'An');
  assert.equal(Core.TextTools.toSentenceCase('xin chào. thế giới!'), 'Xin chào. Thế giới!');
  assert.equal(Core.TextTools.toTitleCase('nguyễn văn an'), 'Nguyễn Văn An');
  assert.equal(Core.UniKeyConverter.convert('Vi\u00d6t Nam', 'tcvn', false), 'Việt Nam');
});

test('CccdParser validates and parses fields', () => {
  assert.equal(Core.CccdParser.isValid('001201012345'), true);
  assert.equal(Core.CccdParser.getGender('001201012345'), 'Nam');
  assert.equal(Core.CccdParser.getBirthYear('001201012345'), 2001);
  assert.equal(Core.CccdParser.getProvince('001201012345', false), 'Hà Nội');
  assert.equal(Core.CccdParser.getProvince('046195012345', true), 'Thừa Thiên Huế');
  assert.equal(Core.CccdParser.getProvince('046195012345', false), 'Huế');
  assert.equal(Core.CccdParser.isValid('999000123456'), false);
});

test('AddressConverter resolves full, 5-digit code, and partial split safely', () => {
  assert.ok(Core.AddressConverter.rowCount() > 10000);
  const full = Core.AddressConverter.resolve('123 Đường Thanh Niên, Phường Trúc Bạch, Quận Ba Đình, TP Hà Nội');
  assert.equal(full.success, true);
  assert.equal(full.newAddress, '123 Đường Thanh Niên, Phường Ba Đình, Thành phố Hà Nội');
  assert.ok(full.legal.includes('1656/NQ-UBTVQH15'));

  const byCode = Core.AddressConverter.resolve('00004');
  assert.equal(byCode.success, true);
  assert.equal(byCode.newAddress, 'Phường Ba Đình, Thành phố Hà Nội');

  const partial = Core.AddressConverter.resolve('Phường Ngọc Hà, Quận Ba Đình, Hà Nội');
  assert.equal(partial.success, false);
  assert.equal(partial.newAddress, '');
  assert.ok(partial.candidates.length > 0);
});

test('CodeService VietQR & EAN-13 validation', () => {
  assert.equal(Core.CodeService.isValidEan13('8934563138165'), true);
  assert.equal(Core.CodeService.isValidEan13('8934563138164'), false);
  const url = Core.CodeService.buildVietQrUrl('970422', '0123456789', '50.000', 'Thanh toán', 'Nguyễn Văn An');
  assert.ok(url.includes('970422-0123456789-compact2.png'));
  assert.ok(url.includes('amount=50000'));
  assert.ok(url.includes('accountName=Nguyen%20Van%20An'));
});

test('TranslationService, CurrencyService, MstLookupService, CompareTablesEngine', () => {
  const longVi = Array(40).fill('Xin chào Việt Nam').join(' ');
  const parts = Core.TranslationService.splitIntoChunks(longVi, 480);
  assert.ok(parts.length > 1);
  assert.equal(parts.join(''), longVi);
  assert.equal(Core.TranslationService.parseGoogleResponse('[[["Hello ","Xin chào "],["world","thế giới"]]]'), 'Hello world');
  assert.equal(Core.TranslationService.parseMyMemoryResponse('{"responseStatus":200,"responseData":{"translatedText":"Hello &amp; world"}}'), 'Hello & world');

  const xml = '<ExrateList><DateTime>12/26/2026 10:15:00 AM</DateTime><Exrate CurrencyCode="USD" CurrencyName="US DOLLAR" Buy="25,100.00" Transfer="25,130.00" Sell="25,450.00" /></ExrateList>';
  const fx = Core.CurrencyService.parseBankXml(xml);
  assert.equal(fx.rows.length, 1);
  const fxJson = Core.CurrencyService.parseBankJson({
    UpdatedDate: '2026-12-28T09:50:01+07:00',
    Data: [{ currencyCode: 'USD', currencyName: 'US DOLLAR', cash: '25660.00', transfer: '25690.00', sell: '26070.00' }]
  });
  assert.equal(fxJson.rows.length, 1);
  assert.equal(fxJson.rows[0].sell, '26,070.00');
  const fxFallback = Core.CurrencyService.parseOpenErJson({
    time_last_update_utc: 'Mon, 28 Dec 2026 00:00:01 +0000',
    rates: { USD: 0.0000392, EUR: 0.0000375 }
  });
  assert.ok(fxFallback.rows.some(r => r.code === 'USD'));
  const tsv = Core.CurrencyService.buildCopyTsv(fx, ['USD'], true);
  assert.ok(tsv.includes('USD\tUS DOLLAR\t25100.00\t25130.00\t25450.00'));

  const mstHtml = '<table class="table mobile-flex"><tr><td>Mã số thuế</td><td>0100109106</td></tr><tr><td>Tên đơn vị</td><td>CÔNG TY MẪU</td></tr><tr><td>Địa chỉ theo CQT</td><td>Hà Nội</td></tr></table>';
  const mst = Core.MstLookupService.parseThongTinCongTyHtml(mstHtml, '0100109106');
  assert.equal(mst.success, true);
  assert.equal(mst.company, 'CÔNG TY MẪU');
  const mstVqr = Core.MstLookupService.parseVietQrBusinessJson({
    code: '00',
    data: { id: '1201538248', name: 'CÔNG TY TNHH BELLINTURF', address: 'Đồng Tháp' }
  }, '1201538248');
  assert.equal(mstVqr.success, true);
  assert.equal(mstVqr.company, 'CÔNG TY TNHH BELLINTURF');
  assert.equal(mstVqr.address, 'Đồng Tháp');

  const cmp = Core.CompareTablesEngine.compareByKey(
    [['Ma', 'Ten', 'Tien'], ['A1', 'SP 1', '100'], ['A2', 'SP 2', '200']],
    [['Ma', 'Ten', 'Tien'], ['A1', 'SP 1', '100'], ['A2', 'SP 2', '250'], ['A3', 'SP 3', '300']],
    { keyColA: 1, keyColB: 1 }
  );
  assert.equal(cmp.exactMatch, 1);
  assert.equal(cmp.diffs.length, 1);
  assert.equal(cmp.onlyB.length, 1);
});

test('UpdateService: version comparison, latest.json manifest, and GitHub Releases fallback', () => {
  assert.equal(Core.UpdateService.compareVersions('202702.01', '202701.01'), 1);
  assert.equal(Core.UpdateService.compareVersions('2027.01.01', '202701.01'), 0);
  assert.equal(Core.UpdateService.isNewerAvailable('202702.01', '202701.01'), true);
  assert.equal(Core.UpdateService.isNewerAvailable('202701.01', '202701.01'), false);

  const m = Core.UpdateService.parseManifest({
    wpsVersion: '202702.01',
    wpsInstaller: 'CaiDat-TienIchExcel-WPS-202702.01-Setup.exe',
    wpsNotes: 'Bản cập nhật thử nghiệm'
  }, 'wps');
  assert.equal(m.hasUpdate, true);
  assert.equal(m.displayLatest, '2027.02.01');
  assert.ok(m.downloadUrl.endsWith('/CaiDat-TienIchExcel-WPS-202702.01-Setup.exe'));

  const fb = Core.UpdateService.parseGitHubReleaseFallback({
    name: 'Release 202702.01',
    assets: [
      { name: 'CaiDat-TienIchExcel-WPS-202702.01-Setup.exe', browser_download_url: 'https://example.com/wps.exe' }
    ]
  }, 'wps');
  assert.equal(fb.hasUpdate, true);
  assert.equal(fb.latestVersion, '202702.01');
});
