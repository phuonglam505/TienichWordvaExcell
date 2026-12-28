// SPDX-License-Identifier: GPL-2.0-or-later
// TienIchOffice.WebCore — Shared JavaScript core for ONLYOFFICE & WPS Spreadsheets
// Feature parity with TienIchOffice.Core (C# .NET 4.8) v202701.01
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.TienIchCore = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const AppInfo = {
    version: '202701.01',
    displayVersion: '2027.01.01',
    author: 'Hồ Phương Lâm',
    email: 'hophuonglam@outlook.com',
    homeUrl: 'https://phuonglam505.github.io',
    guideUrl: 'https://phuonglam505.github.io/tien-ich-office.html',
    repoUrl: 'https://github.com/phuonglam505/TienichWordvaExcell',
    releaseUrl: 'https://github.com/phuonglam505/TienichWordvaExcell/releases/tag/addin'
  };

  // =========================================================================
  // 1. VietnameseTextTools
  // =========================================================================
  const TextTools = {
    isDigitsOnly(s) {
      return typeof s === 'string' && s.length > 0 && /^[0-9]+$/.test(s);
    },

    stripAccents(input) {
      if (input === null || input === undefined) return '';
      return String(input)
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/Đ/g, 'D')
        .normalize('NFC');
    },

    cleanText(input) {
      if (input === null || input === undefined) return '';
      return String(input)
        .replace(/[\u00a0\u202f]/g, ' ')
        .replace(/[\u200b\ufeff]/g, '')
        .replace(/[\t\r\n]/g, ' ')
        .replace(/ {2,}/g, ' ')
        .trim();
    },

    toUpper(input) {
      return input == null ? '' : String(input).toUpperCase();
    },

    toLower(input) {
      return input == null ? '' : String(input).toLowerCase();
    },

    toSentenceCase(input, cleanFirst) {
      if (input == null) return '';
      const src = cleanFirst ? TextTools.cleanText(input) : String(input);
      const lower = src.toLowerCase();
      let out = '';
      let newSentence = true;
      for (let i = 0; i < lower.length; i++) {
        let ch = lower[i];
        if (newSentence && /\p{L}/u.test(ch)) {
          ch = ch.toUpperCase();
          newSentence = false;
        }
        out += ch;
        if (ch === '.' || ch === '!' || ch === '?' || ch === '\r' || ch === '\n') newSentence = true;
      }
      return out;
    },

    toTitleCase(input, cleanFirst) {
      if (input == null) return '';
      const src = cleanFirst ? TextTools.cleanText(input) : String(input);
      return src.toLowerCase().replace(/(^|[\s\-])(\p{L})/gu, (_, sep, ch) => sep + ch.toUpperCase());
    },

    transform(input, mode, cleanForCase) {
      const m = String(mode || '').toLowerCase();
      if (m === 'upper') return TextTools.toUpper(input);
      if (m === 'lower') return TextTools.toLower(input);
      if (m === 'sentence') return TextTools.toSentenceCase(input, !!cleanForCase);
      if (m === 'title') return TextTools.toTitleCase(input, !!cleanForCase);
      if (m === 'clean') return TextTools.cleanText(input);
      if (m === 'strip' || m === 'nodiacritics') return TextTools.stripAccents(input);
      throw new Error('Kiểu xử lý văn bản không hợp lệ: ' + mode);
    },

    splitSurnameAndMiddle(fullName) {
      const s = TextTools.cleanText(fullName);
      const pos = s.lastIndexOf(' ');
      return pos > 0 ? s.slice(0, pos).trim() : '';
    },

    splitGivenName(fullName) {
      const s = TextTools.cleanText(fullName);
      const pos = s.lastIndexOf(' ');
      return pos > 0 ? s.slice(pos + 1).trim() : s;
    }
  };

  // =========================================================================
  // 2. VietnameseNumberReader (±999,999,999,999,999)
  // =========================================================================
  const VI_DIGITS = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín'];
  const EN_ONES = [
    '', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine',
    'ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'
  ];
  const EN_TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];

  function readThreeVi(n, isFirstGroup) {
    const h = Math.floor(n / 100);
    const t = Math.floor((n % 100) / 10);
    const u = n % 10;
    const parts = [];
    if (h > 0 || !isFirstGroup) parts.push(VI_DIGITS[h], 'trăm');
    if (t > 1) {
      parts.push(VI_DIGITS[t], 'mươi');
      if (u === 1) parts.push('mốt');
      else if (u === 5) parts.push('lăm');
      else if (u > 0) parts.push(VI_DIGITS[u]);
    } else if (t === 1) {
      parts.push('mười');
      if (u === 5) parts.push('lăm');
      else if (u > 0) parts.push(VI_DIGITS[u]);
    } else if (u > 0) {
      if (h > 0 || !isFirstGroup) parts.push('lẻ');
      parts.push(VI_DIGITS[u]);
    }
    return parts.join(' ');
  }

  function readThreeEn(n) {
    const parts = [];
    if (n >= 100) parts.push(EN_ONES[Math.floor(n / 100)], 'hundred');
    const rem = n % 100;
    if (rem >= 20) {
      parts.push(EN_TENS[Math.floor(rem / 10)]);
      if (rem % 10 > 0) parts.push(EN_ONES[rem % 10]);
    } else if (rem > 0) {
      parts.push(EN_ONES[rem]);
    }
    return parts.join(' ');
  }

  const NumberReader = {
    MAX_ABS: 999999999999999,

    unitSuffix(unitMode, english) {
      if (unitMode === undefined || unitMode === null) unitMode = 'dong';
      const raw = String(unitMode);
      const mode = raw.trim().toLowerCase();
      if (mode === 'number' || mode === 'none' || mode === '') return '';
      if (mode === 'dong' || mode === 'vnd') return english ? ' dong.' : ' đồng.';
      if (mode === 'usd') return english ? ' US dollars.' : ' đô la Mỹ.';
      return raw;
    },

    parseInteger(input) {
      if (typeof input === 'number') {
        if (!Number.isFinite(input) || Math.trunc(input) !== input || Math.abs(input) > NumberReader.MAX_ABS) {
          throw new Error('Số nguyên phải nằm trong khoảng ±999.999.999.999.999.');
        }
        return input;
      }
      const s = String(input == null ? '' : input).trim().replace(/[\u00a0\u202f]/g, ' ');
      if (!s) throw new Error('Không có số để đọc.');
      if (!/^[+-]?(?:[0-9]+|[0-9]{1,3}(?:[., ][0-9]{3})+)$/.test(s)) {
        throw new Error('Chỉ đọc số nguyên. Có thể dùng dấu chấm, phẩy hoặc khoảng trắng để ngăn nhóm ba chữ số; không nhận số thập phân.');
      }
      const clean = s.replace(/[., ]/g, '');
      const num = Number(clean);
      if (!Number.isSafeInteger(num) || Math.abs(num) > NumberReader.MAX_ABS) {
        throw new Error('Số nguyên phải nằm trong khoảng ±999.999.999.999.999.');
      }
      return num;
    },

    read(n, english, unitModeOrCustom) {
      const num = NumberReader.parseInteger(n);
      const neg = num < 0;
      let val = Math.abs(num);
      let text = '';
      if (val === 0) {
        text = english ? 'zero' : 'không';
      } else {
        const groups = [0, 0, 0, 0, 0];
        for (let i = 0; i < 5; i++) {
          groups[i] = val % 1000;
          val = Math.floor(val / 1000);
        }
        const scales = english
          ? ['', 'thousand', 'million', 'billion', 'trillion']
          : ['', 'nghìn', 'triệu', 'tỷ', 'nghìn tỷ'];
        const chunks = [];
        let first = true;
        for (let i = 4; i >= 0; i--) {
          if (groups[i] > 0) {
            const gText = english ? readThreeEn(groups[i]) : readThreeVi(groups[i], first);
            chunks.push(scales[i] ? gText + ' ' + scales[i] : gText);
            first = false;
          }
        }
        text = chunks.join(' ').replace(/\s+/g, ' ').trim();
      }
      if (neg) text = (english ? 'negative ' : 'âm ') + text;
      text = text.charAt(0).toUpperCase() + text.slice(1);
      return text + NumberReader.unitSuffix(unitModeOrCustom, english);
    },

    readVietnamese(n, unitModeOrCustom) {
      return NumberReader.read(n, false, unitModeOrCustom === undefined ? 'dong' : unitModeOrCustom);
    },

    readEnglish(n, unitModeOrCustom) {
      return NumberReader.read(n, true, unitModeOrCustom === undefined ? 'dong' : unitModeOrCustom);
    }
  };

  // =========================================================================
  // 3. UniKeyConverter (TCVN3 / VNI Windows -> Unicode, GPL-2.0-or-later)
  // =========================================================================
  const CP1252_EXTRA = {
    0x20AC: 0x80, 0x201A: 0x82, 0x0192: 0x83, 0x201E: 0x84, 0x2026: 0x85, 0x2020: 0x86,
    0x2021: 0x87, 0x02C6: 0x88, 0x2030: 0x89, 0x0160: 0x8A, 0x2039: 0x8B, 0x0152: 0x8C,
    0x017D: 0x8E, 0x2018: 0x91, 0x2019: 0x92, 0x201C: 0x93, 0x201D: 0x94, 0x2022: 0x95,
    0x2013: 0x96, 0x2014: 0x97, 0x02DC: 0x98, 0x2122: 0x99, 0x0161: 0x9A, 0x203A: 0x9B,
    0x0153: 0x9C, 0x017E: 0x9E, 0x0178: 0x9F
  };

  let _unikeyCache = null;

  function buildUniKeyMaps(tables) {
    const tcvnMap = new Int32Array(256);
    for (let i = 0; i < tables.tcvn.length; i++) {
      const c = tables.tcvn[i];
      if (c !== 0 && (i === tables.tcvn.length - 1 || c !== tables.tcvn[i + 1])) tcvnMap[c] = i + 1;
    }
    const vniMap = new Int32Array(256);
    const vniPairs = new Map();
    for (let i = 0; i < tables.vni.length; i++) {
      const c = tables.vni[i];
      if ((c >> 8) !== 0) {
        vniMap[c >> 8] = -1;
        vniPairs.set(c, i);
      } else if (vniMap[c] === 0) {
        vniMap[c] = i + 1;
      }
    }
    return { unicode: tables.unicode, tcvnMap, vniMap, vniPairs };
  }

  function byteAt(text, idx) {
    if (idx >= text.length) return -1;
    const code = text.charCodeAt(idx);
    if (code <= 255) return code;
    return CP1252_EXTRA[code] !== undefined ? CP1252_EXTRA[code] : -1;
  }

  const UniKeyConverter = {
    init(tables) {
      if (tables && tables.unicode && tables.tcvn && tables.vni) {
        _unikeyCache = buildUniKeyMaps(tables);
      }
    },

    convert(text, source, uppercase, tables) {
      if (tables) UniKeyConverter.init(tables);
      if (!_unikeyCache && typeof window !== 'undefined' && window.TIENICH_UNIKEY) {
        UniKeyConverter.init(window.TIENICH_UNIKEY);
      }
      if (!_unikeyCache) throw new Error('Chưa nạp bảng mã UniKey.');
      if (source !== 'tcvn' && source !== 'vni') throw new Error('Chọn bảng mã nguồn TCVN3 hoặc VNI Windows.');

      const s = String(text == null ? '' : text);
      let out = '';
      for (let i = 0; i < s.length;) {
        const ch = byteAt(s, i);
        if (ch < 0) { out += s[i++]; continue; }
        let count = 1;
        let idx = (source === 'tcvn' ? _unikeyCache.tcvnMap : _unikeyCache.vniMap)[ch] - 1;
        if (source === 'vni') {
          if (idx === -2) throw new Error('Dấu VNI đứng riêng tại ký tự ' + (i + 1) + '.');
          if (idx >= 0) {
            const hi = byteAt(s, i + 1);
            if (hi > 0 && _unikeyCache.vniPairs.has(ch | (hi << 8))) {
              idx = _unikeyCache.vniPairs.get(ch | (hi << 8));
              count = 2;
            }
          }
        }
        let val = idx >= 0 ? String.fromCharCode(_unikeyCache.unicode[idx]) : s.slice(i, i + count);
        if (uppercase) val = val.toUpperCase();
        out += val;
        i += count;
      }
      return out;
    }
  };

  // =========================================================================
  // 4. CccdParser
  // =========================================================================
  const CCCD_PROVINCES = {
    '001': 'Hà Nội', '002': 'Hà Giang', '004': 'Cao Bằng', '006': 'Bắc Kạn', '008': 'Tuyên Quang',
    '010': 'Lào Cai', '011': 'Điện Biên', '012': 'Lai Châu', '014': 'Sơn La', '015': 'Yên Bái',
    '017': 'Hòa Bình', '019': 'Thái Nguyên', '020': 'Lạng Sơn', '022': 'Quảng Ninh', '024': 'Bắc Giang',
    '025': 'Phú Thọ', '026': 'Vĩnh Phúc', '027': 'Bắc Ninh', '030': 'Hải Dương', '031': 'Hải Phòng',
    '033': 'Hà Nội', '034': 'Thái Bình', '035': 'Hà Nam', '036': 'Nam Định', '037': 'Ninh Bình',
    '038': 'Thanh Hóa', '040': 'Nghệ An', '042': 'Hà Tĩnh', '044': 'Quảng Bình', '045': 'Quảng Trị',
    '046': 'Huế', '048': 'Đà Nẵng', '049': 'Quảng Nam', '051': 'Quảng Ngãi', '052': 'Bình Định',
    '054': 'Phú Yên', '056': 'Khánh Hòa', '058': 'Ninh Thuận', '060': 'Bình Thuận', '062': 'Kon Tum',
    '064': 'Gia Lai', '066': 'Đắk Lắk', '067': 'Đắk Nông', '068': 'Lâm Đồng', '070': 'Bình Phước',
    '072': 'Tây Ninh', '074': 'Bình Dương', '075': 'Đồng Nai', '077': 'Bà Rịa – Vũng Tàu',
    '079': 'TP. Hồ Chí Minh', '080': 'Long An', '082': 'Tiền Giang', '083': 'Bến Tre', '084': 'Trà Vinh',
    '086': 'Vĩnh Long', '087': 'Đồng Tháp', '089': 'An Giang', '091': 'Kiên Giang', '092': 'Cần Thơ',
    '093': 'Hậu Giang', '094': 'Sóc Trăng', '095': 'Bạc Liêu', '096': 'Cà Mau'
  };
  const CCCD_LEGACY = {
    '033': 'Hà Tây (cũ)', '046': 'Thừa Thiên Huế', '077': 'Bà Rịa - Vũng Tàu',
    '079': 'Gia Định / Sài Gòn', '092': 'Cần Thơ (tỉnh cũ)'
  };

  const CccdParser = {
    normalize(input) {
      return String(input == null ? '' : input).trim();
    },
    isValid(input) {
      const s = CccdParser.normalize(input);
      return s.length === 12 && TextTools.isDigitsOnly(s) && !!CCCD_PROVINCES[s.slice(0, 3)];
    },
    getGender(input) {
      const s = CccdParser.normalize(input);
      if (!CccdParser.isValid(s)) return '';
      return (Number(s[3]) % 2 === 0) ? 'Nam' : 'Nữ';
    },
    getBirthYear(input) {
      const s = CccdParser.normalize(input);
      if (!CccdParser.isValid(s)) return null;
      const century = 1900 + Math.floor(Number(s[3]) / 2) * 100;
      return century + Number(s.slice(4, 6));
    },
    getProvince(input, useLegacyName) {
      const s = CccdParser.normalize(input);
      if (!CccdParser.isValid(s)) return '';
      const code = s.slice(0, 3);
      if (useLegacyName && CCCD_LEGACY[code]) return CCCD_LEGACY[code];
      return CCCD_PROVINCES[code] || '';
    },
    parse(input) {
      if (!CccdParser.isValid(input)) return { isValid: false, gender: '', birthYear: null, province: '', legacyProvince: '' };
      return {
        isValid: true,
        gender: CccdParser.getGender(input),
        birthYear: CccdParser.getBirthYear(input),
        province: CccdParser.getProvince(input, false),
        legacyProvince: CccdParser.getProvince(input, true)
      };
    }
  };

  // =========================================================================
  // 5. AddressConverter (Offline O(1) indexed, 11,963 rows — 2026.10.8 + NSO)
  // =========================================================================
  const ADDR_PREFIXES = [
    'thanh pho ', 'thi xa ', 'thi tran ', 'dac khu ',
    'phuong ', 'huyen ', 'quan ', 'tinh ', 'xa ',
    'tp ', 'tx ', 'tt ', 'p ', 'q ', 'h ', 't ', 'x '
  ];
  const ADDR_MISSING_MSG = 'Chưa khớp: cần xã/phường, quận/huyện cũ, tỉnh/thành cũ, cách nhau bằng dấu phẩy; kiểm tra địa chỉ đã mới hoặc ngoài danh mục';

  let _addrRows = null;
  let _addrIndex = null;

  function addAddrKey(map, key, idx) {
    let arr = map.get(key);
    if (!arr) { arr = []; map.set(key, arr); }
    arr.push(idx);
  }

  const AddressConverter = {
    normalizePart(value) {
      if (!value) return '';
      let s = TextTools.stripAccents(String(value)).toLowerCase()
        .replace(/\u00a0/g, ' ')
        .replace(/\./g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
      for (const prefix of ADDR_PREFIXES) {
        if (s.startsWith(prefix)) {
          s = s.slice(prefix.length).trim();
          break;
        }
      }
      if (s === 'hcm' || s === 'tphcm' || s === 'ho chi minh city') s = 'ho chi minh';
      if (s === 'thua thien hue') s = 'hue';
      return s.replace(/nt moc chau/g, 'nong truong moc chau');
    },

    init(rows) {
      if (!Array.isArray(rows) || rows.length === 0) return;
      _addrRows = rows;
      const idx = new Map();
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        const w = AddressConverter.normalizePart(r[1]);
        const d = AddressConverter.normalizePart(r[2]);
        const p = AddressConverter.normalizePart(r[3]);
        addAddrKey(idx, 'F|' + p + '|' + d + '|' + w, i);
        addAddrKey(idx, 'S|' + p + '|' + w, i);
        addAddrKey(idx, 'C|' + String(r[0] || ''), i);
      }
      _addrIndex = idx;
    },

    ensureLoaded() {
      if (!_addrIndex && typeof window !== 'undefined' && Array.isArray(window.TIENICH_ADDRESS_ROWS)) {
        AddressConverter.init(window.TIENICH_ADDRESS_ROWS);
      }
      return !!_addrIndex;
    },

    rowCount() {
      return AddressConverter.ensureLoaded() ? _addrRows.length : 0;
    },

    resolve(input) {
      const res = { success: false, newAddress: '', status: '', candidates: '', legal: '' };
      if (input === null || input === undefined) return res;
      const str = String(input);
      const trimmed = str.trim();
      if (!trimmed) return res;
      if (!AddressConverter.ensureLoaded()) {
        res.status = 'Chưa nạp dữ liệu địa chỉ hành chính.';
        return res;
      }

      let matches = null;
      let parts = null;
      let start = 0;

      if (trimmed.length === 5 && TextTools.isDigitsOnly(trimmed)) {
        matches = _addrIndex.get('C|' + trimmed) || null;
        if (!matches) { res.status = ADDR_MISSING_MSG; return res; }
      } else {
        parts = str.split(',');
        let n = parts.length - 1;
        while (n >= 0 && !parts[n].trim()) n--;
        if (n < 1) { res.status = ADDR_MISSING_MSG; return res; }
        const last = AddressConverter.normalizePart(parts[n]);
        if (last === 'viet nam' || last === 'vietnam') n--;
        if (n < 1) { res.status = ADDR_MISSING_MSG; return res; }

        const p = AddressConverter.normalizePart(parts[n]);
        if (n >= 2) {
          const d = AddressConverter.normalizePart(parts[n - 1]);
          const w = AddressConverter.normalizePart(parts[n - 2]);
          const m = _addrIndex.get('F|' + p + '|' + d + '|' + w);
          if (m) { matches = m; start = n - 2; }
        }
        if (!matches) {
          const w = AddressConverter.normalizePart(parts[n - 1]);
          const m = _addrIndex.get('S|' + p + '|' + w);
          if (m) { matches = m; start = n - 1; }
        }
        if (!matches) { res.status = ADDR_MISSING_MSG; return res; }
      }

      const oldCodes = new Set();
      const newCodes = new Set();
      const candList = [];
      const legalList = [];
      let allFull = true;
      let hasUnknown = false;
      let historical = false;

      for (const i of matches) {
        const r = _addrRows[i];
        oldCodes.add(String(r[0] || ''));
        const nc = String(r[7] || '');
        if (nc && !newCodes.has(nc)) {
          newCodes.add(nc);
          candList.push(String(r[4] || '') + ', ' + String(r[5] || ''));
        }
        const mt = String(r[6] || '').toLowerCase();
        if (mt !== 'full') allFull = false;
        if (mt === 'unknown') hasUnknown = true;
        if (String(r[9] || '').startsWith('NSO')) historical = true;
        const lg = String(r[8] || '');
        if (lg && !legalList.includes(lg)) legalList.push(lg);
      }

      res.candidates = candList.join('\n');
      res.legal = legalList.join(';');

      if (hasUnknown) {
        res.status = 'Cần kiểm tra: chưa đủ căn cứ nối lịch sử 2024–2025; gợi ý (nếu có) chưa phải kết quả xác nhận';
      } else if (oldCodes.size > 1) {
        res.status = 'Cần kiểm tra: trùng tên hoặc khác thời kỳ; bổ sung quận/huyện, đối chiếu mã xã cũ và ngày hiệu lực';
      } else if (newCodes.size !== 1 || !allFull) {
        res.status = 'Cần kiểm tra: xã/phường cũ bị chia hoặc sáp nhập một phần';
      } else {
        let prefix = '';
        if (parts) {
          for (let i = 0; i < start; i++) {
            if (parts[i].trim()) prefix += parts[i] + ',';
          }
        }
        if (prefix) prefix += ' ';
        res.newAddress = prefix + res.candidates;
        res.status = historical
          ? 'Đã đối chiếu qua lịch sử sáp nhập 2024–2025'
          : 'Đã đối chiếu: sáp nhập toàn bộ';
        res.success = true;
      }
      return res;
    }
  };

  // =========================================================================
  // 6. CodeService (VietQR, Code 128, Code 39, EAN-13, QR UTF-8)
  // =========================================================================
  const CodeService = {
    getBanks() {
      return (typeof window !== 'undefined' && Array.isArray(window.TIENICH_BANKS)) ? window.TIENICH_BANKS : [];
    },

    isValidEan13(s) {
      if (!/^[0-9]{12,13}$/.test(String(s || ''))) return false;
      const str = String(s);
      let total = 0;
      for (let i = 0; i < 12; i++) total += Number(str[i]) * (i % 2 === 0 ? 1 : 3);
      return str.length === 12 || Number(str[12]) === (10 - (total % 10)) % 10;
    },

    utf8ByteLength(str) {
      if (typeof TextEncoder !== 'undefined') return new TextEncoder().encode(str).length;
      return unescape(encodeURIComponent(str)).length;
    },

    buildCodeUrl(kind, rawText) {
      let text = String(rawText == null ? '' : rawText).trim();
      if (!text) throw new Error('Nhập nội dung cần tạo mã.');
      const k = String(kind || '').trim().toLowerCase();
      if (k === 'qr') {
        if (CodeService.utf8ByteLength(text) > 2000) throw new Error('QR tối đa 2.000 byte UTF-8; hãy rút ngắn nội dung.');
        return 'https://api.qrserver.com/v1/create-qr-code/?size=900x900&margin=24&format=png&charset-source=UTF-8&data=' + encodeURIComponent(text);
      }
      if (k === 'ean13') {
        if (!CodeService.isValidEan13(text)) throw new Error('EAN-13 cần 12 chữ số hoặc 13 chữ số có số kiểm tra đúng.');
      } else if (k === 'code39') {
        text = text.toUpperCase();
        if (!/^[0-9A-Z\-. $/+%]+$/.test(text)) throw new Error('Code 39 chỉ nhận A-Z, số và ký hiệu - . khoảng trắng $ / + %.');
      } else if (k === 'code128') {
        for (let i = 0; i < text.length; i++) {
          const c = text.charCodeAt(i);
          if (c < 32 || c > 126) throw new Error('Code 128 chỉ nhận ASCII 32–126. Dùng QR cho tiếng Việt.');
        }
      } else {
        throw new Error('Loại mã không hợp lệ: ' + kind);
      }
      if (text.length > 80) throw new Error('Mã vạch tối đa 80 ký tự. Dùng QR nếu nội dung dài.');
      return 'https://bwipjs-api.metafloor.com/?bcid=' + k +
        '&text=' + encodeURIComponent(text) +
        '&scale=6&height=18&includetext&textsize=12&monochrome&backgroundcolor=FFFFFF&paddingwidth=12&paddingheight=6';
    },

    buildVietQrUrl(bankBin, account, amount, memo, accountName) {
      const bin = String(bankBin || '').trim();
      const acc = String(account || '').trim();
      const amt = String(amount || '').trim().replace(/[.,\s\u00a0]/g, '');
      const mem = String(memo || '').trim();
      const accName = String(accountName || '').trim();

      if (!/^[0-9]{6}$/.test(bin)) throw new Error('Chọn ngân hàng hợp lệ.');
      if (!/^[A-Za-z0-9]{1,19}$/.test(acc)) throw new Error('Số tài khoản cần 1–19 ký tự chữ hoặc số.');
      if (amt && (!/^[0-9]{1,13}$/.test(amt) || Number(amt) <= 0)) {
        throw new Error('Số tiền là số nguyên VND dương, tối đa 13 chữ số; có thể nhập 50000 hoặc 50.000 hoặc để trống.');
      }
      if (mem.length > 50) throw new Error('Nội dung tối đa 50 ký tự.');
      if (accName.length > 60) throw new Error('Tên chủ tài khoản tối đa 60 ký tự.');

      const cleanMemo = TextTools.stripAccents(mem);
      if (!/^[A-Za-z0-9 ]*$/.test(cleanMemo)) throw new Error('Nội dung chỉ dùng chữ, số và khoảng trắng; dấu tiếng Việt được tự động bỏ.');
      const cleanName = TextTools.stripAccents(accName);
      if (!/^[A-Za-z0-9 ]*$/.test(cleanName)) throw new Error('Tên chủ tài khoản chỉ dùng chữ, số và khoảng trắng.');

      const template = (!amt && !cleanName) ? 'compact' : 'compact2';
      const base = 'https://img.vietqr.io/image/' + bin + '-' + acc + '-' + template + '.png';
      const q = [];
      if (amt) q.push('amount=' + amt);
      if (cleanMemo) q.push('addInfo=' + encodeURIComponent(cleanMemo));
      if (cleanName) q.push('accountName=' + encodeURIComponent(cleanName));
      return q.length ? base + '?' + q.join('&') : base;
    }
  };

  // =========================================================================
  // 7. TranslationService (MyMemory + Google web + Auto fallback)
  // =========================================================================
  const SUPPORTED_LANGUAGES = [
    { code: 'vi', name: 'Tiếng Việt (vi)' },
    { code: 'en', name: 'Tiếng Anh (en)' },
    { code: 'ja', name: 'Tiếng Nhật (ja)' },
    { code: 'ko', name: 'Tiếng Hàn (ko)' },
    { code: 'zh-CN', name: 'Tiếng Trung giản thể (zh-CN)' },
    { code: 'zh-TW', name: 'Tiếng Trung phồn thể (zh-TW)' },
    { code: 'fr', name: 'Tiếng Pháp (fr)' },
    { code: 'de', name: 'Tiếng Đức (de)' },
    { code: 'th', name: 'Tiếng Thái (th)' },
    { code: 'es', name: 'Tiếng Tây Ban Nha (es)' },
    { code: 'ru', name: 'Tiếng Nga (ru)' },
    { code: 'id', name: 'Tiếng Indonesia (id)' }
  ];

  const TranslationService = {
    SUPPORTED_LANGUAGES,

    isValidEmail(s) {
      if (!s) return true;
      return s.length <= 254 && !s.includes('..') && /^[^\s@]+@[^\s@.]+(?:\.[^\s@.]+)+$/.test(s);
    },

    splitIntoChunks(text, maxUtf8Bytes) {
      const limit = maxUtf8Bytes || 480;
      const parts = [];
      let start = 0;
      while (start < text.length) {
        let end = start;
        let bytes = 0;
        let lastSpace = -1;
        while (end < text.length) {
          const cp = text.codePointAt(end);
          const len = cp > 0xFFFF ? 2 : 1;
          const n = CodeService.utf8ByteLength(text.slice(end, end + len));
          if (bytes + n > limit) break;
          bytes += n;
          if (/\s/.test(text[end])) lastSpace = end;
          end += len;
        }
        if (end < text.length && lastSpace > start) end = lastSpace + 1;
        if (end === start) throw new Error('Không chia được văn bản dịch.');
        parts.push(text.slice(start, end));
        start = end;
      }
      return parts;
    },

    parseGoogleResponse(jsonStr) {
      const data = typeof jsonStr === 'string' ? JSON.parse(jsonStr) : jsonStr;
      if (!Array.isArray(data) || !Array.isArray(data[0])) throw new Error('Không đọc được bản dịch Google web.');
      const out = data[0].map(seg => (Array.isArray(seg) && typeof seg[0] === 'string' ? seg[0] : '')).join('');
      if (!out) throw new Error('Google web không trả bản dịch.');
      return out;
    },

    parseMyMemoryResponse(jsonStr) {
      const data = typeof jsonStr === 'string' ? JSON.parse(jsonStr) : jsonStr;
      if (!data || typeof data !== 'object') throw new Error('Không đọc được bản dịch MyMemory.');
      if (String(data.quotaFinished).toLowerCase() === 'true' || String(data.responseStatus) === '429') {
        const err = new Error('MyMemory hết hạn mức hoặc giới hạn lượt gọi.');
        err.isQuota = true;
        throw err;
      }
      if (String(data.responseStatus) !== '200') throw new Error('MyMemory từ chối yêu cầu dịch.');
      const t = data.responseData && data.responseData.translatedText;
      if (!t) throw new Error('MyMemory không trả bản dịch.');
      return String(t)
        .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"').replace(/&#0?39;/g, "'");
    },

    async translate(text, opts) {
      const source = (opts && opts.source) || 'vi';
      const target = (opts && opts.target) || 'en';
      const provider = (opts && opts.provider) || 'auto';
      const email = (opts && opts.email) || '';
      const maxChars = (opts && opts.maxChars) || 5000;
      const isCancelled = (opts && opts.isCancelled) || (() => false);
      const onProgress = (opts && opts.onProgress) || null;
      const fetcher = (opts && opts.fetchImpl) || (typeof fetch === 'function' ? fetch : null);

      const s = String(text == null ? '' : text);
      if (!s || s.length > maxChars) throw new Error('Chọn từ 1 đến ' + maxChars + ' ký tự để dịch.');
      if (!TranslationService.isValidEmail(email)) throw new Error('Email MyMemory không hợp lệ.');
      if (source === target) return s;
      if (!fetcher) throw new Error('Môi trường không hỗ trợ fetch().');

      const requestChunk = async (prov, chunk) => {
        const url = prov === 'googleweb'
          ? 'https://translate.googleapis.com/translate_a/single?client=gtx&dt=t&sl=' + encodeURIComponent(source) + '&tl=' + encodeURIComponent(target) + '&q=' + encodeURIComponent(chunk)
          : 'https://api.mymemory.translated.net/get?q=' + encodeURIComponent(chunk) + '&langpair=' + encodeURIComponent(source + '|' + target) + (email ? '&de=' + encodeURIComponent(email) : '');
        const resp = await fetcher(url);
        if (resp.status === 429) {
          const e = new Error('Giới hạn lượt gọi ' + prov);
          e.isQuota = true;
          throw e;
        }
        if (!resp.ok) throw new Error('HTTP ' + resp.status + ' từ ' + prov);
        const raw = await resp.text();
        return prov === 'googleweb' ? TranslationService.parseGoogleResponse(raw) : TranslationService.parseMyMemoryResponse(raw);
      };

      const parts = TranslationService.splitIntoChunks(s, 480);
      let out = '';
      for (let i = 0; i < parts.length; i++) {
        if (isCancelled()) throw new Error('Đã dừng dịch.');
        if (onProgress) onProgress(i, parts.length);
        const part = parts[i];
        if (!part.trim()) {
          out += part;
        } else if (provider === 'googleweb') {
          out += await requestChunk('googleweb', part);
        } else {
          try {
            out += await requestChunk('mymemory', part);
          } catch (ex) {
            if (provider === 'auto' && ex && ex.isQuota) {
              out += await requestChunk('googleweb', part);
            } else {
              throw ex;
            }
          }
        }
      }
      if (onProgress) onProgress(parts.length, parts.length);
      return out;
    }
  };

  // =========================================================================
  // 8. CurrencyService (Vietcombank JSON + XML + Open ER-API fallback + TSV)
  // =========================================================================
  const FX_COMMON_NAMES = {
    USD: 'US DOLLAR', EUR: 'EURO', GBP: 'POUND STERLING', JPY: 'YEN',
    AUD: 'AUSTRALIAN DOLLAR', SGD: 'SINGAPORE DOLLAR', THB: 'BAHT',
    CAD: 'CANADIAN DOLLAR', CHF: 'SWISS FRANC', HKD: 'HONGKONG DOLLAR',
    CNY: 'YUAN RENMINBI', KRW: 'SOUTH KOREAN WON', MYR: 'MALAYSIAN RINGGIT',
    TWD: 'NEW TAIWAN DOLLAR', NZD: 'NEW ZEALAND DOLLAR', RUB: 'RUSSIAN RUBLE',
    SEK: 'SWEDISH KRONA', NOK: 'NORWEGIAN KRONER', DKK: 'DANISH KRONE',
    INR: 'INDIAN RUPEE', KWD: 'KUWAITI DINAR', SAR: 'SAUDI RIAL'
  };

  function fmtFxNumber(val) {
    if (val === null || val === undefined) return '-';
    const s = String(val).trim();
    if (!s || s === '-' || s === '0' || s === '0.00') return '-';
    const n = Number(s.replace(/,/g, ''));
    if (!Number.isFinite(n) || n <= 0) return s;
    return n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  const CurrencyService = {
    BANK_URL: 'https://www.vietcombank.com.vn/KHCN/Cong-cu-tien-ich/Ty-gia',
    JSON_URL: 'https://www.vietcombank.com.vn/api/exchangerates?date=',
    XML_URL: 'https://portal.vietcombank.com.vn/Usercontrols/TVPortal.TyGia/pXML.aspx?b=10',
    FALLBACK_ER_URL: 'https://open.er-api.com/v6/latest/VND',

    parseBankJson(jsonInput) {
      const data = typeof jsonInput === 'string' ? JSON.parse(jsonInput) : jsonInput;
      const list = data && Array.isArray(data.Data) ? data.Data : [];
      if (!list.length) throw new Error('API Vietcombank không có dữ liệu tỷ giá.');

      const rows = [];
      const seen = new Set();
      for (const item of list) {
        const code = String(item.currencyCode || '').trim().toUpperCase();
        if (!code || seen.has(code)) continue;
        seen.add(code);
        rows.push({
          code,
          name: String(item.currencyName || FX_COMMON_NAMES[code] || code).trim(),
          buyCash: fmtFxNumber(item.cash),
          buyTransfer: fmtFxNumber(item.transfer),
          sell: fmtFxNumber(item.sell)
        });
      }
      if (!seen.has('USD')) throw new Error('Bảng tỷ giá thiếu dữ liệu USD để xác minh nguồn.');
      let pub = String(data.UpdatedDate || data.Date || '').trim();
      if (pub) {
        const dt = new Date(pub);
        if (!Number.isNaN(dt.getTime())) pub = dt.toLocaleString('vi-VN');
      }
      return {
        source: 'Vietcombank',
        publishedText: pub || new Date().toLocaleDateString('vi-VN'),
        retrievedAt: new Date().toLocaleString('vi-VN'),
        rows
      };
    },

    parseOpenErJson(jsonInput) {
      const data = typeof jsonInput === 'string' ? JSON.parse(jsonInput) : jsonInput;
      const rates = data && data.rates ? data.rates : null;
      if (!rates || !rates.USD) throw new Error('Nguồn dự phòng không có dữ liệu tỷ giá.');
      const rows = [];
      for (const code of Object.keys(FX_COMMON_NAMES)) {
        const r = Number(rates[code]);
        if (!Number.isFinite(r) || r <= 0) continue;
        const vnd = fmtFxNumber(1 / r);
        rows.push({
          code,
          name: FX_COMMON_NAMES[code],
          buyCash: '-',
          buyTransfer: vnd,
          sell: vnd
        });
      }
      return {
        source: 'Tỷ giá tham khảo (ExchangeRate-API)',
        publishedText: String(data.time_last_update_utc || '').trim() || new Date().toLocaleDateString('vi-VN'),
        retrievedAt: new Date().toLocaleString('vi-VN'),
        rows
      };
    },

    async fetchRates() {
      const errs = [];
      // 1. Official Vietcombank JSON API (CORS-compatible with file:// WebView)
      try {
        const r1 = await fetch(CurrencyService.JSON_URL);
        if (r1.ok) return CurrencyService.parseBankJson(await r1.json());
        errs.push('VCB JSON HTTP ' + r1.status);
      } catch (e) {
        errs.push('VCB JSON: ' + (e && e.message ? e.message : String(e)));
      }
      // 2. Official Vietcombank XML endpoint (for non-CORS hosts)
      try {
        const r2 = await fetch(CurrencyService.XML_URL);
        if (r2.ok) return CurrencyService.parseBankXml(await r2.text());
        errs.push('VCB XML HTTP ' + r2.status);
      } catch (e) {
        errs.push('VCB XML: ' + (e && e.message ? e.message : String(e)));
      }
      // 3. Universal CORS fallback (Open ExchangeRate-API)
      try {
        const r3 = await fetch(CurrencyService.FALLBACK_ER_URL);
        if (r3.ok) return CurrencyService.parseOpenErJson(await r3.json());
        errs.push('ER-API HTTP ' + r3.status);
      } catch (e) {
        errs.push('ER-API: ' + (e && e.message ? e.message : String(e)));
      }
      throw new Error('Không tải được tỷ giá ngoại tệ. Kiểm tra kết nối mạng (' + errs[0] + ').');
    },

    parseBankXml(xmlText) {
      const s = String(xmlText || '');
      if (!/<ExrateList\b/i.test(s)) throw new Error('Nguồn trả về không phải bảng tỷ giá Vietcombank.');
      const dtMatch = s.match(/<DateTime>\s*([^<]+?)\s*<\/DateTime>/i);
      if (!dtMatch) throw new Error('Bảng tỷ giá thiếu thời điểm công bố.');

      const rows = [];
      const seen = new Set();
      const re = /<Exrate\b([^>]+?)\/?\s*>/gi;
      let m;
      while ((m = re.exec(s)) !== null) {
        const attrs = {};
        const aRe = /([A-Za-z0-9_]+)\s*=\s*["']([^"']*)["']/g;
        let am;
        while ((am = aRe.exec(m[1])) !== null) attrs[am[1]] = am[2].trim();
        const code = attrs.CurrencyCode || '';
        if (!code || seen.has(code)) continue;
        seen.add(code);
        rows.push({
          code,
          name: attrs.CurrencyName || code,
          buyCash: attrs.Buy || '-',
          buyTransfer: attrs.Transfer || '-',
          sell: attrs.Sell || '-'
        });
      }
      if (!seen.has('USD')) throw new Error('Bảng tỷ giá thiếu dữ liệu USD để xác minh nguồn.');
      return { source: 'Vietcombank', publishedText: dtMatch[1].trim(), retrievedAt: new Date().toLocaleString('vi-VN'), rows };
    },

    escapeCell(text) {
      const s = String(text == null ? '' : text).replace(/[\t\r\n]/g, ' ');
      return s && '=+@-'.includes(s[0]) ? "'" + s : s;
    },

    buildCopyTsv(table, selectedCodes, includeSource) {
      const filter = Array.isArray(selectedCodes) && selectedCodes.length ? new Set(selectedCodes) : null;
      const lines = [];
      if (includeSource !== false) {
        lines.push('Nguồn\tVietcombank\t' + CurrencyService.BANK_URL);
        lines.push('Công bố\t' + table.publishedText);
        lines.push('Tải về\t' + table.retrievedAt);
        lines.push('Đơn vị\tVND cho 1 đơn vị ngoại tệ; tỷ giá tham khảo');
        lines.push('');
      }
      lines.push('Mã ngoại tệ\tTên ngoại tệ\tMua tiền mặt\tMua chuyển khoản\tBán');
      let count = 0;
      for (const r of table.rows) {
        if (filter && !filter.has(r.code)) continue;
        const fmt = v => (!v || v === '-' ? '-' : String(v).replace(/,/g, ''));
        lines.push([CurrencyService.escapeCell(r.code), CurrencyService.escapeCell(r.name), fmt(r.buyCash), fmt(r.buyTransfer), fmt(r.sell)].join('\t'));
        count++;
      }
      if (!count) throw new Error('Chưa chọn dòng tỷ giá để sao chép.');
      return lines.join('\r\n');
    }
  };

  // =========================================================================
  // 9. MstLookupService
  // =========================================================================
  function stripHtmlPlain(html) {
    return TextTools.cleanText(
      String(html || '')
        .replace(/<(script|style)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, '')
        .replace(/<[^>]*>/g, ' ')
        .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"').replace(/&#0?39;/g, "'").replace(/&nbsp;/g, ' ')
    );
  }

  const MstLookupService = {
    normalizeMst(value) {
      const s = String(value == null ? '' : value).trim();
      if (s.length === 10 && TextTools.isDigitsOnly(s)) return s;
      if (s.length === 13 && TextTools.isDigitsOnly(s)) return s.slice(0, 10) + '-' + s.slice(10);
      if (s.length === 14 && s[10] === '-' && TextTools.isDigitsOnly(s.slice(0, 10) + s.slice(11))) return s;
      return '';
    },

    parseThongTinCongTyHtml(html, mst) {
      const expected = MstLookupService.normalizeMst(mst);
      if (!expected) return { success: false, mst: '', company: '', address: '', source: '', reason: 'MST không đúng định dạng.' };
      const tables = String(html || '').match(/<table\b[^>]*\bclass\s*=\s*["'][^"']*\bmobile-flex\b[^"']*["'][^>]*>[\s\S]*?<\/table\s*>/gi);
      if (!tables || tables.length !== 1) return { success: false, mst: expected, company: '', address: '', source: '', reason: 'Không đọc được bảng thông tin doanh nghiệp.' };

      let found = '', company = '', address = '', codeCount = 0, nameCount = 0, addrCount = 0;
      const rows = tables[0].match(/<tr\b[^>]*>[\s\S]*?<\/tr\s*>/gi) || [];
      for (const row of rows) {
        const cells = [];
        const cRe = /<td\b[^>]*>([\s\S]*?)<\/td\s*>/gi;
        let cm;
        while ((cm = cRe.exec(row)) !== null) cells.push(stripHtmlPlain(cm[1]));
        if (cells.length !== 2) continue;
        const label = TextTools.stripAccents(cells[0]).toLowerCase();
        if (label === 'ma so thue') {
          codeCount++;
          const m = cells[1].match(/^[0-9]{10}(-[0-9]{3})?(?=\s|$)/);
          if (m) found = MstLookupService.normalizeMst(m[0]);
        } else if (label === 'ten don vi') {
          nameCount++; company = cells[1];
        } else if (label === 'dia chi theo cqt') {
          addrCount++; address = cells[1];
        }
      }
      if (codeCount !== 1 || found !== expected) return { success: false, mst: expected, company: '', address: '', source: '', reason: 'Trang tra cứu không đúng MST yêu cầu.' };
      if (nameCount !== 1 || addrCount !== 1 || !company || !address) return { success: false, mst: expected, company: '', address: '', source: '', reason: 'Thiếu trường tên/địa chỉ theo CQT.' };
      return { success: true, mst: expected, company, address, source: 'Thongtincongty.vn - Địa chỉ theo CQT', reason: '' };
    },

    parseVietQrBusinessJson(jsonInput, mst) {
      const expected = MstLookupService.normalizeMst(mst);
      if (!expected) return { success: false, mst: '', company: '', address: '', source: '', reason: 'MST không đúng định dạng.' };
      const j = typeof jsonInput === 'string' ? JSON.parse(jsonInput) : jsonInput;
      const d = j && j.data ? j.data : null;
      if (!j || String(j.code) !== '00' || !d || !d.name) {
        return { success: false, mst: expected, company: '', address: '', source: '', reason: (j && j.desc) || 'Không tìm thấy MST trên hệ thống VietQR/Cục Thuế.' };
      }
      const found = MstLookupService.normalizeMst(d.id || expected);
      if (found && found !== expected) {
        return { success: false, mst: expected, company: '', address: '', source: '', reason: 'MST trả về không khớp.' };
      }
      return {
        success: true,
        mst: expected,
        company: stripHtmlPlain(d.name),
        address: stripHtmlPlain(d.address || ''),
        source: 'VietQR Business API (Cục Thuế)',
        reason: ''
      };
    },

    async lookup(rawMst, fetchImpl) {
      const mst = MstLookupService.normalizeMst(rawMst);
      if (!mst) return { success: false, mst: '', company: '', address: '', source: '', reason: 'MST cần 10 chữ số hoặc 10 chữ số-3 chữ số chi nhánh.' };
      const fetcher = fetchImpl || (typeof fetch === 'function' ? fetch : null);
      if (!fetcher) return { success: false, mst, company: '', address: '', source: '', reason: 'Không có trình kết nối mạng.' };

      const errors = [];
      // 1. VietQR Business API (CORS Access-Control-Allow-Origin: *, official gdt.gov.vn data)
      try {
        const r = await fetcher('https://api.vietqr.io/v2/business/' + encodeURIComponent(mst));
        if (r.ok) {
          const parsed = MstLookupService.parseVietQrBusinessJson(await r.json(), mst);
          if (parsed.success) return parsed;
          errors.push('VietQR: ' + parsed.reason);
        } else {
          errors.push('VietQR HTTP ' + r.status);
        }
      } catch (e) { errors.push('VietQR: ' + e.message); }

      // 2. Invoy public JSON API (fallback)
      try {
        const r = await fetcher('https://invoy.io.vn/api/v1/public/lookup-mst?mst=' + encodeURIComponent(mst));
        if (r.ok) {
          const j = await r.json();
          const d = (j && j.data) || j;
          if (d && MstLookupService.normalizeMst(d.taxCode) === mst && d.name) {
            return { success: true, mst, company: stripHtmlPlain(d.name), address: stripHtmlPlain(d.address || ''), source: 'Invoy Public API', reason: '' };
          }
        }
      } catch (e) { errors.push('Invoy: ' + e.message); }

      // 3. Esgoo public JSON API (fallback)
      try {
        const r = await fetcher('https://esgoo.net/api-mst/' + encodeURIComponent(mst) + '.htm');
        if (r.ok) {
          const j = await r.json();
          const d = (j && j.data) || j;
          if (j && String(j.error) === '0' && d && MstLookupService.normalizeMst(d.mst) === mst && d.ten) {
            return { success: true, mst, company: stripHtmlPlain(d.ten), address: stripHtmlPlain(d.dc || ''), source: 'Esgoo Public API', reason: '' };
          }
        }
      } catch (e) { errors.push('Esgoo: ' + e.message); }

      // 4. Thongtincongty.vn HTML (works when host WebView permits cross-origin)
      try {
        const r = await fetcher('https://thongtincongty.vn/api/tax-code/request?taxCode=' + encodeURIComponent(mst) + '&returnTo=%2Fma-so-thue');
        if (r.ok) {
          const parsed = MstLookupService.parseThongTinCongTyHtml(await r.text(), mst);
          if (parsed.success) return parsed;
          errors.push('Thongtincongty.vn: ' + parsed.reason);
        }
      } catch (e) { errors.push('Thongtincongty.vn: ' + e.message); }

      return { success: false, mst, company: '', address: '', source: '', reason: errors.join('; ') || 'Không tìm thấy thông tin MST.' };
    }
  };

  // =========================================================================
  // 10. CompareTablesEngine
  // =========================================================================
  const CompareTablesEngine = {
    parseTsv(text) {
      return String(text || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n')
        .filter((line, idx, arr) => idx < arr.length - 1 || line.length > 0)
        .map(line => line.split('\t'));
    },

    normalizeVal(raw, ignoreCase, trimSpaces) {
      let s = raw == null ? '' : String(raw);
      if (trimSpaces) s = s.trim();
      if (ignoreCase) s = s.toUpperCase();
      return s;
    },

    valuesEqual(a, b, ignoreCase, trimSpaces, tolerance) {
      const na = Number(String(a == null ? '' : a).trim());
      const nb = Number(String(b == null ? '' : b).trim());
      if (String(a == null ? '' : a).trim() !== '' && String(b == null ? '' : b).trim() !== '' && Number.isFinite(na) && Number.isFinite(nb)) {
        return Math.abs(na - nb) <= (tolerance || 0);
      }
      return CompareTablesEngine.normalizeVal(a, ignoreCase, trimSpaces) === CompareTablesEngine.normalizeVal(b, ignoreCase, trimSpaces);
    },

    compareByKey(rowsA, rowsB, opts) {
      const keyA = ((opts && opts.keyColA) || 1) - 1;
      const keyB = ((opts && opts.keyColB) || 1) - 1;
      const ignoreCase = opts && opts.ignoreCase !== undefined ? !!opts.ignoreCase : true;
      const trimSpaces = opts && opts.trimSpaces !== undefined ? !!opts.trimSpaces : true;
      const tolerance = (opts && opts.tolerance) || 0;

      if (!Array.isArray(rowsA) || rowsA.length < 2 || !Array.isArray(rowsB) || rowsB.length < 2) {
        throw new Error('Mỗi bảng cần ít nhất 1 dòng tiêu đề và 1 dòng dữ liệu.');
      }

      const hdrA = rowsA[0], hdrB = rowsB[0];
      const mapBCol = new Map();
      for (let c = 0; c < hdrB.length; c++) {
        if (c === keyB) continue;
        const h = String(hdrB[c] || '').trim().toLowerCase();
        if (h && !mapBCol.has(h)) mapBCol.set(h, c);
      }
      const pairs = [];
      for (let c = 0; c < hdrA.length; c++) {
        if (c === keyA) continue;
        const h = String(hdrA[c] || '').trim();
        if (h && mapBCol.has(h.toLowerCase())) pairs.push({ colA: c, colB: mapBCol.get(h.toLowerCase()), header: h });
      }

      const mapA = new Map(), mapB = new Map(), issues = [];
      for (let r = 1; r < rowsA.length; r++) {
        const k = CompareTablesEngine.normalizeVal(rowsA[r][keyA], ignoreCase, trimSpaces);
        if (!k) { issues.push(['Bảng A', r + 1, '(Trống)', 'Mã khóa trống']); continue; }
        if (!mapA.has(k)) mapA.set(k, []);
        mapA.get(k).push(r);
      }
      for (let r = 1; r < rowsB.length; r++) {
        const k = CompareTablesEngine.normalizeVal(rowsB[r][keyB], ignoreCase, trimSpaces);
        if (!k) { issues.push(['Bảng B', r + 1, '(Trống)', 'Mã khóa trống']); continue; }
        if (!mapB.has(k)) mapB.set(k, []);
        mapB.get(k).push(r);
      }
      for (const [k, list] of mapA.entries()) if (list.length > 1) issues.push(['Bảng A', list.map(i => i + 1).join(', '), k, 'Trùng mã (' + list.length + ' dòng)']);
      for (const [k, list] of mapB.entries()) if (list.length > 1) issues.push(['Bảng B', list.map(i => i + 1).join(', '), k, 'Trùng mã (' + list.length + ' dòng)']);

      const onlyA = [], onlyB = [], diffs = [];
      let exactMatch = 0;

      for (const [k, listA] of mapA.entries()) {
        if (listA.length > 1) continue;
        const rA = listA[0];
        const listB = mapB.get(k);
        if (!listB) {
          onlyA.push([rA + 1].concat(rowsA[rA]));
        } else if (listB.length === 1) {
          const rB = listB[0];
          let anyDiff = false;
          for (const p of pairs) {
            const va = rowsA[rA][p.colA] ?? '';
            const vb = rowsB[rB][p.colB] ?? '';
            if (!CompareTablesEngine.valuesEqual(va, vb, ignoreCase, trimSpaces, tolerance)) {
              anyDiff = true;
              diffs.push([k, p.header, va, vb, rA + 1, rB + 1]);
            }
          }
          if (!anyDiff) exactMatch++;
        }
      }
      for (const [k, listB] of mapB.entries()) {
        if (listB.length > 1 || mapA.has(k)) continue;
        const rB = listB[0];
        onlyB.push([rB + 1].concat(rowsB[rB]));
      }

      return { exactMatch, pairs, diffs, onlyA, onlyB, issues, headersA: hdrA, headersB: hdrB };
    }
  };

  // =========================================================================
  // 11. UpdateService (GitHub raw latest.json + Releases API fallback)
  // =========================================================================
  const UpdateService = {
    MANIFEST_URL: 'https://raw.githubusercontent.com/phuonglam505/TienichWordvaExcell/main/latest.json',
    FALLBACK_API_URL: 'https://api.github.com/repos/phuonglam505/TienichWordvaExcell/releases/tags/addin',
    RELEASE_DOWNLOAD_BASE: 'https://github.com/phuonglam505/TienichWordvaExcell/releases/download/addin/',
    CHECK_INTERVAL_MS: 24 * 60 * 60 * 1000,

    parseVersionParts(value) {
      const p = String(value == null ? '' : value).trim().replace(/^[vV]/, '').split('.');
      if (p.length < 2 || p.length > 4) throw new Error('Định dạng phiên bản không hợp lệ: ' + value);
      const r = [0, 0, 0, 0];
      if (p[0].length === 6 && TextTools.isDigitsOnly(p[0])) {
        r[0] = Number(p[0].slice(0, 4));
        r[1] = Number(p[0].slice(4, 6));
        r[2] = Number(p[1]);
        if (p.length > 2) r[3] = Number(p[2]);
      } else {
        for (let i = 0; i < p.length; i++) r[i] = Number(p[i]);
      }
      if (r.some(x => !Number.isFinite(x))) throw new Error('Định dạng phiên bản không hợp lệ: ' + value);
      return r;
    },

    compareVersions(left, right) {
      const a = UpdateService.parseVersionParts(left);
      const b = UpdateService.parseVersionParts(right);
      for (let i = 0; i < 4; i++) {
        if (a[i] > b[i]) return 1;
        if (a[i] < b[i]) return -1;
      }
      return 0;
    },

    formatDisplayVersion(raw) {
      const s = String(raw == null ? '' : raw).trim().replace(/^[vV]/, '');
      if (!s) return AppInfo.displayVersion;
      const p = s.split('.');
      if (p.length >= 2 && p[0].length === 6 && TextTools.isDigitsOnly(p[0])) {
        return p[0].slice(0, 4) + '.' + p[0].slice(4, 6) + '.' + p[1];
      }
      return s;
    },

    isNewerAvailable(latest, current) {
      try {
        return UpdateService.compareVersions(latest, current || AppInfo.version) > 0;
      } catch (_) {
        return false;
      }
    },

    parseManifest(jsonInput, hostKind) {
      const data = typeof jsonInput === 'string' ? JSON.parse(jsonInput) : jsonInput;
      if (!data || typeof data !== 'object') throw new Error('Tệp latest.json không hợp lệ.');
      const kind = String(hostKind || 'wps').toLowerCase();
      const isOo = kind === 'onlyoffice';

      const latestVersion = String(
        (isOo ? data.onlyofficeVersion : data.wpsVersion) || data.excelVersion || ''
      ).trim();
      const installer = String(
        (isOo ? data.onlyofficeInstaller : data.wpsInstaller) ||
        (isOo ? ('CaiDat-TienIchExcel-OnlyOffice-' + latestVersion + '-Setup.exe') : ('CaiDat-TienIchExcel-WPS-' + latestVersion + '-Setup.exe'))
      ).trim();
      const sha256 = String((isOo ? data.onlyofficeSha256 : data.wpsSha256) || '').trim().toLowerCase();
      const notes = String((isOo ? data.onlyofficeNotes : data.wpsNotes) || data.excelNotes || '').trim();

      if (!latestVersion) throw new Error('Thiếu thông tin phiên bản mới trong latest.json.');
      const downloadUrl = /^https?:\/\//i.test(installer)
        ? installer
        : UpdateService.RELEASE_DOWNLOAD_BASE + encodeURIComponent(installer);

      return {
        currentVersion: AppInfo.version,
        latestVersion,
        displayCurrent: AppInfo.displayVersion,
        displayLatest: UpdateService.formatDisplayVersion(latestVersion),
        hasUpdate: UpdateService.isNewerAvailable(latestVersion, AppInfo.version),
        installer,
        downloadUrl,
        sha256,
        notes,
        publishedAt: String(data.publishedAt || ''),
        checkedAt: Date.now()
      };
    },

    parseGitHubReleaseFallback(releaseInput, hostKind) {
      const rel = typeof releaseInput === 'string' ? JSON.parse(releaseInput) : releaseInput;
      const assets = rel && Array.isArray(rel.assets) ? rel.assets : [];
      const isOo = String(hostKind || 'wps').toLowerCase() === 'onlyoffice';
      const re = isOo
        ? /^CaiDat-TienIchExcel-OnlyOffice-([0-9.]+)-Setup\.exe$/i
        : /^CaiDat-TienIchExcel-WPS-([0-9.]+)-Setup\.exe$/i;

      let best = null;
      for (const a of assets) {
        const m = re.exec(String(a.name || ''));
        if (!m) continue;
        if (!best || UpdateService.compareVersions(m[1], best.ver) > 0) {
          best = { ver: m[1], name: a.name, url: a.browser_download_url || (UpdateService.RELEASE_DOWNLOAD_BASE + a.name) };
        }
      }
      if (!best) throw new Error('Không tìm thấy bộ cài phù hợp trên GitHub Releases.');
      return {
        currentVersion: AppInfo.version,
        latestVersion: best.ver,
        displayCurrent: AppInfo.displayVersion,
        displayLatest: UpdateService.formatDisplayVersion(best.ver),
        hasUpdate: UpdateService.isNewerAvailable(best.ver, AppInfo.version),
        installer: best.name,
        downloadUrl: best.url,
        sha256: '',
        notes: String(rel.name || '').trim(),
        publishedAt: String(rel.published_at || ''),
        checkedAt: Date.now()
      };
    },

    async checkForUpdates(hostKind, fetchImpl) {
      const fetcher = fetchImpl || (typeof fetch === 'function' ? fetch : null);
      if (!fetcher) throw new Error('Không có trình kết nối mạng để kiểm tra cập nhật.');
      const errs = [];
      try {
        const r1 = await fetcher(UpdateService.MANIFEST_URL + '?t=' + Date.now());
        if (r1.ok) return UpdateService.parseManifest(await r1.json(), hostKind);
        errs.push('Manifest HTTP ' + r1.status);
      } catch (e) {
        errs.push('Manifest: ' + (e && e.message ? e.message : String(e)));
      }
      try {
        const r2 = await fetcher(UpdateService.FALLBACK_API_URL);
        if (r2.ok) return UpdateService.parseGitHubReleaseFallback(await r2.json(), hostKind);
        errs.push('GitHub API HTTP ' + r2.status);
      } catch (e) {
        errs.push('GitHub API: ' + (e && e.message ? e.message : String(e)));
      }
      throw new Error('Không kiểm tra được bản cập nhật (' + errs[0] + ').');
    }
  };

  return {
    AppInfo,
    TextTools,
    NumberReader,
    UniKeyConverter,
    CccdParser,
    AddressConverter,
    CodeService,
    TranslationService,
    CurrencyService,
    MstLookupService,
    CompareTablesEngine,
    UpdateService
  };
});
