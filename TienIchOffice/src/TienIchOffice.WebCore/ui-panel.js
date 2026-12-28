// Shared interactive panel controller for ONLYOFFICE Spreadsheets & WPS Spreadsheets
(function (root) {
  'use strict';

  const STORAGE_KEY = 'tienich_excel_web_prefs_v202701';

  const FORMULA_DOCS = [
    {
      group: 'Đổi số thành chữ',
      name: 'DOCSO',
      syntax: '=DOCSO(so, [donVi])',
      desc: 'Đọc số nguyên thành chữ tiếng Việt (phạm vi ±999.999.999.999.999).',
      params: 'so: ô chứa số nguyên. donVi (tùy chọn): "dong" (mặc định), "number" (chỉ đọc số), "usd" hoặc hậu tố tự nhập (VD: " cái.").',
      example: '=DOCSO(A2)',
      result: 'A2 = 1250000 → "Một triệu hai trăm năm mươi nghìn đồng."',
      offline: true
    },
    {
      group: 'Đổi số thành chữ',
      name: 'DOCSOEN',
      syntax: '=DOCSOEN(so, [donVi])',
      desc: 'Đọc số nguyên thành chữ tiếng Anh chuẩn kế toán.',
      params: 'so: ô chứa số nguyên. donVi (tùy chọn): "dong" (mặc định), "number", "usd" hoặc hậu tố riêng.',
      example: '=DOCSOEN(A2, "usd")',
      result: 'A2 = 1250 → "One thousand two hundred fifty US dollars."',
      offline: true
    },
    {
      group: 'Địa chỉ hành chính cũ → mới',
      name: 'DIACHIMOI',
      syntax: '=DIACHIMOI(diaChi)',
      desc: 'Chuyển địa chỉ hành chính cũ (hoặc mã xã 5 chữ số) sang địa chỉ mới theo danh mục sáp nhập 2024–2025 (11.963 dòng ngoại tuyến). Chỉ trả về khi khớp sáp nhập toàn bộ.',
      params: 'diaChi: ô chứa địa chỉ cũ đầy đủ hoặc mã xã/phường 5 số (VD: "00004").',
      example: '=DIACHIMOI(A2)',
      result: 'Phường Trúc Bạch, Quận Ba Đình, Hà Nội → "Phường Ba Đình, Thành phố Hà Nội"',
      offline: true
    },
    {
      group: 'Địa chỉ hành chính cũ → mới',
      name: 'DIACHIMOITRANGTHAI',
      syntax: '=DIACHIMOITRANGTHAI(diaChi)',
      desc: 'Trả về trạng thái đối chiếu địa chỉ (sáp nhập toàn bộ, bị chia tách một phần, trùng tên hoặc chưa khớp).',
      params: 'diaChi: ô chứa địa chỉ cũ cần kiểm tra.',
      example: '=DIACHIMOITRANGTHAI(A2)',
      result: '"Đã đối chiếu: sáp nhập toàn bộ" hoặc "Cần kiểm tra: bị chia hoặc sáp nhập một phần"',
      offline: true
    },
    {
      group: 'Địa chỉ hành chính cũ → mới',
      name: 'DIACHIMOIGOIY',
      syntax: '=DIACHIMOIGOIY(diaChi)',
      desc: 'Liệt kê các đơn vị hành chính mới có thể tương ứng khi địa chỉ cũ bị tách hoặc sáp nhập một phần.',
      params: 'diaChi: ô chứa địa chỉ cũ.',
      example: '=DIACHIMOIGOIY(A2)',
      result: 'Danh sách các phường/xã mới gợi ý (phân tách theo dòng).',
      offline: true
    },
    {
      group: 'Phân tích CCCD 12 chữ số',
      name: 'KIEMTRACCCD',
      syntax: '=KIEMTRACCCD(cccd)',
      desc: 'Kiểm tra tính hợp lệ cấu trúc số CCCD 12 chữ số (độ dài, mã tỉnh/TP, mã giới tính/thế kỷ).',
      params: 'cccd: ô chứa chuỗi CCCD 12 số.',
      example: '=KIEMTRACCCD(A2)',
      result: 'TRUE nếu hợp lệ, FALSE nếu sai cấu trúc.',
      offline: true
    },
    {
      group: 'Phân tích CCCD 12 chữ số',
      name: 'CCCD_GIOITINH',
      syntax: '=CCCD_GIOITINH(cccd)',
      desc: 'Trích xuất giới tính ("Nam" hoặc "Nữ") từ chữ số thứ 4 của CCCD 12 số.',
      params: 'cccd: ô chứa chuỗi CCCD 12 số.',
      example: '=CCCD_GIOITINH(A2)',
      result: '001095001234 → "Nam"',
      offline: true
    },
    {
      group: 'Phân tích CCCD 12 chữ số',
      name: 'CCCD_NAMSINH',
      syntax: '=CCCD_NAMSINH(cccd)',
      desc: 'Trích xuất năm sinh 4 chữ số (hỗ trợ thế kỷ 20, 21, 22, 23) từ CCCD 12 số.',
      params: 'cccd: ô chứa chuỗi CCCD 12 số.',
      example: '=CCCD_NAMSINH(A2)',
      result: '001095001234 → 1995',
      offline: true
    },
    {
      group: 'Phân tích CCCD 12 chữ số',
      name: 'CCCD_TINHTHANH',
      syntax: '=CCCD_TINHTHANH(cccd, [layTenCu])',
      desc: 'Trả về tên tỉnh/thành phố nơi đăng ký khai sinh theo 3 chữ số đầu của CCCD.',
      params: 'cccd: chuỗi CCCD 12 số. layTenCu (tùy chọn): TRUE để lấy tên cũ (VD: Hà Tây, Thừa Thiên Huế).',
      example: '=CCCD_TINHTHANH(A2)',
      result: '001095001234 → "Hà Nội"',
      offline: true
    },
    {
      group: 'Xử lý văn bản & Họ tên',
      name: 'BODAU',
      syntax: '=BODAU(vanBan)',
      desc: 'Xóa toàn bộ dấu tiếng Việt (kể cả Đ/đ → D/d) giữ nguyên chữ hoa/thường.',
      params: 'vanBan: ô chứa chuỗi tiếng Việt.',
      example: '=BODAU(A2)',
      result: '"Hồ Phương Lâm" → "Ho Phuong Lam"',
      offline: true
    },
    {
      group: 'Xử lý văn bản & Họ tên',
      name: 'LAMSACHTEXT',
      syntax: '=LAMSACHTEXT(vanBan)',
      desc: 'Xóa khoảng trắng thừa, tab, ký tự xuống dòng và ký tự ẩn (NBSP, ZWSP, BOM).',
      params: 'vanBan: ô văn bản cần chuẩn hóa.',
      example: '=LAMSACHTEXT(A2)',
      result: '"  Xin   chào  " → "Xin chào"',
      offline: true
    },
    {
      group: 'Xử lý văn bản & Họ tên',
      name: 'TACHHODEM',
      syntax: '=TACHHODEM(hoTen)',
      desc: 'Tách phần Họ và tên đệm từ chuỗi họ tên đầy đủ.',
      params: 'hoTen: ô chứa họ tên.',
      example: '=TACHHODEM(A2)',
      result: '"Hồ Phương Lâm" → "Hồ Phương"',
      offline: true
    },
    {
      group: 'Xử lý văn bản & Họ tên',
      name: 'TACHTEN',
      syntax: '=TACHTEN(hoTen)',
      desc: 'Tách phần Tên từ chuỗi họ tên đầy đủ.',
      params: 'hoTen: ô chứa họ tên.',
      example: '=TACHTEN(A2)',
      result: '"Hồ Phương Lâm" → "Lâm"',
      offline: true
    },
    {
      group: 'Trực tuyến (Excel / WPS cài kèm XLL)',
      name: 'DICH',
      syntax: '=DICH(vanBan, [tu], [sang])',
      desc: 'Dịch văn bản trực tiếp trong ô bảng tính qua MyMemory / Google web (cần cài bản Excel XLL).',
      params: 'vanBan: nội dung cần dịch. tu: mã ngôn ngữ nguồn (VD: "vi"). sang: ngôn ngữ đích (VD: "en").',
      example: '=DICH(A2, "vi", "en")',
      result: '"Xin chào Việt Nam" → "Hello Vietnam"',
      offline: false
    },
    {
      group: 'Trực tuyến (Excel / WPS cài kèm XLL)',
      name: 'DICHTRANGTHAI',
      syntax: '=DICHTRANGTHAI(vanBan, [tu], [sang])',
      desc: 'Xem trạng thái hoặc lý do lỗi của hàm =DICH(...) (cần cài bản Excel XLL).',
      params: 'vanBan: ô văn bản cần kiểm tra. tu, sang: tùy chọn cặp ngôn ngữ.',
      example: '=DICHTRANGTHAI(A2, "vi", "en")',
      result: '"OK" hoặc thông báo lỗi chi tiết nếu dịch chưa thành công.',
      offline: false
    }
  ];

  const TAB_GUIDES = {
    numbers: {
      title: 'Hướng dẫn & Công thức Đọc số',
      steps: [
        'Chọn 1 ô hoặc cột chứa số nguyên (VD: <code>12345678</code>), chọn đơn vị rồi bấm <b>Đọc số Tiếng Việt</b> hoặc <b>Đọc số Tiếng Anh</b>.',
        'Kết quả tự động ghi sang cột kế bên phải (giữ nguyên số nguồn); bấm <b>Hoàn tác</b> nếu muốn khôi phục.',
        'Muốn tự động cập nhật khi số thay đổi, hãy gõ trực tiếp công thức bên dưới:'
      ],
      formulas: ['DOCSO', 'DOCSOEN']
    },
    text: {
      title: 'Hướng dẫn & Công thức Văn bản',
      steps: [
        'Quét chọn vùng ô văn bản rồi bấm nút chuyển kiểu chữ (<b>CHỮ HOA</b>, <b>chữ thường</b>, <b>Hoa đầu câu</b>, <b>Hoa Đầu Từ</b>, <b>Bỏ dấu TV</b>, <b>Làm sạch</b>).',
        'Với <b>Tách Họ đệm &amp; Tên</b>, chọn cột họ tên nguồn — kết quả tách sang 2 cột bên phải.',
        'Có thể dùng trực tiếp 4 công thức ngoại tuyến dưới đây:'
      ],
      formulas: ['BODAU', 'LAMSACHTEXT', 'TACHHODEM', 'TACHTEN']
    },
    unikey: {
      title: 'Hướng dẫn sử dụng Đổi bảng mã',
      steps: [
        '<b>Bước 1:</b> Quét chọn vùng ô văn bản đang bị lỗi font (<code>.VnTime</code> / <code>.VnArial</code> → chọn <b>TCVN3</b>; <code>VNI-Times</code> → chọn <b>VNI Windows</b>).',
        '<b>Bước 2:</b> Nếu ô đang dùng phông chữ HOA đặc thù (<code>.VnTimeH</code>, <code>.VnArialH</code>), đánh dấu <b>Phông chữ HOA</b>.',
        '<b>Bước 3:</b> Bấm <b>Chuyển vùng chọn sang Unicode</b>, sau đó đổi font ô sang <code>Times New Roman</code>, <code>Calibri</code> hoặc <code>Arial</code>.',
        '<i>Lưu ý:</i> Đổi bảng mã thao tác trực tiếp trên vùng chọn (không cần dùng công thức) và hỗ trợ hoàn tác 20 bước.'
      ],
      formulas: []
    },
    vietqr: {
      title: 'Hướng dẫn tạo & chèn VietQR',
      steps: [
        '<b>Bước 1:</b> Chọn ô muốn chèn hình mã VietQR trên bảng tính.',
        '<b>Bước 2:</b> Gõ tên hoặc mã BIN ngân hàng để lọc nhanh, nhập <b>Số tài khoản</b> và bấm <b>Lưu TK mặc định</b> cho các lần sau.',
        '<b>Bước 3:</b> Nhập số tiền VND &amp; nội dung (để trống số tiền nếu muốn người quét tự nhập), bấm <b>Xem trước QR</b> rồi bấm <b>Chèn vào bảng tính</b>.',
        '<i>Mẹo:</i> Nội dung tiếng Việt có dấu sẽ tự động bỏ dấu chuẩn thanh toán Napas247.'
      ],
      formulas: []
    },
    barcode: {
      title: 'Hướng dẫn tạo Mã vạch & QR nhanh',
      steps: [
        '<b>Cách nhanh nhất (1 chạm):</b> Chọn 1 ô (VD <code>F8</code>) hoặc cả cột dữ liệu → bấm <b>Mã vạch / QR</b> trên thanh Ribbon → chọn loại mã → tự chèn sang ô kế bên phải (<code>G8</code>, <code>G9</code>...).',
        '<b>QR tiếng Việt:</b> Hỗ trợ đầy đủ tiếng Việt có dấu (UTF-8), liên kết URL, văn bản dài.',
        '<b>Code 128:</b> Nhận ký tự ASCII không dấu, số, mã hàng hóa. <b>Code 39:</b> Nhận <code>A-Z</code>, <code>0-9</code>, <code>- . $ / + %</code>.',
        '<b>EAN-13:</b> Cần đúng 12 hoặc 13 chữ số hợp lệ (tự kiểm tra chữ số cuối).'
      ],
      formulas: []
    },
    mst: {
      title: 'Hướng dẫn tra cứu Mã số thuế',
      steps: [
        '<b>Tra nhanh 1 chạm từ Ribbon:</b> Chọn 1 ô hoặc cột chứa MST (10 hoặc 13 chữ số, tối đa 50 mã/lần) → bấm <b>Tra cứu MST</b> trên thanh Ribbon → tự động điền <b>Tên công ty</b> và <b>Địa chỉ</b> vào 2 ô kế bên phải.',
        '<b>Tra lẻ tại bảng này:</b> Nhập MST (có dấu <code>-</code> vẫn hợp lệ) rồi bấm <b>Tra nhanh</b>.',
        '<i>Mẹo:</i> Định dạng cột MST dạng Text (hoặc thêm dấu <code>\'</code> phía trước, VD <code>\'0100109106</code>) để không mất số <code>0</code> ở đầu.'
      ],
      formulas: []
    },
    address: {
      title: 'Hướng dẫn & Công thức Đổi địa chỉ',
      steps: [
        'Hỗ trợ cả địa chỉ cũ đầy đủ (<code>Phường/Xã, Quận/Huyện, Tỉnh/TP</code>) lẫn <b>mã xã 5 chữ số</b> (VD: <code>00004</code>).',
        'Chỉ tự điền địa chỉ mới khi khớp <b>sáp nhập toàn bộ</b>; trường hợp bị chia tách một phần sẽ giữ trống và liệt kê gợi ý để tránh sai sót.',
        'Dùng 3 công thức ngoại tuyến (11.963 dòng dữ liệu 2024–2025):'
      ],
      formulas: ['DIACHIMOI', 'DIACHIMOITRANGTHAI', 'DIACHIMOIGOIY']
    },
    cccd: {
      title: 'Hướng dẫn & Công thức Phân tích CCCD',
      steps: [
        'Định dạng cột CCCD dạng Text đúng <b>12 chữ số</b> để giữ nguyên số <code>0</code> đầu (VD: <code>\'001095001234</code>).',
        'Chọn cột CCCD rồi bấm <b>Phân tích cột CCCD đang chọn</b> để ghi Giới tính, Năm sinh, Tỉnh/TP sang 3 cột bên phải.',
        'Hoặc gõ trực tiếp 4 công thức ngoại tuyến dưới đây:'
      ],
      formulas: ['KIEMTRACCCD', 'CCCD_GIOITINH', 'CCCD_NAMSINH', 'CCCD_TINHTHANH']
    },
    compare: {
      title: 'Hướng dẫn Đối chiếu hai bảng dữ liệu',
      steps: [
        '<b>Bước 1:</b> Quét chọn toàn bộ vùng <b>Bảng A</b> (dòng đầu là tiêu đề cột) → bấm <b>Nạp vùng chọn vào Bảng A</b>.',
        '<b>Bước 2:</b> Quét chọn toàn bộ vùng <b>Bảng B</b> (dòng đầu là tiêu đề) → bấm <b>Nạp vùng chọn vào Bảng B</b>.',
        '<b>Bước 3:</b> Nhập số thứ tự <b>Cột khóa A / B</b> (VD: <code>1</code> nếu cột đầu là Mã SP, Số HĐ, CCCD) → bấm <b>Đối chiếu &amp; xuất kết quả</b>.',
        'Kết quả tự xuất ra sheet <code>DoiChieu</code> phân loại rõ: <i>Khác thông tin</i>, <i>Chỉ có ở A</i>, <i>Chỉ có ở B</i>, <i>Lỗi / Trùng mã</i>.'
      ],
      formulas: []
    },
    translate: {
      title: 'Hướng dẫn & Công thức Dịch ngôn ngữ',
      steps: [
        'Chọn ngôn ngữ nguồn/đích và dịch vụ (<b>Tự động</b> ưu tiên MyMemory, tự chuyển Google web nếu hết hạn mức), sau đó bấm <b>Lưu cài đặt</b>.',
        'Chọn cột ô chứa văn bản cần dịch rồi bấm <b>Dịch cột ô đang chọn</b> — bản dịch ghi sang cột kế bên phải (giữ nguyên cột gốc).',
        'Hoặc dùng công thức dịch trực tiếp trong ô (khi cài bản Excel XLL):'
      ],
      formulas: ['DICH', 'DICHTRANGTHAI']
    }
  };

  function buildTabGuideHtml(tabId) {
    const g = TAB_GUIDES[tabId];
    if (!g) return '';
    const stepsHtml = g.steps.map(s => `<li>${s}</li>`).join('');
    const fItems = (g.formulas || [])
      .map(name => FORMULA_DOCS.find(f => f.name === name))
      .filter(Boolean);
    const formulasHtml = fItems.length
      ? `<div class="guide-formulas">${fItems.map(f => `
          <div class="guide-formula-row">
            <div class="formula-head">
              <span class="formula-syntax">${f.syntax}</span>
              <span class="badge ${f.offline ? '' : 'badge-online'}">${f.offline ? 'Ngoại tuyến' : 'Trực tuyến'}</span>
            </div>
            <div class="hint" style="color:var(--text)">${f.desc}</div>
            <div class="formula-ex"><b>Ví dụ:</b> <code>${f.example}</code> → ${f.result}</div>
            <div class="formula-actions">
              <button class="btn btn-sm" data-guide-copy="${f.name}">Sao chép</button>
              <button class="btn btn-sm btn-primary" data-guide-insert="${f.name}">Chèn vào ô</button>
            </div>
          </div>`).join('')}</div>`
      : '';
    return `
      <div class="guide-card">
        <h3><span>${g.title}</span></h3>
        <ul class="guide-steps">${stepsHtml}</ul>
        ${formulasHtml}
      </div>`;
  }

  function loadPrefs() {
    const def = {
      unit: 'dong', bankBin: '970422', bankAccount: '', bankAccountName: '',
      trSource: 'vi', trTarget: 'en', trProvider: 'auto', trEmail: ''
    };
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) return Object.assign(def, JSON.parse(raw));
    } catch (_) {}
    return def;
  }

  function savePrefs(p) {
    try { localStorage.setItem(STORAGE_KEY, JSON.stringify(p)); } catch (_) {}
  }

  function renderPanelHtml(hostLabel) {
    const isWps = !!(hostLabel && hostLabel.indexOf('WPS') >= 0);
    const headerTitle = isWps ? 'Tiện ích Việt Nam' : 'Tiện ích Excel Việt Nam';
    return `
<header class="app-header">
  <div>
    <h1>${headerTitle}</h1>
    <small>${hostLabel} • Phiên bản ${TienIchCore.AppInfo.displayVersion}</small>
  </div>
  <span class="badge">v${TienIchCore.AppInfo.version}</span>
</header>
<nav class="tab-bar" id="tabBar">
  <button class="tab-btn active" data-tab="numbers">Đọc số</button>
  <button class="tab-btn" data-tab="text">Văn bản</button>
  <button class="tab-btn" data-tab="unikey">Đổi bảng mã</button>
  <button class="tab-btn" data-tab="vietqr">VietQR</button>
  <button class="tab-btn" data-tab="barcode">Mã vạch / QR</button>
  <button class="tab-btn" data-tab="mst">Tra MST</button>
  <button class="tab-btn" data-tab="address">Địa chỉ</button>
  <button class="tab-btn" data-tab="cccd">CCCD</button>
  <button class="tab-btn" data-tab="rates">Tỷ giá</button>
  <button class="tab-btn" data-tab="compare">Đối chiếu</button>
  <button class="tab-btn" data-tab="translate">Dịch</button>
  <button class="tab-btn" data-tab="formulas">Công thức</button>
  <button class="tab-btn" data-tab="about">Giới thiệu</button>
</nav>
<main class="main">
  <!-- 1. ĐỌC SỐ THÀNH CHỮ -->
  <section class="pane active" id="pane-numbers">
    <div class="card">
      <h2>Đổi số thành chữ (ô chọn → cột bên phải)</h2>
      <label for="selUnit">Đơn vị đọc số:</label>
      <select id="selUnit">
        <option value="dong">Đồng (VNĐ)</option>
        <option value="number">Chỉ đọc số</option>
        <option value="usd">Đô la Mỹ (USD)</option>
      </select>
      <div class="btn-grid">
        <button class="btn btn-primary" id="btnNumVi">Đọc số Tiếng Việt</button>
        <button class="btn btn-primary" id="btnNumEn">Đọc số Tiếng Anh</button>
      </div>
      <div style="margin-top:8px">
        <button class="btn" id="btnUndoNum" style="width:100%">Hoàn tác thao tác gần nhất</button>
      </div>
      <p class="hint">Phạm vi hỗ trợ ±999.999.999.999.999. Xem thêm mục <b>Công thức</b> để dùng <code>=DOCSO(A2)</code>, <code>=DOCSOEN(A2)</code>.</p>
    </div>
  </section>

  <!-- 2. XỬ LÝ VĂN BẢN -->
  <section class="pane" id="pane-text">
    <div class="card">
      <h2>Xử lý văn bản trên vùng chọn</h2>
      <div class="btn-grid">
        <button class="btn" data-tx="upper">CHỮ HOA</button>
        <button class="btn" data-tx="lower">chữ thường</button>
        <button class="btn" data-tx="sentence">Hoa đầu câu</button>
        <button class="btn" data-tx="title">Hoa Đầu Từ</button>
        <button class="btn" data-tx="strip">Bỏ dấu TV</button>
        <button class="btn" data-tx="clean">Làm sạch</button>
      </div>
      <div class="btn-grid" style="margin-top:8px">
        <button class="btn btn-primary" id="btnSplitName">Tách Họ đệm &amp; Tên</button>
        <button class="btn" id="btnUndoHost">Hoàn tác thao tác</button>
      </div>
      <p class="hint">Tách Họ đệm và Tên ghi sang 2 cột ngay bên phải (giữ nguyên cột họ tên gốc).</p>
    </div>
  </section>

  <!-- 3. ĐỔI BẢNG MÃ -->
  <section class="pane" id="pane-unikey">
    <div class="card">
      <h2>Đổi bảng mã (TCVN3 / VNI → Unicode)</h2>
      <label for="selUniSrc">Bảng mã nguồn bị lỗi font:</label>
      <select id="selUniSrc">
        <option value="tcvn">TCVN3 (.VnTime / .VnArial)</option>
        <option value="vni">VNI Windows (VNI-Times)</option>
      </select>
      <label style="display:flex;align-items:center;gap:6px;font-weight:500;margin-top:10px">
        <input type="checkbox" id="chkUniUpper" /> Phông chữ HOA (.VnTimeH / .VnArialH)
      </label>
      <div style="margin-top:10px">
        <button class="btn btn-primary" id="btnUniConvert" style="width:100%">Chuyển vùng chọn sang Unicode</button>
      </div>
      <p class="hint">Sử dụng bảng chuyển mã chuẩn UniKey (GPL-2.0), hỗ trợ hoàn tác nếu cần khôi phục dữ liệu gốc.</p>
    </div>
  </section>

  <!-- 4. VIETQR (RIÊNG BIỆT) -->
  <section class="pane" id="pane-vietqr">
    <div class="card">
      <h2>Thanh toán VietQR (xem trước trực tiếp)</h2>
      <label for="txtBankSearch">Tìm nhanh ngân hàng (tên hoặc mã BIN):</label>
      <input type="text" id="txtBankSearch" placeholder="VD: MB, Vietcombank, TPBank, 970422..." />
      <label for="selBank">Ngân hàng thụ hưởng:</label>
      <select id="selBank"></select>
      <div class="row">
        <div>
          <label for="txtAcc">Số tài khoản:</label>
          <input type="text" id="txtAcc" placeholder="0123456789" />
        </div>
        <div>
          <label for="txtAccName">Tên chủ TK (tùy chọn):</label>
          <input type="text" id="txtAccName" placeholder="NGUYEN VAN AN" />
        </div>
      </div>
      <div class="row">
        <div>
          <label for="txtAmt">Số tiền VND (tùy chọn):</label>
          <input type="text" id="txtAmt" placeholder="50.000" />
        </div>
        <div>
          <label for="txtMemo">Nội dung (tự bỏ dấu):</label>
          <input type="text" id="txtMemo" maxlength="50" placeholder="Thanh toan hoa don" />
        </div>
      </div>
      <div class="hint" id="lblAmtHint">Để trống số tiền nếu muốn người chuyển tự nhập.</div>
      <div class="row" style="margin-top:8px">
        <button class="btn" id="btnSaveBank">Lưu TK mặc định</button>
        <button class="btn" id="btnPreviewQr">Xem trước QR</button>
        <button class="btn btn-primary" id="btnInsertQr">Chèn vào bảng tính</button>
      </div>
      <div class="preview-box" id="qrPreviewBox">
        <span class="hint">Bấm <b>Xem trước QR</b> để hiển thị mã VietQR sắc nét ngay tại đây.</span>
      </div>
    </div>
  </section>

  <!-- 5. MÃ VẠCH & QR (RIÊNG BIỆT) -->
  <section class="pane" id="pane-barcode">
    <div class="card">
      <h2>Mã vạch &amp; QR tiếng Việt</h2>
      <label for="selCodeKind">Loại mã cần tạo:</label>
      <div class="row">
        <select id="selCodeKind">
          <option value="qr">QR tiếng Việt (UTF-8)</option>
          <option value="code128">Code 128 (ASCII)</option>
          <option value="code39">Code 39 (A-Z, 0-9)</option>
          <option value="ean13">EAN-13 (12–13 số)</option>
        </select>
        <button class="btn btn-sm" id="btnLoadCodeSel" style="flex:0 0 auto">Lấy từ ô chọn</button>
      </div>
      <label for="txtCodeData">Nội dung mã:</label>
      <input type="text" id="txtCodeData" placeholder="Nhập nội dung tạo mã..." />
      <label style="display:flex;align-items:center;gap:6px;font-weight:500;margin-top:8px">
        <input type="checkbox" id="chkBarcodeNextCell" checked /> Chèn vào ô kế bên phải (không đè lên ô dữ liệu)
      </label>
      <div class="row" style="margin-top:8px">
        <button class="btn" id="btnPreviewBarcode">Xem trước</button>
        <button class="btn btn-primary" id="btnInsertBarcode">Chèn mã</button>
      </div>
      <div style="margin-top:6px">
        <button class="btn" id="btnInsertBarcodeBatch" style="width:100%">Tạo mã cho cột ô đang chọn → chèn sang ô phải</button>
      </div>
      <div class="preview-box" id="barcodePreviewBox" style="min-height:130px">
        <span class="hint">Khung xem trước mã vạch / QR.</span>
      </div>
    </div>
  </section>

  <!-- 6. TRA CỨU MÃ SỐ THUẾ (RIÊNG BIỆT) -->
  <section class="pane" id="pane-mst">
    <div class="card">
      <h2>Tra cứu Mã số thuế doanh nghiệp (MST)</h2>
      <label for="txtMstSingle">Tra nhanh 1 mã số thuế (10 hoặc 13 chữ số):</label>
      <div class="row">
        <input type="text" id="txtMstSingle" placeholder="VD: 0100109106" />
        <button class="btn btn-primary btn-sm" id="btnMstSingle" style="flex:0 0 auto">Tra nhanh</button>
      </div>
      <div id="mstSingleOut" class="hint" style="margin-top:8px"></div>
      <hr style="border:none;border-top:1px solid var(--border);margin:12px 0" />
      <p class="hint">Tra hàng loạt (tối đa 50 mã/lần): chọn cột chứa MST rồi bấm nút bên dưới, kết quả <b>Tên công ty</b> và <b>Địa chỉ</b> sẽ ghi sang 2 cột phải.</p>
      <div style="margin-top:8px">
        <button class="btn btn-primary" id="btnMstBatch" style="width:100%">Tra cột MST đang chọn</button>
      </div>
    </div>
  </section>

  <!-- 7. ĐỔI ĐỊA CHỈ CŨ -> MỚI (RIÊNG BIỆT) -->
  <section class="pane" id="pane-address">
    <div class="card">
      <h2>Đổi địa chỉ hành chính cũ → mới (ngoại tuyến)</h2>
      <p class="hint">Dữ liệu Cục Thống kê (2024–2025), NQ1191 &amp; tinhthanhpho.com (11.963 dòng). Chỉ tự đổi khi khớp sáp nhập toàn bộ; trường hợp tách/một phần sẽ liệt kê gợi ý để kiểm tra.</p>
      <div class="btn-grid" style="margin-top:8px">
        <button class="btn btn-primary" id="btnAddrSelection">Chuyển cột ô đang chọn</button>
        <button class="btn" id="btnAddrReport">Xuất báo cáo chi tiết</button>
      </div>
      <label for="txtAddrSingle">Tra thử nhanh 1 địa chỉ hoặc mã xã 5 chữ số:</label>
      <div class="row">
        <input type="text" id="txtAddrSingle" placeholder="Phường Trúc Bạch, Quận Ba Đình, Hà Nội" />
        <button class="btn btn-sm" id="btnAddrTest" style="flex:0 0 auto">Tra cứu</button>
      </div>
      <div id="addrSingleOut" class="hint" style="margin-top:8px"></div>
    </div>
  </section>

  <!-- 8. PHÂN TÍCH CCCD 12 SỐ (RIÊNG BIỆT) -->
  <section class="pane" id="pane-cccd">
    <div class="card">
      <h2>Phân tích cấu trúc CCCD 12 chữ số</h2>
      <label for="txtCccdSingle">Kiểm tra nhanh 1 số CCCD:</label>
      <div class="row">
        <input type="text" id="txtCccdSingle" maxlength="14" placeholder="VD: 001095001234" />
        <button class="btn btn-sm" id="btnCccdSingle" style="flex:0 0 auto">Kiểm tra</button>
      </div>
      <div id="cccdSingleOut" class="hint" style="margin-top:8px"></div>
      <hr style="border:none;border-top:1px solid var(--border);margin:12px 0" />
      <p class="hint">Chọn cột chứa CCCD 12 số trên bảng tính rồi bấm nút bên dưới để tách <b>Giới tính</b>, <b>Năm sinh</b>, <b>Tỉnh/TP</b> sang 3 cột phải.</p>
      <button class="btn btn-primary" id="btnCccdBatch" style="width:100%;margin-top:8px">Phân tích cột CCCD đang chọn</button>
    </div>
  </section>

  <!-- 9. TỶ GIÁ VIETCOMBANK -->
  <section class="pane" id="pane-rates">
    <div class="card">
      <h2>Bảng tỷ giá ngoại tệ Vietcombank</h2>
      <div class="row">
        <input type="text" id="txtFxSearch" placeholder="Tìm nhanh mã (USD, EUR, JPY...)" />
        <button class="btn btn-primary btn-sm" id="btnFxReload" style="flex:0 0 auto">Tải tỷ giá</button>
      </div>
      <div class="hint" id="lblFxMeta">Bấm Tải tỷ giá để lấy bảng mới nhất từ Vietcombank.</div>
      <div class="table-wrap" style="margin-top:8px">
        <table class="fx-table">
          <thead><tr><th>Mã</th><th>Ngoại tệ</th><th style="text-align:right">Mua TM</th><th style="text-align:right">Mua CK</th><th style="text-align:right">Bán</th></tr></thead>
          <tbody id="fxBody"><tr><td colspan="5" style="text-align:center;color:#64748b">Chưa tải dữ liệu.</td></tr></tbody>
        </table>
      </div>
      <div class="row" style="margin-top:8px">
        <button class="btn btn-primary" id="btnFxWriteSheet">Ghi bảng vào trang tính</button>
        <button class="btn" id="btnFxCopy">Sao chép TSV</button>
      </div>
    </div>
  </section>

  <!-- 10. ĐỐI CHIẾU HAI BẢNG -->
  <section class="pane" id="pane-compare">
    <div class="card">
      <h2>Đối chiếu hai bảng theo cột khóa</h2>
      <div class="row">
        <button class="btn btn-sm" id="btnLoadTableA">Nạp vùng chọn vào Bảng A</button>
        <button class="btn btn-sm" id="btnLoadTableB">Nạp vùng chọn vào Bảng B</button>
      </div>
      <label for="txtTableA">Bảng A (dòng đầu là tiêu đề, ngăn cột bằng Tab):</label>
      <textarea id="txtTableA" placeholder="Ma&#9;Ten&#9;Tien&#10;SP01&#9;Hang A&#9;100"></textarea>
      <label for="txtTableB">Bảng B (dòng đầu là tiêu đề, ngăn cột bằng Tab):</label>
      <textarea id="txtTableB" placeholder="Ma&#9;Ten&#9;Tien&#10;SP01&#9;Hang A&#9;120"></textarea>
      <div class="row">
        <div><label for="numKeyA">Cột khóa A:</label><input type="number" id="numKeyA" value="1" min="1" /></div>
        <div><label for="numKeyB">Cột khóa B:</label><input type="number" id="numKeyB" value="1" min="1" /></div>
      </div>
      <div style="margin-top:8px">
        <button class="btn btn-primary" id="btnRunCompare" style="width:100%">Đối chiếu &amp; xuất kết quả</button>
      </div>
      <div id="cmpSummary" class="hint" style="margin-top:8px"></div>
    </div>
  </section>

  <!-- 11. DỊCH NGÔN NGỮ -->
  <section class="pane" id="pane-translate">
    <div class="card">
      <h2>Dịch ngôn ngữ</h2>
      <div class="row">
        <div><label for="selTrSrc">Nguồn:</label><select id="selTrSrc"></select></div>
        <div><label for="selTrDst">Đích:</label><select id="selTrDst"></select></div>
      </div>
      <label for="selTrProv">Dịch vụ dịch:</label>
      <select id="selTrProv">
        <option value="auto">Tự động (MyMemory → dự phòng Google web)</option>
        <option value="mymemory">MyMemory (5.000 ký tự/ngày)</option>
        <option value="googleweb">Google web</option>
      </select>
      <label for="txtTrEmail">Email MyMemory (tùy chọn):</label>
      <input type="email" id="txtTrEmail" placeholder="Để trống nếu không dùng" />
      <div class="row" style="margin-top:8px">
        <button class="btn" id="btnSaveTr">Lưu cài đặt</button>
        <button class="btn btn-primary" id="btnTrSelection">Dịch cột ô đang chọn</button>
      </div>
      <p class="hint">Bản dịch được ghi sang cột ngay bên phải (giữ nguyên cột nguồn).</p>
    </div>
  </section>

  <!-- 12. HƯỚNG DẪN SỬ DỤNG CÔNG THỨC -->
  <section class="pane" id="pane-formulas">
    <div class="card">
      <h2>Hướng dẫn sử dụng công thức bảng tính</h2>
      <div class="notice-box">
        ${isWps
          ? '<b>Trên WPS Spreadsheets:</b> Nếu máy đã cài kèm bộ <b>Tiện ích Excel (.xll)</b>, toàn bộ <b>15 công thức</b> bên dưới hoạt động trực tiếp trong ô (gõ <code>=DOCSO(A2)</code>...). Nếu chỉ cài riêng gói WPS JS Add-in, hãy dùng trực tiếp các nút trên tab <b>Tiện ích</b> hoặc bảng này.'
          : '<b>Trên ONLYOFFICE Spreadsheets:</b> 13 công thức <b>Ngoại tuyến</b> được tự động nạp sẵn khi mở bảng tính — chỉ cần gõ trực tiếp vào ô (VD: <code>=DOCSO(A2)</code>). Hai hàm trực tuyến <code>=DICH</code>, <code>=DICHTRANGTHAI</code> dùng qua tab <b>Dịch</b>.'}
      </div>
      <input type="text" id="txtFormulaSearch" placeholder="Tìm nhanh công thức (VD: DOCSO, DIACHIMOI, CCCD, BODAU...)" />
      <div id="formulaList"></div>
    </div>
  </section>

  <!-- 13. GIỚI THIỆU & CẬP NHẬT -->
  <section class="pane" id="pane-about">
    <div class="card">
      <h2>Kiểm tra &amp; Tự động cập nhật</h2>
      <div class="hint" id="lblUpdateState" style="color:var(--text)">
        Phiên bản hiện tại: <b>v${TienIchCore.AppInfo.displayVersion}</b> (${TienIchCore.AppInfo.version}). Tự động kiểm tra ngầm mỗi 24 giờ.
      </div>
      <div id="lblUpdateNotes" class="formula-ex" style="display:none;margin-top:8px"></div>
      <div class="row" style="margin-top:8px">
        <button class="btn" id="btnCheckUpdateNow">Kiểm tra cập nhật</button>
        <button class="btn btn-primary" id="btnDownloadUpdate" style="display:none">Tải &amp; Cập nhật ngay</button>
      </div>
    </div>

    <div class="card">
      <h2>${headerTitle} v${TienIchCore.AppInfo.displayVersion}</h2>
      <p class="hint" style="color:var(--text)">
        <b>Tác giả:</b> ${TienIchCore.AppInfo.author} (${TienIchCore.AppInfo.email})<br/>
        <b>Website:</b> <a href="${TienIchCore.AppInfo.homeUrl}" target="_blank">phuonglam505.github.io</a><br/>
        <b>Trang giới thiệu:</b> <a href="${TienIchCore.AppInfo.guideUrl}" target="_blank">phuonglam505.github.io/tien-ich-office.html</a><br/>
        <b>Mã nguồn GitHub:</b> <a href="${TienIchCore.AppInfo.repoUrl}" target="_blank">github.com/phuonglam505/TienichWordvaExcell</a><br/>
        <b>Giấy phép:</b> GPL-2.0-or-later (tích hợp bảng chuyển mã UniKey)
      </p>
      <div style="margin-top:10px">
        <button class="btn btn-primary" id="btnGotoFormulas" style="width:100%">Xem hướng dẫn sử dụng 15 công thức</button>
      </div>
    </div>
  </section>
</main>
<footer class="status-bar" id="statusBar">Sẵn sàng.</footer>`;
  }

  function mountPanel(container, host) {
    const Core = root.TienIchCore;
    const readPrefs = () => (host && typeof host.loadPrefs === 'function' ? host.loadPrefs() : loadPrefs());
    const writePrefs = p => {
      savePrefs(p);
      if (host && typeof host.savePrefs === 'function') host.savePrefs(p);
    };
    let prefs = readPrefs();
    container.innerHTML = renderPanelHtml(host.hostLabel || 'Spreadsheet');

    const $ = id => document.getElementById(id);
    const statusEl = $('statusBar');
    const setStatus = (msg, isError) => {
      statusEl.textContent = msg;
      statusEl.className = 'status-bar' + (isError ? ' error' : '');
    };

    const legacyTabAlias = { quick: 'numbers', lookup: 'mst' };
    let onTabActivated = null;
    const activateTab = tabId => {
      const target = legacyTabAlias[tabId] || tabId || 'numbers';
      document.querySelectorAll('.tab-btn').forEach(b => b.classList.toggle('active', b.dataset.tab === target));
      document.querySelectorAll('.pane').forEach(p => p.classList.toggle('active', p.id === 'pane-' + target));
      if (onTabActivated) onTabActivated(target);
    };
    document.querySelectorAll('.tab-btn').forEach(b => b.addEventListener('click', () => activateTab(b.dataset.tab)));

    const syncPrefs = () => {
      prefs = readPrefs();
      if ($('selUnit')) $('selUnit').value = prefs.unit || 'dong';
    };

    // Unit selector (synced with Ribbon menu via PluginStorage + localStorage)
    $('selUnit').value = prefs.unit;
    $('selUnit').addEventListener('change', () => {
      prefs = readPrefs();
      prefs.unit = $('selUnit').value;
      writePrefs(prefs);
      const lbl = prefs.unit === 'dong' ? 'Đồng (VNĐ)' : (prefs.unit === 'usd' ? 'Đô la Mỹ (USD)' : 'Chỉ đọc số');
      setStatus('Đã chọn đơn vị đọc số mặc định: ' + lbl);
    });

    async function runSafe(label, fn) {
      try { setStatus('Đang thực hiện: ' + label + '...'); await fn(); }
      catch (e) { setStatus('Lỗi: ' + (e && e.message ? e.message : String(e)), true); }
    }

    // 1. Number to words
    const doNumWords = async english => runSafe(english ? 'Đọc số EN' : 'Đọc số VN', async () => {
      const unitMode = $('selUnit').value || readPrefs().unit || 'dong';
      prefs = readPrefs();
      prefs.unit = unitMode;
      writePrefs(prefs);
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn cột chứa số cần đọc.');
      const out = mat.map(row => {
        const raw = row[0];
        if (raw === '' || raw === null || raw === undefined) return [''];
        try { return [Core.NumberReader.read(raw, english, unitMode)]; }
        catch (_) { return ['']; }
      });
      await host.writeRightMatrix(out, 1);
      setStatus('Đã đọc xong ' + out.length + ' dòng sang cột bên phải.');
    });
    $('btnNumVi').addEventListener('click', () => doNumWords(false));
    $('btnNumEn').addEventListener('click', () => doNumWords(true));

    // 2. Text transforms & Undo
    document.querySelectorAll('[data-tx]').forEach(btn => {
      btn.addEventListener('click', () => runSafe(btn.textContent, async () => {
        const mode = btn.dataset.tx;
        const mat = await host.readSelectionMatrix();
        if (!mat.length) throw new Error('Hãy chọn các ô văn bản.');
        const cleanForCase = mode === 'sentence' || mode === 'title';
        const out = mat.map(row => row.map(v => (v === '' || v == null) ? '' : Core.TextTools.transform(v, mode, cleanForCase)));
        await host.writeSelectionMatrix(out);
        setStatus('Đã áp dụng: ' + btn.textContent + '.');
      }));
    });

    $('btnSplitName').addEventListener('click', () => runSafe('Tách họ tên', async () => {
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn cột họ tên.');
      const out = mat.map(row => {
        const s = String(row[0] ?? '');
        if (!s.trim()) return ['', ''];
        return [Core.TextTools.splitSurnameAndMiddle(s), Core.TextTools.splitGivenName(s)];
      });
      await host.writeRightMatrix(out, 1);
      setStatus('Đã tách Họ đệm và Tên sang 2 cột bên phải.');
    }));

    const doUndo = () => runSafe('Hoàn tác', async () => {
      const msg = await host.undoLast();
      setStatus(msg || 'Đã hoàn tác.');
    });
    $('btnUndoHost').addEventListener('click', doUndo);
    $('btnUndoNum').addEventListener('click', doUndo);

    // 3. UniKey
    $('btnUniConvert').addEventListener('click', () => runSafe('Đổi bảng mã UniKey', async () => {
      const src = $('selUniSrc').value;
      const up = $('chkUniUpper').checked;
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn vùng chữ lỗi font TCVN3/VNI.');
      const out = mat.map(row => row.map(v => (v === '' || v == null) ? '' : Core.UniKeyConverter.convert(v, src, up)));
      await host.writeSelectionMatrix(out);
      setStatus('Đã chuyển đổi sang Unicode.');
    }));

    // 4. VietQR
    const allBanks = Core.CodeService.getBanks();
    const bindBanks = preferred => {
      const q = Core.TextTools.stripAccents($('txtBankSearch').value.trim()).toLowerCase();
      const list = q ? allBanks.filter(b => Core.TextTools.stripAccents(b.name).toLowerCase().includes(q) || b.bin.includes(q)) : allBanks;
      const sel = $('selBank');
      sel.innerHTML = '';
      for (const b of list) {
        const opt = document.createElement('option');
        opt.value = b.bin; opt.textContent = b.name + ' (' + b.bin + ')';
        sel.appendChild(opt);
      }
      if (list.some(b => b.bin === preferred)) sel.value = preferred;
    };
    $('txtAcc').value = prefs.bankAccount;
    $('txtAccName').value = prefs.bankAccountName || '';
    bindBanks(prefs.bankBin);
    $('txtBankSearch').addEventListener('input', () => bindBanks($('selBank').value || prefs.bankBin));
    $('txtAmt').addEventListener('input', () => {
      const d = $('txtAmt').value.trim().replace(/[.,\s]/g, '');
      $('lblAmtHint').textContent = !d ? 'Để trống số tiền nếu muốn người chuyển tự nhập.'
        : (/^[0-9]{1,13}$/.test(d) && Number(d) > 0) ? 'Số tiền: ' + Number(d).toLocaleString('vi-VN') + ' VND'
        : 'Số tiền phải là số nguyên VND dương.';
    });
    $('btnSaveBank').addEventListener('click', () => {
      prefs = readPrefs();
      prefs.bankBin = $('selBank').value;
      prefs.bankAccount = $('txtAcc').value.trim();
      prefs.bankAccountName = $('txtAccName').value.trim();
      writePrefs(prefs);
      setStatus('Đã lưu ngân hàng & tài khoản mặc định.');
    });
    const getVietQrUrl = () => Core.CodeService.buildVietQrUrl($('selBank').value, $('txtAcc').value, $('txtAmt').value, $('txtMemo').value, $('txtAccName').value);
    $('btnPreviewQr').addEventListener('click', () => runSafe('Xem trước VietQR', async () => {
      const url = getVietQrUrl();
      $('qrPreviewBox').innerHTML = `<img src="${url}" alt="VietQR" />`;
      setStatus('Đã hiển thị xem trước mã VietQR.');
    }));
    $('btnInsertQr').addEventListener('click', () => runSafe('Chèn VietQR', async () => {
      const url = getVietQrUrl();
      $('qrPreviewBox').innerHTML = `<img src="${url}" alt="VietQR" />`;
      await host.insertImageUrl(url, 'vietqr');
      setStatus('Đã chèn mã VietQR vào bảng tính.');
    }));

    // 5. Barcodes
    $('btnLoadCodeSel').addEventListener('click', () => runSafe('Đọc ô chọn', async () => {
      const mat = await host.readSelectionMatrix();
      if (mat.length && mat[0].length) $('txtCodeData').value = String(mat[0][0] ?? '');
      setStatus('Đã nạp nội dung từ ô đang chọn.');
    }));
    $('btnPreviewBarcode').addEventListener('click', () => runSafe('Xem trước mã', async () => {
      const url = Core.CodeService.buildCodeUrl($('selCodeKind').value, $('txtCodeData').value);
      $('barcodePreviewBox').innerHTML = `<img src="${url}" alt="Barcode/QR" />`;
      setStatus('Đã tạo xem trước mã.');
    }));
    $('btnInsertBarcode').addEventListener('click', () => runSafe('Chèn mã', async () => {
      const kind = $('selCodeKind').value;
      const url = Core.CodeService.buildCodeUrl(kind, $('txtCodeData').value);
      $('barcodePreviewBox').innerHTML = `<img src="${url}" alt="Barcode/QR" />`;
      const colOffset = $('chkBarcodeNextCell') && $('chkBarcodeNextCell').checked ? 1 : 0;
      await host.insertImageUrl(url, kind, { rowOffset: 0, colOffset: colOffset });
      setStatus(colOffset ? 'Đã chèn mã vào ô kế bên phải.' : 'Đã chèn mã vào ô đang chọn.');
    }));
    $('btnInsertBarcodeBatch').addEventListener('click', () => runSafe('Tạo mã cho vùng chọn', async () => {
      const kind = $('selCodeKind').value;
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn cột ô chứa dữ liệu cần tạo mã.');
      let count = 0;
      for (let i = 0; i < Math.min(mat.length, 50); i++) {
        const val = String(mat[i][0] ?? '').trim();
        if (!val) continue;
        setStatus('Đang tạo mã ' + (i + 1) + '/' + mat.length + '...');
        const url = Core.CodeService.buildCodeUrl(kind, val);
        await host.insertImageUrl(url, kind, { rowOffset: i, colOffset: 1 });
        count++;
      }
      if (!count) throw new Error('Các ô đang chọn đều trống.');
      setStatus('Đã chèn ' + count + ' mã ' + kind.toUpperCase() + ' sang cột kế bên phải.');
    }));

    // 6. MST
    $('btnMstSingle').addEventListener('click', () => runSafe('Tra MST', async () => {
      const r = await Core.MstLookupService.lookup($('txtMstSingle').value);
      $('mstSingleOut').innerHTML = r.success
        ? `<b>${r.company}</b><br/>${r.address}<br/><small>Nguồn: ${r.source}</small>`
        : `<span style="color:#b91c1c">${r.reason}</span>`;
      setStatus(r.success ? 'Đã tìm thấy MST ' + r.mst : 'Không tra được MST.');
    }));
    $('btnMstBatch').addEventListener('click', () => runSafe('Tra cứu MST hàng loạt', async () => {
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn cột MST (tối đa 50 mã).');
      const limit = Math.min(mat.length, 50);
      const out = [];
      let ok = 0;
      for (let i = 0; i < limit; i++) {
        const raw = String(mat[i][0] ?? '').trim();
        if (!raw) { out.push(['', '']); continue; }
        setStatus('Đang tra MST ' + (i + 1) + '/' + limit + ': ' + raw);
        const r = await Core.MstLookupService.lookup(raw);
        if (r.success) { out.push([r.company, r.address]); ok++; }
        else out.push(['', '']);
      }
      await host.writeRightMatrix(out, 1);
      setStatus('Đã tra xong ' + ok + '/' + limit + ' MST.');
    }));

    // 7. Address
    $('btnAddrTest').addEventListener('click', () => {
      const r = Core.AddressConverter.resolve($('txtAddrSingle').value);
      $('addrSingleOut').innerHTML = (r.success ? `<b>Địa chỉ mới:</b> ${r.newAddress}<br/>` : '') +
        `<b>Trạng thái:</b> ${r.status}` +
        (r.candidates && !r.success ? `<br/><b>Gợi ý:</b> ${r.candidates.replace(/\n/g, ' | ')}` : '') +
        (r.legal ? `<br/><b>Nghị quyết:</b> ${r.legal}` : '');
    });
    $('btnAddrSelection').addEventListener('click', () => runSafe('Chuyển địa chỉ', async () => {
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn cột địa chỉ cũ.');
      const out = mat.map(row => {
        const r = Core.AddressConverter.resolve(row[0]);
        return [r.newAddress, r.status, r.candidates];
      });
      await host.writeRightMatrix(out, 1);
      setStatus('Đã đối chiếu ' + out.length + ' địa chỉ (ghi Địa chỉ mới, Trạng thái, Gợi ý sang 3 cột phải).');
    }));
    $('btnAddrReport').addEventListener('click', () => runSafe('Xuất báo cáo địa chỉ', async () => {
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn cột địa chỉ cũ.');
      const rows = mat.map(row => {
        const r = Core.AddressConverter.resolve(row[0]);
        return [String(row[0] ?? ''), r.newAddress, r.status, r.candidates, r.legal];
      });
      await host.createReportSheet('DiaChiMoi', ['Địa chỉ cũ', 'Địa chỉ mới', 'Trạng thái', 'Gợi ý đơn vị mới', 'Nghị quyết'], rows);
      setStatus('Đã tạo sheet báo cáo địa chỉ mới (' + rows.length + ' dòng).');
    }));

    // 8. CCCD
    $('btnCccdSingle').addEventListener('click', () => {
      const s = Core.CccdParser.normalize($('txtCccdSingle').value);
      const info = Core.CccdParser.parse(s);
      if (!info.isValid) {
        $('cccdSingleOut').innerHTML = '<span style="color:#b91c1c">Số CCCD không hợp lệ (cần đúng 12 chữ số với mã tỉnh hợp lệ).</span>';
        setStatus('CCCD không hợp lệ.', true);
      } else {
        $('cccdSingleOut').innerHTML = `<b>Hợp lệ:</b> ${s}<br/><b>Giới tính:</b> ${info.gender} • <b>Năm sinh:</b> ${info.birthYear}<br/><b>Tỉnh/TP:</b> ${info.province}`;
        setStatus('Đã kiểm tra CCCD hợp lệ.');
      }
    });
    $('btnCccdBatch').addEventListener('click', () => runSafe('Phân tích CCCD', async () => {
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn cột CCCD 12 số.');
      const out = mat.map(row => {
        const s = Core.CccdParser.normalize(row[0]);
        if (!s) return ['', '', ''];
        const info = Core.CccdParser.parse(s);
        return info.isValid ? [info.gender, info.birthYear, info.province] : ['CCCD không hợp lệ', '', ''];
      });
      await host.writeRightMatrix(out, 1);
      setStatus('Đã phân tích CCCD sang 3 cột bên phải.');
    }));

    // 9. FX Rates
    let lastFxTable = null;
    let fxLoading = false;
    const renderFx = () => {
      if (!lastFxTable) return;
      const q = Core.TextTools.stripAccents($('txtFxSearch').value.trim()).toLowerCase();
      const major = new Set(['USD', 'EUR', 'JPY', 'GBP', 'AUD']);
      const rows = lastFxTable.rows.filter(r => !q || r.code.toLowerCase().includes(q) || Core.TextTools.stripAccents(r.name).toLowerCase().includes(q));
      $('fxBody').innerHTML = rows.map(r => `<tr class="${major.has(r.code) ? 'major' : ''}">
        <td>${r.code}</td><td>${r.name}</td><td class="num">${r.buyCash}</td><td class="num">${r.buyTransfer}</td><td class="num">${r.sell}</td></tr>`).join('');
    };
    const loadFxRates = async () => {
      if (fxLoading) return;
      fxLoading = true;
      $('fxBody').innerHTML = '<tr><td colspan="5" style="text-align:center;color:#64748b">Đang tải tỷ giá...</td></tr>';
      try {
        await runSafe('Tải tỷ giá ngoại tệ', async () => {
          lastFxTable = await Core.CurrencyService.fetchRates();
          const src = lastFxTable.source || 'Vietcombank';
          $('lblFxMeta').textContent = src + ' • Công bố: ' + lastFxTable.publishedText + ' • Tải lúc: ' + lastFxTable.retrievedAt;
          renderFx();
          setStatus('Đã tải ' + lastFxTable.rows.length + ' tỷ giá (' + src + ').');
        });
        if (!lastFxTable) {
          $('fxBody').innerHTML = '<tr><td colspan="5" style="text-align:center;color:#b91c1c">Chưa tải được tỷ giá. Bấm Tải tỷ giá để thử lại.</td></tr>';
        }
      } finally {
        fxLoading = false;
      }
    };
    $('txtFxSearch').addEventListener('input', renderFx);
    $('btnFxReload').addEventListener('click', loadFxRates);
    onTabActivated = target => {
      if (target === 'rates' && !lastFxTable && !fxLoading) loadFxRates();
    };
    $('btnFxWriteSheet').addEventListener('click', () => runSafe('Ghi bảng tỷ giá', async () => {
      if (!lastFxTable) throw new Error('Hãy bấm Tải tỷ giá trước.');
      const rows = lastFxTable.rows.map(r => [r.code, r.name, r.buyCash, r.buyTransfer, r.sell]);
      await host.createReportSheet('TyGiaVCB', ['Mã ngoại tệ', 'Tên ngoại tệ', 'Mua tiền mặt', 'Mua chuyển khoản', 'Bán'], rows);
      setStatus('Đã ghi bảng tỷ giá Vietcombank vào trang tính mới.');
    }));
    $('btnFxCopy').addEventListener('click', () => runSafe('Sao chép tỷ giá', async () => {
      if (!lastFxTable) throw new Error('Hãy bấm Tải tỷ giá trước.');
      const tsv = Core.CurrencyService.buildCopyTsv(lastFxTable, null, true);
      await navigator.clipboard.writeText(tsv);
      setStatus('Đã sao chép bảng tỷ giá (TSV) vào clipboard.');
    }));

    // 10. Compare Tables
    const loadToBox = async boxId => runSafe('Nạp vùng chọn', async () => {
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Vùng đang chọn trống.');
      $(boxId).value = mat.map(r => r.join('\t')).join('\n');
      setStatus('Đã nạp ' + mat.length + ' dòng vào ' + (boxId === 'txtTableA' ? 'Bảng A' : 'Bảng B') + '.');
    });
    $('btnLoadTableA').addEventListener('click', () => loadToBox('txtTableA'));
    $('btnLoadTableB').addEventListener('click', () => loadToBox('txtTableB'));
    $('btnRunCompare').addEventListener('click', () => runSafe('Đối chiếu hai bảng', async () => {
      const a = Core.CompareTablesEngine.parseTsv($('txtTableA').value);
      const b = Core.CompareTablesEngine.parseTsv($('txtTableB').value);
      const res = Core.CompareTablesEngine.compareByKey(a, b, {
        keyColA: Number($('numKeyA').value) || 1,
        keyColB: Number($('numKeyB').value) || 1
      });
      $('cmpSummary').innerHTML = `<b>Khớp hoàn toàn:</b> ${res.exactMatch} • <b>Khác thông tin:</b> ${res.diffs.length} ô • <b>Chỉ có ở A:</b> ${res.onlyA.length} • <b>Chỉ có ở B:</b> ${res.onlyB.length} • <b>Mã trống/trùng:</b> ${res.issues.length}`;
      const reportRows = [];
      for (const d of res.diffs) reportRows.push(['Khác thông tin', d[0], d[1], d[2], d[3]]);
      for (const r of res.onlyA) reportRows.push(['Chỉ có ở A', r[Number($('numKeyA').value) || 1] || '', '', r.slice(1).join(' | '), '']);
      for (const r of res.onlyB) reportRows.push(['Chỉ có ở B', r[Number($('numKeyB').value) || 1] || '', '', '', r.slice(1).join(' | ')]);
      for (const is of res.issues) reportRows.push(['Lỗi / Trùng mã', is[2], is[0] + ' dòng ' + is[1], is[3], '']);
      await host.createReportSheet('DoiChieu', ['Phân loại', 'Mã khóa', 'Cột / Vị trí', 'Bảng A', 'Bảng B'], reportRows);
      setStatus('Đã xuất báo cáo đối chiếu sang sheet DoiChieu.');
    }));

    // 11. Translate
    const fillLangs = id => {
      const el = $(id);
      for (const l of Core.TranslationService.SUPPORTED_LANGUAGES) {
        const opt = document.createElement('option');
        opt.value = l.code; opt.textContent = l.name;
        el.appendChild(opt);
      }
    };
    fillLangs('selTrSrc'); fillLangs('selTrDst');
    $('selTrSrc').value = prefs.trSource;
    $('selTrDst').value = prefs.trTarget;
    $('selTrProv').value = prefs.trProvider;
    $('txtTrEmail').value = prefs.trEmail;
    $('btnSaveTr').addEventListener('click', () => {
      prefs = readPrefs();
      prefs.trSource = $('selTrSrc').value;
      prefs.trTarget = $('selTrDst').value;
      prefs.trProvider = $('selTrProv').value;
      prefs.trEmail = $('txtTrEmail').value.trim();
      writePrefs(prefs);
      setStatus('Đã lưu cài đặt dịch mặc định.');
    });
    $('btnTrSelection').addEventListener('click', () => runSafe('Dịch ngôn ngữ', async () => {
      const mat = await host.readSelectionMatrix();
      if (!mat.length) throw new Error('Hãy chọn cột văn bản cần dịch.');
      const out = [];
      for (let i = 0; i < mat.length; i++) {
        const txt = String(mat[i][0] ?? '');
        if (!txt.trim()) { out.push(['']); continue; }
        setStatus('Đang dịch ô ' + (i + 1) + '/' + mat.length + '...');
        const tr = await Core.TranslationService.translate(txt, {
          source: $('selTrSrc').value, target: $('selTrDst').value,
          provider: $('selTrProv').value, email: $('txtTrEmail').value.trim()
        });
        out.push([tr]);
      }
      await host.writeRightMatrix(out, 1);
      setStatus('Đã dịch xong ' + out.length + ' ô sang cột bên phải.');
    }));

    // 12. Formula Guide
    const renderFormulas = () => {
      const q = Core.TextTools.stripAccents($('txtFormulaSearch').value.trim()).toLowerCase();
      const filtered = FORMULA_DOCS.filter(f => !q ||
        f.name.toLowerCase().includes(q) ||
        Core.TextTools.stripAccents(f.desc + ' ' + f.group + ' ' + f.params).toLowerCase().includes(q));
      const box = $('formulaList');
      if (!filtered.length) {
        box.innerHTML = '<p class="hint" style="margin-top:8px">Không tìm thấy công thức phù hợp.</p>';
        return;
      }
      box.innerHTML = filtered.map((f, idx) => `
        <div class="formula-item">
          <div class="formula-head">
            <span class="formula-syntax">${f.syntax}</span>
            <span class="badge ${f.offline ? '' : 'badge-online'}">${f.offline ? 'Ngoại tuyến' : 'Trực tuyến'}</span>
          </div>
          <div class="formula-meta">${f.desc}</div>
          <div class="hint"><b>Tham số:</b> ${f.params}</div>
          <div class="formula-ex">
            <b>Ví dụ:</b> <code>${f.example}</code><br/>
            <b>Kết quả:</b> ${f.result}
          </div>
          <div class="formula-actions">
            <button class="btn btn-sm" data-copy-formula="${idx}">Sao chép mẫu</button>
            <button class="btn btn-sm btn-primary" data-insert-formula="${idx}">Chèn vào ô đang chọn</button>
          </div>
        </div>`).join('');

      box.querySelectorAll('[data-copy-formula]').forEach(btn => {
        btn.addEventListener('click', () => runSafe('Sao chép công thức', async () => {
          const item = filtered[Number(btn.dataset.copyFormula)];
          if (navigator.clipboard && navigator.clipboard.writeText) {
            await navigator.clipboard.writeText(item.example);
          } else {
            const ta = document.createElement('textarea');
            ta.value = item.example; document.body.appendChild(ta); ta.select();
            document.execCommand('copy'); document.body.removeChild(ta);
          }
          setStatus('Đã sao chép công thức: ' + item.example);
        }));
      });
      box.querySelectorAll('[data-insert-formula]').forEach(btn => {
        btn.addEventListener('click', () => runSafe('Chèn công thức mẫu', async () => {
          const item = filtered[Number(btn.dataset.insertFormula)];
          await host.writeSelectionMatrix([[item.example]]);
          setStatus('Đã chèn công thức ' + item.example + ' vào ô đang chọn.');
        }));
      });
    };
    $('txtFormulaSearch').addEventListener('input', renderFormulas);
    renderFormulas();

    // Attach contextual usage & formula guides to every feature tab
    for (const tabId of Object.keys(TAB_GUIDES)) {
      const pane = $('pane-' + tabId);
      if (pane) pane.insertAdjacentHTML('beforeend', buildTabGuideHtml(tabId));
    }
    container.querySelectorAll('[data-guide-copy]').forEach(btn => {
      btn.addEventListener('click', () => runSafe('Sao chép công thức', async () => {
        const item = FORMULA_DOCS.find(f => f.name === btn.dataset.guideCopy);
        if (!item) return;
        if (navigator.clipboard && navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(item.example);
        } else {
          const ta = document.createElement('textarea');
          ta.value = item.example; document.body.appendChild(ta); ta.select();
          document.execCommand('copy'); document.body.removeChild(ta);
        }
        setStatus('Đã sao chép công thức: ' + item.example);
      }));
    });
    container.querySelectorAll('[data-guide-insert]').forEach(btn => {
      btn.addEventListener('click', () => runSafe('Chèn công thức mẫu', async () => {
        const item = FORMULA_DOCS.find(f => f.name === btn.dataset.guideInsert);
        if (!item) return;
        await host.writeSelectionMatrix([[item.example]]);
        setStatus('Đã chèn công thức ' + item.example + ' vào ô đang chọn.');
      }));
    });

    // 13. About & Auto-Update checker
    const hostKind = (host.hostLabel && host.hostLabel.indexOf('WPS') >= 0) ? 'wps' : 'onlyoffice';
    let lastUpdateInfo = null;
    const renderUpdateInfo = info => {
      if (!info) return;
      lastUpdateInfo = info;
      const checkedStr = info.checkedAt ? new Date(info.checkedAt).toLocaleString('vi-VN') : '';
      if (info.hasUpdate) {
        $('lblUpdateState').innerHTML =
          `<span class="badge" style="background:#fef3c7;color:#92400e">Có bản mới!</span> ` +
          `<b>v${info.displayLatest}</b> (đang dùng v${info.displayCurrent})` +
          (checkedStr ? `<br/><small style="color:var(--muted)">Kiểm tra lúc: ${checkedStr}</small>` : '');
        $('btnDownloadUpdate').style.display = 'inline-flex';
      } else {
        $('lblUpdateState').innerHTML =
          `<span class="badge">Mới nhất</span> Bạn đang dùng phiên bản mới nhất <b>v${info.displayCurrent}</b>.` +
          (checkedStr ? `<br/><small style="color:var(--muted)">Kiểm tra lúc: ${checkedStr}</small>` : '');
        $('btnDownloadUpdate').style.display = 'none';
      }
      if (info.notes) {
        $('lblUpdateNotes').style.display = 'block';
        $('lblUpdateNotes').innerHTML = `<b>Ghi chú phiên bản ${info.displayLatest}:</b> ${info.notes}`;
      } else {
        $('lblUpdateNotes').style.display = 'none';
      }
    };

    if (host && typeof host.getCachedUpdate === 'function') {
      const cached = host.getCachedUpdate();
      if (cached) renderUpdateInfo(cached);
    }

    const runUpdateCheck = async () => runSafe('Kiểm tra cập nhật', async () => {
      const info = await Core.UpdateService.checkForUpdates(hostKind);
      if (host && typeof host.saveUpdateState === 'function') host.saveUpdateState(info);
      renderUpdateInfo(info);
      setStatus(info.hasUpdate
        ? ('Có bản mới v' + info.displayLatest + ' — bấm Tải & Cập nhật ngay.')
        : ('Bạn đang dùng phiên bản mới nhất (v' + info.displayCurrent + ').'));
    });

    $('btnCheckUpdateNow').addEventListener('click', runUpdateCheck);
    $('btnDownloadUpdate').addEventListener('click', () => runSafe('Tải bộ cài bản mới', async () => {
      if (!lastUpdateInfo || !lastUpdateInfo.downloadUrl) throw new Error('Chưa có liên kết tải cập nhật.');
      if (host && typeof host.openExternalUrl === 'function') {
        host.openExternalUrl(lastUpdateInfo.downloadUrl);
      } else {
        window.open(lastUpdateInfo.downloadUrl, '_blank');
      }
      setStatus('Đã mở tải xuống ' + lastUpdateInfo.installer + ' — chạy tệp tải về (hỗ trợ tự chờ đóng ứng dụng để cập nhật).');
    }));

    $('btnGotoFormulas').addEventListener('click', () => activateTab('formulas'));

    return { activateTab, setStatus, syncPrefs, runUpdateCheck, prefs };
  }

  root.TienIchPanel = { mountPanel, loadPrefs, savePrefs, FORMULA_DOCS, TAB_GUIDES };
})(typeof self !== 'undefined' ? self : this);
