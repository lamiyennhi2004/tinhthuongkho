/* Lõi tính thưởng kho: đọc 3 file Excel, ghép dữ liệu, tính tổng và ghi file kết quả.
   Giữ đúng quy tắc của script tinh_thuong_kho.py. Chạy được trong trình duyệt và Node. */
(function (root) {
  'use strict';

  // Bảng ánh xạ tên shop gốc -> tên hiển thị (chỉ để hiển thị). Thêm shop mới ở đây.
  const SHOP_DISPLAY_MAP = {
    NVU_SHOPEE_1: 'Shopee 1',
    NVU_SHOPEE_LIFE_EASY: 'Shopee Life Easy',
    NVU_SHOPEE_SETUP: 'Shopee Setup',
    NVHCM_SHOPEE_SMART_NEST: 'Shopee Smart Nest',
    NVHCM_SHOPEE_HOMYTECH: 'Shopee HomyTech',
    NVCN1_SHOPEE_MONITOR: 'Shopee Monitor',
    NVSG_SHOPEE_GEARS: 'Shopee Gears',
    NVHCM_SHOPEE_AOC_VIETNAM: 'Shopee AOC HCM',
    NVSG_SHOPEE_VIETNAM_AOC: 'Shopee AOC-NVSG',
    NVSG_SHOPEE_WAREHOUSE: 'Shopee Warehouse',
    NVCN1_SHOPEE_PHILIPS: 'Shopee Philips',
  };
  const SPECIAL_SHOPEE_SHOPS = new Set(['NVU_SHOPEE_1', 'NVU_SHOPEE_LIFE_EASY']);
  const LOCAL_CHANNELS = new Set(['Tại cửa hàng', 'Tại cửa hàng app', 'TikTok', 'Tiki']);
  const VALID_STATUS = new Set(['Chờ thu COD', 'Hoàn thành']);

  const isBlank = (v) => v === null || v === undefined || (typeof v === 'number' && isNaN(v));
  const nfc = (v) => (typeof v === 'string' ? v.normalize('NFC') : v);
  const str = (v) => (isBlank(v) ? 'nan' : String(nfc(v)));
  const key = (v) => (isBlank(v) ? null : String(nfc(v)).trim());
  const num = (v) => (typeof v === 'number' && isFinite(v) ? v : 0);
  const ieq = (a, b) => typeof a === 'string' && a.toLowerCase() === b.toLowerCase(); // so sánh kiểu Excel

  // Đọc sheet đầu tiên thành mảng dòng, luôn tính từ ô A1 (giống pandas)
  function sheetRows(XLSX, data) {
    const wb = XLSX.read(data, { type: 'array', cellDates: false });
    const ws = wb.Sheets[wb.SheetNames[0]];
    if (!ws || !ws['!ref']) return [];
    const range = XLSX.utils.decode_range(ws['!ref']);
    range.s.r = 0; range.s.c = 0;
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true, range })
      .map((r) => r.map(nfc));
  }

  function loadBangKe(rows) {
    let all = [];
    let started = false;
    for (const r of rows) {
      if (!started) {
        if (!isBlank(r[0]) && typeof r[2] === 'string' && r[2].length > 0) started = true;
        else continue;
      }
      const g = (i) => (i < r.length ? r[i] : null);
      all.push({
        ngay: g(0), gio: g(1), so_hd: g(2), trang_thai: g(3), tong: g(4),
        khach_hang: g(14), kenh: g(15), nv: g(16), ghi_chu: g(17),
      });
    }
    if (!started) throw new Error('Không tìm thấy dòng bắt đầu dữ liệu trong Bảng kê hóa đơn');
    all = all.filter((d) => /^[A-Za-z0-9\-]+$/.test(str(d.so_hd)) && VALID_STATUS.has(d.trang_thai));
    const before = all.length;
    let nReturn = 0, nComp = 0;
    const kept = all.filter((d) => {
      const ret = str(d.so_hd).endsWith('TH');
      const comp = /bồi thường|khiếu nại/i.test(str(d.ghi_chu));
      if (ret) nReturn++;
      if (comp) nComp++;
      return !(ret || comp);
    });
    return { rows: kept, nReturn, nComp, before };
  }

  function loadChiTiet(rows) {
    const map = new Map();
    for (const r of rows.slice(8)) {
      const k = key(r[2]);
      if (k === null) continue;
      let e = map.get(k);
      if (!e) map.set(k, (e = { ma_don_san: null, has_manhinh: false }));
      if (e.ma_don_san === null && !isBlank(r[15])) e.ma_don_san = r[15];
      if (r[6] === 'Màn hình vi tính') e.has_manhinh = true;
    }
    return map;
  }

  function loadShopee(rows) {
    const map = new Map();
    for (const r of rows.slice(1)) {
      const k = key(r[2]);
      if (k === null) continue;
      let e = map.get(k);
      if (!e) map.set(k, (e = { ten_shop: null, xu_ly_shopee: null, ten_kho: null }));
      if (e.ten_shop === null && !isBlank(r[1])) e.ten_shop = r[1];
      if (e.xu_ly_shopee === null && !isBlank(r[20])) e.xu_ly_shopee = r[20];
      if (e.ten_kho === null && !isBlank(r[25])) e.ten_kho = r[25];
    }
    return map;
  }

  function classifyKho(kenh, tenKho, tenShop, xuLy) {
    if (isBlank(kenh) || LOCAL_CHANNELS.has(kenh)) return 'Kho CR';
    if (kenh === 'Shopee') {
      const up = isBlank(tenKho) ? '' : String(tenKho).toUpperCase();
      if (up.includes('EGURU')) return 'Kho EGR';
      if (SPECIAL_SHOPEE_SHOPS.has(tenShop) && xuLy === 'Yes') return 'Kho Shopee';
      return 'Kho CR';
    }
    return 'Kho CR';
  }

  function buildDataset(XLSX, bkData, ctData, spData) {
    const bk = loadBangKe(sheetRows(XLSX, bkData));
    const ct = loadChiTiet(sheetRows(XLSX, ctData));
    const sp = loadShopee(sheetRows(XLSX, spData));
    let noMaDon = 0;
    const data = bk.rows.map((d) => {
      const c = ct.get(key(d.so_hd)) || { ma_don_san: null, has_manhinh: false };
      const s = (c.ma_don_san !== null && sp.get(key(c.ma_don_san))) || {};
      if (d.kenh === 'Shopee' && c.ma_don_san === null) noMaDon++;
      const shop = isBlank(s.ten_shop) ? null : s.ten_shop;
      return {
        ngay: d.ngay, gio: d.gio, so_hd: d.so_hd, trang_thai: d.trang_thai,
        ma_don_san: c.ma_don_san,
        ten_shop: shop === null ? null : (SHOP_DISPLAY_MAP[shop] || shop),
        tong: d.tong, khach_hang: d.khach_hang,
        manhinh: c.has_manhinh ? 'MANHINH' : 0,
        giao_ho: /giao hộ/i.test(str(d.ghi_chu)) ? 'Giao hộ' : '',
        kho: classifyKho(d.kenh, s.ten_kho, shop, s.xu_ly_shopee),
        kenh: d.kenh, nv: d.nv, ghi_chu: d.ghi_chu,
      };
    });
    return { data, nReturn: bk.nReturn, nComp: bk.nComp, before: bk.before, noMaDon };
  }

  // Các chỉ tiêu của sheet TÍNH THƯỞNG, tính giống hệt công thức Excel
  function summarize(data) {
    const sumIf = (f) => data.reduce((a, d) => a + (f(d) ? num(d.tong) : 0), 0);
    const cntIf = (f) => data.reduce((a, d) => a + (f(d) ? 1 : 0), 0);
    const sh = (kho) => (d) => ieq(d.kenh, 'Shopee') && ieq(d.kho, kho);
    const ch = (k) => (d) => ieq(d.kenh, k);
    const nonEcom = (d) => !ieq(d.kenh, 'Shopee') && !ieq(d.kenh, 'TikTok') && !ieq(d.kenh, 'Tiki');
    const gh = (d) => ieq(d.giao_ho, 'Giao hộ');
    const v = {};
    v[4] = sumIf(sh('Kho EGR')); v[5] = sumIf(sh('Kho Shopee')); v[6] = sumIf(sh('Kho CR'));
    v[3] = v[4] + v[5] + v[6];
    v[7] = sumIf(ch('Tiki')); v[8] = sumIf(ch('TikTok'));
    v[9] = v[8] + v[7] + v[6];
    v[10] = cntIf((d) => ieq(d.manhinh, 'MANHINH'));
    v[13] = cntIf(sh('Kho EGR')); v[14] = cntIf(sh('Kho Shopee')); v[15] = cntIf(sh('Kho CR'));
    v[12] = v[13] + v[14] + v[15];
    v[16] = cntIf(ch('Tiki')); v[17] = cntIf(ch('TikTok'));
    v[11] = v[12] + v[16] + v[17];
    v[20] = sumIf((d) => nonEcom(d) && !gh(d)); v[21] = sumIf((d) => nonEcom(d) && gh(d));
    v[19] = v[20] + v[21];
    v[23] = cntIf((d) => nonEcom(d) && !gh(d)); v[24] = cntIf((d) => nonEcom(d) && gh(d));
    v[22] = v[23] + v[24];
    v[18] = v[15] + v[16] + v[17] + v[23];
    const pivot = (kenh) => ['Kho CR', 'Kho EGR', 'Kho Shopee'].map((kho) => {
      const f = (d) => ieq(d.kenh, kenh) && ieq(d.kho, kho);
      return { label: kho, count: cntIf(f), sum: sumIf(f) };
    });
    return {
      v,
      shopee: pivot('Shopee'),
      tiktok: pivot('TikTok'),
      manhinh: [
        { label: 0, count: cntIf((d) => d.manhinh === 0), sum: sumIf((d) => d.manhinh === 0) },
        { label: 'MANHINH', count: v[10], sum: sumIf((d) => ieq(d.manhinh, 'MANHINH')) },
      ],
      duan: [
        { label: 'Giao hộ', sum: v[21], count: v[24] },
        { label: '(blank)', sum: v[20], count: v[23] },
      ],
    };
  }

  // ---------------------------- Ghi file Excel ----------------------------
  async function writeWorkbook(ExcelJS, data, sum, thang) {
    const wb = new ExcelJS.Workbook();
    const NAVY = 'FF1F4E78';
    const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
    const side = (c, style = 'thin') => ({ style, color: { argb: c } });
    const box = (c) => ({ left: side(c), right: side(c), top: side(c), bottom: side(c) });
    const BORDER = box('FF999999');
    const LIGHT = box('FFD0D0D0');
    const THICK = side(NAVY, 'medium');
    const font = (o = {}) => Object.assign({ name: 'Arial', size: 11 }, o);
    const outline = (ws, r1, r2, c1, c2) => {
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
        const cell = ws.getCell(r, c);
        const b = Object.assign({}, cell.border || {});
        if (c === c1) b.left = THICK;
        if (c === c2) b.right = THICK;
        if (r === r1) b.top = THICK;
        if (r === r2) b.bottom = THICK;
        cell.border = b;
      }
    };

    const tt = wb.addWorksheet('TÍNH THƯỞNG', { views: [{ showGridLines: false }] });
    const ws = wb.addWorksheet('DATA', { views: [{ state: 'frozen', ySplit: 7, showGridLines: false }] });

    // --- DATA ---
    ['Tổng Kho Nguyễn Vũ', '38 Võ Nguyên Giáp, P. Hưng Thạnh, Q. Cái Răng, TP. Cần Thơ', '02922244456',
      `DATA TỔNG HỢP TÍNH THƯỞNG KHO - ${thang}`].forEach((t, i) => {
      const c = ws.getCell(i + 1, 1); c.value = t; c.font = font({ bold: i === 3 });
    });
    const headers = ['Ngày', 'Giờ', 'Số hóa đơn', 'Trạng thái', 'MÃ ĐƠN SÀN', 'TÊN SHOP',
      'Tổng (1)=(2)+(3)+(4)-(5)-(16)', 'Khách hàng', 'MANHINH', 'GIAO HỘ', 'KHO',
      'Kênh bán hàng', 'NV bán hàng', 'Ghi chú'];
    const HR = 7, DS = 8, n = data.length, DE = DS + n - 1;
    headers.forEach((h, j) => {
      const c = ws.getCell(HR, j + 1);
      c.value = h; c.font = font({ bold: true, size: 10, color: { argb: 'FFFFFFFF' } });
      c.fill = fill(NAVY); c.border = BORDER;
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });
    const cv = (v) => (isBlank(v) ? null : v);
    data.forEach((d, i) => {
      const r = DS + i;
      const vals = [d.ngay, d.gio, d.so_hd, d.trang_thai, d.ma_don_san, d.ten_shop, d.tong,
        d.khach_hang, d.manhinh, d.giao_ho, d.kho, d.kenh, d.nv, d.ghi_chu];
      vals.forEach((v, j) => {
        const c = ws.getCell(r, j + 1);
        c.value = cv(v);
        if (j === 0) c.numFmt = 'dd/mm/yyyy hh:mm';
        else if (j === 1) c.numFmt = 'hh:mm:ss';
        else if (j === 6) { c.numFmt = '#,##0'; c.alignment = { horizontal: 'right' }; }
        c.font = font({ size: 10 }); c.border = LIGHT;
        if (i % 2 === 1) c.fill = fill('FFF2F6FC');
      });
    });
    [18, 12, 16, 14, 16, 16, 16, 16, 10, 10, 10, 14, 20, 30].forEach((w, j) => { ws.getColumn(j + 1).width = w; });
    if (n > 0) outline(ws, HR, DE, 1, headers.length);

    const R = (col) => `DATA!$${col}$${DS}:$${col}$${DE}`;
    const [G, I, J, K, L] = ['G', 'I', 'J', 'K', 'L'].map(R);
    const F = (formula, result) => ({ formula, result });
    const v = sum.v;

    // --- TÍNH THƯỞNG ---
    tt.mergeCells('A1:B1');
    tt.getCell('A1').value = `TÍNH THƯỞNG BỘ PHẬN KHO - ${thang}`;
    tt.getCell('A1').font = font({ bold: true, size: 14, color: { argb: NAVY } });
    tt.getRow(1).height = 24;
    [['A2', 'Chỉ tiêu'], ['B2', 'Ecom']].forEach(([a, t]) => {
      const c = tt.getCell(a); c.value = t; c.font = font({ bold: true, color: { argb: 'FFFFFFFF' } });
      c.fill = fill(NAVY); c.border = BORDER; c.alignment = { horizontal: 'center', vertical: 'middle' };
    });
    tt.getRow(2).height = 20;
    const NE = `(${L}<>"Shopee")*(${L}<>"TikTok")*(${L}<>"Tiki")`;
    const rows = [
      [3, 'Doanh số shopee', '=B4+B5+B6'],
      [4, 'EGURU', `SUMIFS(${G},${L},"Shopee",${K},"Kho EGR")`],
      [5, 'Xử lý bởi shopee', `SUMIFS(${G},${L},"Shopee",${K},"Kho Shopee")`],
      [6, 'Kho CT (Kho CR)', `SUMIFS(${G},${L},"Shopee",${K},"Kho CR")`],
      [7, 'Doanh số Tiki', `SUMIFS(${G},${L},"Tiki")`],
      [8, 'Doanh số TikTok', `SUMIFS(${G},${L},"TikTok")`],
      [9, 'Doanh số tính thưởng KHO TỔNG', 'B8+B7+B6'],
      [10, 'Số lượng đơn hàng màn hình', `COUNTIF(${I},"MANHINH")`],
      [11, 'Số lượng đơn hàng', 'B12+B16+B17'],
      [12, 'Số lượng đơn hàng Shopee', 'B13+B14+B15'],
      [13, 'EGURU', `COUNTIFS(${L},"Shopee",${K},"Kho EGR")`],
      [14, 'Xử lý bởi shopee', `COUNTIFS(${L},"Shopee",${K},"Kho Shopee")`],
      [15, 'Kho CT (Kho CR)', `COUNTIFS(${L},"Shopee",${K},"Kho CR")`],
      [16, 'Số lượng đơn hàng Tiki', `COUNTIFS(${L},"Tiki")`],
      [17, 'Số lượng đơn hàng Tiktok', `COUNTIFS(${L},"TikTok")`],
      [18, 'Số lượng đơn hàng kho CR tính thưởng', 'B15+B16+B17+B23'],
      [19, 'Doanh số Sỉ & Dự án', 'B20+B21'],
      [20, '- Tại kho CR', `SUMPRODUCT(${NE}*(${J}<>"Giao hộ")*(${G}))`],
      [21, 'Giao hộ', `SUMPRODUCT(${NE}*(${J}="Giao hộ")*(${G}))`],
      [22, 'Số đơn hàng Sỉ & Dự án', 'B23+B24'],
      [23, '- Tại kho CR', `SUMPRODUCT(${NE}*(${J}<>"Giao hộ")*1)`],
      [24, 'Giao hộ', `SUMPRODUCT(${NE}*(${J}="Giao hộ")*1)`],
    ];
    const isTotal = (l) => ['Doanh số shopee', 'tính thưởng KHO TỔNG', 'Số lượng đơn hàng', 'Doanh số Sỉ', 'Số đơn hàng Sỉ'].some((k) => l.includes(k));
    for (const [r, label, formula] of rows) {
      const inQty = r >= 10 && r <= 18;
      const tot = isTotal(label);
      const a = tt.getCell(r, 1), b = tt.getCell(r, 2);
      a.value = label; a.border = BORDER; a.alignment = { horizontal: 'left', indent: tot ? 0 : 1 };
      b.value = F(formula.replace(/^=/, ''), v[r]); b.border = BORDER;
      b.alignment = { horizontal: 'right' }; b.numFmt = '#,##0';
      a.font = b.font = font({ bold: inQty || tot });
      let f = null;
      if (r === 18) f = null;
      else if (inQty) f = tot ? 'FFDDEBF7' : 'FFEDF2FA';
      else if (r === 3 || r === 9) f = 'FFE2EFDA';
      else if (r === 19 || r === 22) f = 'FFFFF2CC';
      else if (r % 2 === 0) f = 'FFEDF2FA';
      if (f) { a.fill = fill(f); b.fill = fill(f); }
    }
    for (const c of [tt.getCell(18, 1), tt.getCell(18, 2)]) {
      c.font = font({ bold: true, size: 14, color: { argb: 'FFC00000' } }); c.fill = fill('FFFFC7CE');
    }
    tt.getRow(18).height = 26;
    outline(tt, 2, 24, 1, 2);
    tt.getColumn(1).width = 54; tt.getColumn(2).width = 22;

    // --- Sheet chi tiết ---
    const detail = (name, filterLabel, hdrs, items, sumCol = 3) => {
      const s = wb.addWorksheet(name, { views: [{ showGridLines: false }] });
      s.getCell('A1').value = 'Kênh bán hàng'; s.getCell('A1').font = font({ bold: true });
      s.getCell('B1').value = filterLabel; s.getCell('B1').font = font();
      hdrs.forEach((h, j) => {
        const c = s.getCell(3, j + 1); c.value = h;
        c.font = font({ bold: true, size: 10, color: { argb: 'FFFFFFFF' } });
        c.fill = fill(NAVY); c.border = BORDER; c.alignment = { horizontal: 'center' };
      });
      items.forEach((it, i) => {
        const r = 4 + i;
        it.forEach((val, j) => {
          const c = s.getCell(r, j + 1); c.value = val; c.border = BORDER;
          if (j + 1 === sumCol) c.numFmt = '#,##0';
        });
        if (i % 2 === 1) it.forEach((_, j) => { s.getCell(r, j + 1).fill = fill('FFEDF2FA'); });
      });
      const tr = 4 + items.length;
      s.getCell(tr, 1).value = 'Grand Total';
      for (let c = 1; c <= 3; c++) {
        const cell = s.getCell(tr, c);
        if (c > 1) {
          const col = String.fromCharCode(64 + c);
          const res = items.reduce((a, it) => a + it[c - 1].result, 0);
          cell.value = F(`SUM(${col}4:${col}${tr - 1})`, res);
          if (c === sumCol) cell.numFmt = '#,##0';
        }
        cell.font = font({ bold: true }); cell.border = BORDER; cell.fill = fill('FFFCE4D6');
        s.getColumn(c).width = 24;
      }
      outline(s, 3, tr, 1, 3);
    };
    const kho = (kenh, p) => p.map((x) => [x.label,
      F(`COUNTIFS(${L},"${kenh}",${K},"${x.label}")`, x.count),
      F(`SUMIFS(${G},${L},"${kenh}",${K},"${x.label}")`, x.sum)]);
    detail('SHOPEE', 'Shopee', ['KHO', 'Count of Số hóa đơn', 'Sum of Tổng'], kho('Shopee', sum.shopee));
    detail('TIKTOK', 'TikTok', ['KHO', 'Count of Số hóa đơn', 'Sum of Tổng'], kho('TikTok', sum.tiktok));
    const m = sum.manhinh;
    detail('MANHINH', '(Tất cả kênh)', ['MANHINH', 'Count of Số hóa đơn', 'Sum of Tổng'], [
      [0, F(`COUNTIF(${I},0)`, m[0].count), F(`SUMIF(${I},0,${G})`, m[0].sum)],
      ['MANHINH', F(`COUNTIF(${I},"MANHINH")`, m[1].count), F(`SUMIF(${I},"MANHINH",${G})`, m[1].sum)],
    ]);
    const NE2 = `(${L}<>"Shopee")*(${L}<>"TikTok")*(${L}<>"Tiki")`;
    const du = sum.duan;
    detail('Dự án&sỉ', '(Ngoài Ecom)', ['GIAO HỘ', 'Sum of Tổng', 'Count of Số hóa đơn'], [
      ['Giao hộ', F(`SUMPRODUCT(${NE2}*(${J}="Giao hộ")*(${G}))`, du[0].sum), F(`SUMPRODUCT(${NE2}*(${J}="Giao hộ"))`, du[0].count)],
      ['(blank)', F(`SUMPRODUCT(${NE2}*(${J}<>"Giao hộ")*(${G}))`, du[1].sum), F(`SUMPRODUCT(${NE2}*(${J}<>"Giao hộ"))`, du[1].count)],
    ], 2);
    wb.calcProperties = { fullCalcOnLoad: true };
    return wb.xlsx.writeBuffer();
  }

  const api = { buildDataset, summarize, writeWorkbook, SHOP_DISPLAY_MAP };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.TinhThuong = api;
})(typeof window !== 'undefined' ? window : globalThis);
