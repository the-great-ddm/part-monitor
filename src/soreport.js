/**
 * Daya-LAE Part Monitor — laporan Stock Opname siap cetak (ExcelJS): tabel ber-border, judul, kertas A4,
 * margin, judul kolom berulang di tiap halaman, nomor halaman, kolom tanda tangan.
 * Isi laporan dari so.reportSheets (fungsi murni); file ini hanya tampilan.
 * ExcelJS dimuat dari CDN hanya saat laporan diunduh.
 */
(function (root) {
  'use strict';
  const EXCELJS_URL = 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';

  const FONT = 'Calibri';
  const C = { line: 'FF9AA3AE', head: 'FFE4E9EF', title: 'FF1C2430', accent: 'FFC8102E', zebra: 'FFF7F9FB', total: 'FFEEF1F4', red: 'FFB42318', green: 'FF18794E' };
  const thin = { style: 'thin', color: { argb: C.line } };
  const box = { top: thin, left: thin, bottom: thin, right: thin };
  const FMT = {
    int: '#,##0', rp: '#,##0;[Red]-#,##0', pct: '0.00%;[Red]-0.00%',
    qtyInt: '#,##0;[Red]-#,##0', qtyDec: '#,##0.0#;[Red]-#,##0.0#',
  };

  let loading = null;
  function load() {
    if (root.ExcelJS) return Promise.resolve(root.ExcelJS);
    if (!loading) {
      loading = new Promise((resolve, reject) => {
        const s = root.document.createElement('script');
        s.src = EXCELJS_URL;
        s.onload = () => (root.ExcelJS ? resolve(root.ExcelJS) : reject(new Error('Pustaka Excel gagal dimuat')));
        s.onerror = () => { loading = null; reject(new Error('Pustaka Excel gagal dimuat. Periksa koneksi internet.')); };
        root.document.head.appendChild(s);
      });
    }
    return loading;
  }

  const colLetter = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };

  function page(ws, { landscape, title, headRow, cols }) {
    ws.pageSetup = {
      paperSize: 9, orientation: landscape ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
      horizontalCentered: true, margins: { left: 0.4, right: 0.4, top: 0.55, bottom: 0.6, header: 0.25, footer: 0.3 },
    };
    if (headRow) ws.pageSetup.printTitlesRow = `${headRow}:${headRow}`;
    ws.pageSetup.printArea = `A1:${colLetter(cols)}${ws.rowCount}`;
    ws.headerFooter = { oddFooter: `&L&8${title}&R&8Halaman &P dari &N`, evenFooter: `&L&8${title}&R&8Halaman &P dari &N` };
  }

  function titleBlock(ws, cols, title, sub) {
    ws.mergeCells(1, 1, 1, cols);
    const t = ws.getCell(1, 1);
    t.value = title; t.font = { name: FONT, size: 14, bold: true, color: { argb: C.title } }; t.alignment = { horizontal: 'center' };
    ws.mergeCells(2, 1, 2, cols);
    const s = ws.getCell(2, 1);
    s.value = sub; s.font = { name: FONT, size: 10, color: { argb: 'FF555F6B' } }; s.alignment = { horizontal: 'center' };
    ws.getRow(1).height = 22;
  }

  // ---------- Tabel (detail, list, rusak, penyesuaian) ----------
  function tableSheet(wb, sh, sub) {
    const n = sh.head.length;
    const ws = wb.addWorksheet(sh.name, { properties: { defaultRowHeight: 15 } });
    ws.columns = sh.head.map((_, i) => ({ width: (sh.cols[i] || 10) + 1 }));
    titleBlock(ws, n, sh.title, sub);
    let r = 4;
    if (sh.group) { // baris judul kelompok di atas kepala kolom
      for (const [a, b, label] of sh.group) {
        ws.mergeCells(r, a + 1, r, b + 1);
        const c = ws.getCell(r, a + 1);
        c.value = label; c.font = { name: FONT, bold: true, size: 9 }; c.alignment = { horizontal: 'center' };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.head } }; c.border = box;
      }
      r++;
    }
    const headRow = r;
    const hr = ws.getRow(r);
    sh.head.forEach((h, i) => {
      const c = hr.getCell(i + 1);
      c.value = h; c.font = { name: FONT, bold: true, size: 9 }; c.border = box;
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.head } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });
    hr.height = 30;
    // format qty: bilangan bulat bila semua bulat (Part), satu-dua desimal bila ada pecahan (Bahan)
    const fmtOf = sh.fmt.map((f, i) => {
      if (f !== 'qty') return f;
      const dec = sh.rows.some((row) => typeof row[i] === 'number' && !Number.isInteger(row[i])) || (sh.total && typeof sh.total[i] === 'number' && !Number.isInteger(sh.total[i]));
      return dec ? 'qtyDec' : 'qtyInt';
    });
    sh.rows.forEach((row, k) => {
      const wr = ws.getRow(headRow + 1 + k);
      row.forEach((v, i) => {
        const c = wr.getCell(i + 1);
        c.value = v === '' ? null : v;
        c.border = box;
        c.font = { name: FONT, size: 9 };
        const f = fmtOf[i];
        if (FMT[f]) c.numFmt = FMT[f];
        c.alignment = { vertical: 'top', horizontal: f === 'c' || f === 'int' ? 'center' : FMT[f] ? 'right' : 'left', wrapText: f === 't' && (sh.cols[i] || 10) >= 25 };
        if (k % 2 === 1) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.zebra } };
      });
    });
    if (!sh.rows.length) {
      ws.mergeCells(headRow + 1, 1, headRow + 1, n);
      const c = ws.getCell(headRow + 1, 1);
      c.value = 'Tidak ada data.'; c.alignment = { horizontal: 'center' }; c.font = { name: FONT, italic: true, size: 9 }; c.border = box;
    }
    if (sh.total && sh.rows.length) {
      const tr = ws.getRow(headRow + 1 + sh.rows.length);
      sh.total.forEach((v, i) => {
        const c = tr.getCell(i + 1);
        c.value = v; c.border = { ...box, top: { style: 'medium', color: { argb: 'FF5F6B7A' } } };
        c.font = { name: FONT, size: 9, bold: true };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.total } };
        if (FMT[fmtOf[i]] && typeof v === 'number') { c.numFmt = FMT[fmtOf[i]]; c.alignment = { horizontal: 'right' }; }
      });
    }
    ws.views = [{ state: 'frozen', ySplit: headRow, xSplit: 3, showGridLines: false }];
    if (sh.rows.length) ws.autoFilter = { from: { row: headRow, column: 1 }, to: { row: headRow, column: n } };
    page(ws, { landscape: true, title: `${sh.title} — ${sub}`, headRow, cols: n });
  }

  // ---------- Berita Acara ----------
  function baSheet(wb, sh) {
    const ws = wb.addWorksheet(sh.name, { properties: { defaultRowHeight: 16 } });
    const W = [24, 12, 15, 10, 20, 10];
    ws.columns = W.map((width) => ({ width }));
    const N = W.length, s = sh.s, info = sh.info;
    const font = (o = {}) => ({ name: FONT, size: 10, ...o });
    ws.mergeCells(1, 1, 1, N);
    Object.assign(ws.getCell(1, 1), { value: info.title, font: font({ size: 15, bold: true }), alignment: { horizontal: 'center' } });
    ws.getRow(1).height = 24;
    ws.mergeCells(2, 1, 2, N);
    Object.assign(ws.getCell(2, 1), { value: info.unit, font: font({ color: { argb: 'FF555F6B' } }), alignment: { horizontal: 'center' } });
    // garis bawah judul
    for (let c = 1; c <= N; c++) ws.getCell(2, c).border = { bottom: { style: 'medium', color: { argb: C.title } } };

    const rowsInfo = [['Hari / Tanggal', info.hari], ['Stock Taking', info.stockTaking], ['Sales Operation', info.unit], ['Gudang / Wilayah', info.wilayah]];
    rowsInfo.forEach(([k, v], i) => {
      const r = 4 + i;
      ws.getCell(r, 1).value = k; ws.getCell(r, 1).font = font();
      ws.mergeCells(r, 2, r, N);
      ws.getCell(r, 2).value = ': ' + (v || ''); ws.getCell(r, 2).font = font({ bold: true });
    });
    ws.getCell(9, 1).value = 'Dengan hasil akhir sebagai berikut:'; ws.getCell(9, 1).font = font({ italic: true });

    const head = ['Uraian', 'Jumlah Item', 'Quantity', '% Qty', 'Amount (Rp, inc PPN)', '% Amount'];
    const H = 10;
    head.forEach((h, i) => {
      const c = ws.getCell(H, i + 1);
      Object.assign(c, { value: h, font: font({ bold: true, size: 9 }), border: box, alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
        fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: C.head } } });
    });
    ws.getRow(H).height = 28;
    const pct = (x) => (s.qty ? x / s.qty : 0), pctA = (x) => (s.amount ? x / s.amount : 0);
    const dec = !Number.isInteger(s.qty) || !Number.isInteger(s.plusQty) || !Number.isInteger(s.minusQty);
    const qf = dec ? FMT.qtyDec : FMT.qtyInt;
    const body = [
      ['Saldo Awal', s.lines, s.qty, null, s.amount, null, {}],
      ['Selisih (+)', s.plusLines, s.plusQty, pct(s.plusQty), s.plusAmount, pctA(s.plusAmount), { color: C.green }],
      ['Selisih (−)', s.minusLines, s.minusQty, pct(s.minusQty), s.minusAmount, pctA(s.minusAmount), { color: C.red }],
      ['Saldo Akhir', s.lines + s.extra, s.endQty, null, s.endAmount, null, { bold: true }],
      ['Selisih Bersih', s.plusLines + s.minusLines, s.netQty, s.netPct, s.plusAmount + s.minusAmount, pctA(s.plusAmount + s.minusAmount), { bold: true }],
    ];
    body.forEach((row, k) => {
      const r = H + 1 + k;
      const st = row[6];
      row.slice(0, 6).forEach((v, i) => {
        const c = ws.getCell(r, i + 1);
        c.value = v; c.border = box;
        c.font = font({ size: 10, bold: !!st.bold || i === 0, color: st.color && i > 0 ? { argb: st.color } : undefined });
        c.numFmt = i === 1 ? FMT.int : i === 2 ? qf : i === 3 || i === 5 ? FMT.pct : i === 4 ? FMT.rp : undefined;
        c.alignment = { horizontal: i === 0 ? 'left' : 'right', vertical: 'middle' };
        if (k >= 3) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.total } };
      });
      ws.getRow(r).height = 18;
    });
    let r = H + body.length + 2;
    if (s.extra) { ws.getCell(r, 1).value = `Termasuk ${s.extra} item ditemukan fisik tetapi tidak ada di stok sistem.`; ws.getCell(r, 1).font = font({ size: 9, italic: true }); r++; }
    if (s.pending) {
      ws.mergeCells(r, 1, r, N);
      Object.assign(ws.getCell(r, 1), { value: `PERHATIAN: ${s.pending} baris belum selesai dihitung/diputuskan (dianggap tanpa selisih).`, font: font({ bold: true, color: { argb: C.red } }) });
      r++;
    }
    r++;
    ws.getCell(r, 1).value = 'Catatan:'; ws.getCell(r, 1).font = font({ bold: true });
    r++;
    const noteRows = 6;
    ws.mergeCells(r, 1, r + noteRows - 1, N);
    Object.assign(ws.getCell(r, 1), { value: sh.note || '', font: font(), alignment: { vertical: 'top', horizontal: 'left', wrapText: true } });
    for (let i = 0; i < noteRows; i++) for (let c = 1; c <= N; c++) ws.getCell(r + i, c).border = box;
    r += noteRows + 2;

    // tanda tangan: 3 kotak (A:B, C:D, E:F)
    const blocks = [[1, 2, 'Dibuat oleh', sh.signers.made, sh.signers.made_title || 'Pelaksana ST/ADH'],
      [3, 4, 'Mengetahui', sh.signers.known, sh.signers.known_title || 'SOM'],
      [5, 6, 'Menyetujui', sh.signers.approved, sh.signers.approved_title || 'Kepala Cabang']];
    for (const [a, b, label, name, title] of blocks) {
      const cells = [[r, label, font({ bold: true }), 18], [r + 1, '', font(), 58], [r + 2, name || '', font({ bold: true, underline: true }), 18], [r + 3, title, font({ size: 9 }), 16]];
      for (const [rr, v, f, h] of cells) {
        if (b > a) ws.mergeCells(rr, a, rr, b);
        const c = ws.getCell(rr, a);
        Object.assign(c, { value: v, font: f, alignment: { horizontal: 'center', vertical: rr === r + 1 ? 'bottom' : 'middle' } });
        for (let cc = a; cc <= b; cc++) {
          ws.getCell(rr, cc).border = { left: cc === a ? thin : undefined, right: cc === b ? thin : undefined,
            top: rr === r || rr === r + 2 ? thin : undefined, bottom: rr === r || rr === r + 3 ? thin : undefined };
        }
        ws.getRow(rr).height = h;
      }
    }
    ws.views = [{ showGridLines: false }];
    page(ws, { landscape: false, title: info.title, cols: N });
  }

  /** sheets dari so.reportSheets → Blob .xlsx siap cetak */
  async function build(sheets, meta = {}) {
    const ExcelJS = await load();
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Daya-LAE Part Monitor';
    wb.created = new Date();
    const tanggal = String(meta.date || '').split('-').reverse().join('-');
    const sub = [meta.unit, tanggal && 'Stock Opname ' + tanggal].filter(Boolean).join(' · ');
    for (const sh of sheets) {
      if (sh.kind === 'ba') baSheet(wb, sh);
      else if (sh.kind === 'table') tableSheet(wb, sh, sub);
    }
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  root.LAEPart = Object.assign(root.LAEPart || {}, { soReport: { build, load, EXCELJS_URL } });
})(window);
