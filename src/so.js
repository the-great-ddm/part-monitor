/**
 * Daya-LAE Part Monitor — Stock Opname (fungsi murni, tanpa DOM/fetch).
 *
 * Alur: sesi dibuat dari RptStockStatus (saldo awal dibekukan) → baris per item per SLOC/bin, dikelompokkan ke AREA
 * (rak A1, B1, …, Lantai 2, SOP, Display, Gudang Bahan, DMS, DPS Langkat) dan diurutkan per lokasi →
 * beberapa petugas menghitung (hitungan disimpan apa adanya, siapa & kapan) → konsolidasi menentukan qty fisik
 * per baris → Berita Acara + detail seperti laporan SO manual (Opname Part Bahan Warehouse Medan).
 *
 * Aturan qty fisik satu baris (consolidate):
 *   1. qty final dari Kepala Gudang (keputusan) bila ada;
 *   2. bila diminta hitung ulang: hitungan terakhir SETELAH permintaan itu;
 *   3. bila semua petugas (hitungan terakhir masing-masing) sama: angka itu;
 *   4. bila berbeda: KONFLIK, menunggu keputusan.
 * Nilai memakai UNIT PRICE + PPN (bawaan 11%), seperti laporan manual.
 */
(function (root) {
  'use strict';

  const AREAS = [
    ['RAK-A1', 'Rak A1'], ['RAK-A2', 'Rak A2'], ['RAK-B1', 'Rak B1'], ['RAK-B2', 'Rak B2'], ['RAK-C1', 'Rak C1'], ['RAK-C2', 'Rak C2'],
    ['RAK-D1', 'Rak D1'], ['RAK-D2', 'Rak D2'], ['LT2', 'Lantai 2 (DUS / GUD-LT)'], ['SOP', 'SOP'], ['DISPLAY', 'Display'],
    ['LAIN', 'Lain-lain / tanpa bin'], ['BAHAN', 'Gudang Bahan (3000)'], ['DMS', 'DMS (5101)'], ['DPS', 'DPS Langkat (5102)'],
  ];
  const AREA_LABEL = Object.fromEntries(AREAS);
  const AREA_RANK = Object.fromEntries(AREAS.map(([k], i) => [k, i]));
  const areaLabel = (k) => AREA_LABEL[k] || (String(k).startsWith('RAK-') ? 'Rak ' + k.slice(4) : k);
  const areaRank = (k) => (k in AREA_RANK ? AREA_RANK[k] : String(k).startsWith('RAK-') ? 7.5 : 50);

  /** Area dari SLOC + Storage Bin. */
  function areaOf(sloc, bin) {
    const s = String(sloc || '').trim();
    if (s === '5101') return 'DMS';
    if (s === '5102') return 'DPS';
    if (s === '3000') return 'BAHAN';
    const b = String(bin || '').trim().toUpperCase();
    if (/LT\s*2|-\s*LT\b|^GUD/.test(b)) return 'LT2';
    const m = b.match(/^([A-Z]\d)[A-Z]?(-|\+|$)/);
    if (m) return 'RAK-' + m[1];
    if (/^SOP/.test(b)) return 'SOP';
    if (/^DISPLAY/.test(b)) return 'DISPLAY';
    return 'LAIN';
  }

  /** Bandingkan lokasi secara alami: B1A-02-04 < B1A-02-10 < B1A-10-01. Bin kosong di akhir. */
  function compareBin(a, b) {
    const A = String(a || '').trim().toUpperCase(), B = String(b || '').trim().toUpperCase();
    if (!A || !B) return A ? -1 : B ? 1 : 0;
    const ta = A.match(/\d+|\D+/g), tb = B.match(/\d+|\D+/g);
    for (let i = 0; i < Math.min(ta.length, tb.length); i++) {
      const x = ta[i], y = tb[i];
      const nx = /^\d/.test(x), ny = /^\d/.test(y);
      if (nx && ny) { if (Number(x) !== Number(y)) return Number(x) - Number(y); }
      else if (x !== y) return x < y ? -1 : 1;
    }
    return ta.length - tb.length;
  }

  const sortLines = (lines) => lines.slice().sort((a, b) => areaRank(a.area) - areaRank(b.area) || compareBin(a.bin, b.bin)
    || a.item_code.localeCompare(b.item_code) || String(a.sloc).localeCompare(String(b.sloc)));

  /**
   * Baris SO dari hasil parser Stock Status (import.js). Satu baris per item per SLOC (seperti laporan ADMS).
   * → [{ line_id, item_code, item_name, category, plant, sloc, bin, area, unit_price, qty_bin, system_qty, product_class }]
   */
  function linesFromStock({ stockPart, stockBahan }) {
    const out = [];
    const add = (rep, category) => {
      for (const r of (rep && rep.rows) || []) {
        out.push({
          line_id: '', item_code: r.item_code, item_name: r.item_name, category, plant: r.plant || '', sloc: String(r.warehouse || ''),
          bin: String(r.bin ?? '').trim(), area: areaOf(r.warehouse, r.bin), unit_price: Number(r.unit_price) || 0,
          qty_bin: Number(r.qty_bin) || 0, system_qty: Number(r.stock) || 0, product_class: r.product_class || '', extra_by: '',
        });
      }
    };
    add(stockPart, 'PART');
    add(stockBahan, 'BAHAN');
    const sorted = sortLines(out);
    sorted.forEach((l, i) => { l.line_id = 'L' + String(i + 1).padStart(4, '0'); });
    return sorted;
  }

  const r4 = (x) => Math.round(x * 1e4) / 1e4;
  const num = (v) => (v === '' || v == null || !Number.isFinite(Number(v)) ? null : Number(v));

  /**
   * Gabungkan hitungan para petugas → status & qty fisik per baris.
   * counts: [{ line_id, counter, qty, damaged, expired, pack_damaged, note, at }]
   * finals: [{ line_id, final_qty, recount, note, by, at }] — yang terakhir per baris berlaku
   * → [{ ...line, counts: [hitungan terakhir per petugas], physical, diff, status, note, damaged, expired, pack_damaged, recount }]
   *   status: BELUM | COCOK | SELISIH | KONFLIK | ULANG (menunggu hitung ulang)
   */
  function consolidate(lines, counts = [], finals = []) {
    const byLine = {};
    for (const c of counts) if (num(c.qty) != null) (byLine[c.line_id] ||= []).push(c); // tanpa qty = belum dihitung
    const fin = {};
    for (const f of finals.slice().sort((a, b) => String(a.at).localeCompare(String(b.at)))) fin[f.line_id] = f;
    return lines.map((l) => {
      const all = (byLine[l.line_id] || []).slice().sort((a, b) => String(a.at).localeCompare(String(b.at)));
      const latest = {};
      for (const c of all) latest[String(c.counter).trim().toUpperCase()] = c;
      const per = Object.values(latest);
      const f = fin[l.line_id];
      let physical = null, status = 'BELUM', src = null;
      if (f && num(f.final_qty) != null) { physical = num(f.final_qty); src = f; status = 'FINAL'; }
      else if (f && String(f.recount).toUpperCase() === 'TRUE' || (f && f.recount === true)) {
        const after = all.filter((c) => String(c.at) > String(f.at));
        if (after.length) { src = after[after.length - 1]; physical = num(src.qty); status = 'HITUNG'; } else status = 'ULANG';
      } else if (per.length) {
        const qs = new Set(per.map((c) => num(c.qty)));
        if (qs.size === 1) { src = per[per.length - 1]; physical = num(src.qty); status = 'HITUNG'; } else status = 'KONFLIK';
      }
      if (status === 'HITUNG' || status === 'FINAL') status = r4(physical - l.system_qty) === 0 ? 'COCOK' : 'SELISIH';
      const last = per.length ? per[per.length - 1] : null;
      const cond = src && src.counter ? src : last || {};
      const notes = [...new Set([...per.map((c) => String(c.note || '').trim()), f && String(f.note || '').trim()].filter(Boolean))];
      return {
        ...l, counts: per, physical, diff: physical == null ? null : r4(physical - l.system_qty), status,
        recount: !!(f && (f.recount === true || String(f.recount).toUpperCase() === 'TRUE') && num(f.final_qty) == null),
        damaged: num(cond.damaged) || 0, expired: num(cond.expired) || 0, pack_damaged: num(cond.pack_damaged) || 0,
        note: notes.join('; '), final: f || null,
      };
    });
  }

  /** Harga + PPN per satuan (tanpa pembulatan; nilai dibulatkan saat dikali qty, seperti laporan manual). */
  const pricePpn = (l, ppn = 11) => (Number(l.unit_price) || 0) * (1 + ppn / 100);

  /** Ringkasan Berita Acara satu kategori (PART/BAHAN). Baris yang belum punya qty fisik dihitung tanpa selisih. */
  function baSummary(rows, category, ppn = 11) {
    const list = rows.filter((r) => r.category === category);
    const sys = list.filter((r) => !r.extra_by);
    const s = { lines: sys.length, extra: list.length - sys.length, qty: 0, amount: 0, plusQty: 0, plusAmount: 0, plusLines: 0,
      minusQty: 0, minusAmount: 0, minusLines: 0, pending: 0 };
    for (const r of list) {
      const p = pricePpn(r, ppn);
      if (!r.extra_by) { s.qty += r.system_qty; s.amount += Math.round(r.system_qty * p); }
      if (r.diff == null) { if (!['COCOK', 'SELISIH'].includes(r.status)) s.pending++; continue; }
      if (r.diff > 0) { s.plusQty += r.diff; s.plusAmount += Math.round(r.diff * p); s.plusLines++; }
      if (r.diff < 0) { s.minusQty += r.diff; s.minusAmount += Math.round(r.diff * p); s.minusLines++; }
    }
    for (const k of ['qty', 'plusQty', 'minusQty']) s[k] = r4(s[k]);
    s.endQty = r4(s.qty + s.plusQty + s.minusQty);
    s.endAmount = s.amount + s.plusAmount + s.minusAmount;
    s.netQty = r4(s.plusQty + s.minusQty);
    const pct = (x) => (s.qty ? x / s.qty : 0);
    s.plusPct = pct(s.plusQty); s.minusPct = pct(s.minusQty); s.netPct = pct(s.netQty);
    return s;
  }

  /** Progres per area: total baris, sudah punya qty fisik, selisih, konflik, menunggu hitung ulang, petugas yang menghitung. */
  function progress(rows) {
    const out = {};
    for (const r of rows) {
      const a = (out[r.area] ||= { area: r.area, label: areaLabel(r.area), total: 0, done: 0, diff: 0, conflict: 0, recount: 0, counters: new Set() });
      a.total++;
      if (r.status === 'COCOK' || r.status === 'SELISIH') a.done++;
      if (r.status === 'SELISIH') a.diff++;
      if (r.status === 'KONFLIK') a.conflict++;
      if (r.status === 'ULANG') a.recount++;
      for (const c of r.counts) a.counters.add(c.counter);
    }
    return Object.values(out).sort((a, b) => areaRank(a.area) - areaRank(b.area)).map((a) => ({ ...a, counters: [...a.counters] }));
  }

  const HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', "Jum'at", 'Sabtu'];
  const BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const tanggalPanjang = (iso) => {
    const [y, m, d] = String(iso).split('-').map(Number);
    const dt = new Date(Date.UTC(y, m - 1, d));
    return `${HARI[dt.getUTCDay()]}, Tanggal : ${d} ${BULAN[m - 1]} ${y}`;
  };

  /**
   * Isi laporan, format mengikuti laporan SO manual. Tiap sheet:
   *   aoa  — array baris (cadangan polos untuk XLSX.utils.aoa_to_sheet)
   *   kind — 'ba' (Berita Acara: s, info, note, signers) | 'table' (title, head, rows, fmt per kolom, total, group)
   * Tampilan siap cetak (border, margin, judul berulang) dibuat src/soreport.js dari data ini.
   * meta: { date, unit, ppn, signers: { made, made_title, known, known_title, approved, approved_title }, note_part, note_bahan }
   */
  function reportSheets(rows, meta = {}) {
    const ppn = num(meta.ppn) ?? 11;
    const sg = meta.signers || {};
    const sheets = [];
    const ba = (cat) => {
      const s = baSummary(rows, cat, ppn);
      const title = cat === 'PART' ? 'BERITA  ACARA  OPNAME SPARE PART' : 'BERITA  ACARA  OPNAME BAHAN';
      const note = String((cat === 'PART' ? meta.note_part : meta.note_bahan) || '').split('\n');
      const aoa = [
        [title], [], [],
        ['Pada Hari ini ', null, ': ' + tanggalPanjang(meta.date)],
        ['Stock Taking ', null, ': ' + (cat === 'PART' ? 'Part' : 'Bahan') + ' DDM'],
        ['Sales Operation', null, ': ' + (meta.unit || '')],
        ['Gudang/Wilayah', null, ': ' + (cat === 'PART' ? 'Part' : 'Bahan')],
        [], [], ['Dengan Hasil Akhir sbb:'], [],
        [null, 'Saldo Awal', 'Quantity   :', s.qty, `(terdiri dari ${s.lines} item)`],
        [null, null, 'Amount     :', s.amount],
        [null, 'Selisih +', 'Quantity   :', s.plusQty, `(${s.plusLines} item)`, '% (Item)       :', s.plusPct],
        [null, null, 'Amount     :', s.plusAmount, null, '% (Amount)  :', s.amount ? s.plusAmount / s.amount : 0],
        [null, 'Selisih -', 'Quantity   :', s.minusQty, `(${s.minusLines} item)`, '% (Item)       :', s.minusPct],
        [null, null, 'Amount     :', s.minusAmount, null, '% (Amount)  :', s.amount ? s.minusAmount / s.amount : 0],
        [null, 'Saldo Akhir', 'Quantity   :', s.endQty],
        [null, null, 'Amount     :', s.endAmount],
        [null, 'Jumlah Qty                   :', null, s.qty],
        [null, 'Jumlah Selisih Qty        :', null, s.netQty],
        [null, 'Persentase Selisih Qty  :', null, s.netPct],
        [], ['Catatan :'], ...note.map((t) => [t]),
      ];
      if (s.pending) aoa.push([`PERHATIAN: ${s.pending} baris belum selesai dihitung/diputuskan (dianggap tanpa selisih).`]);
      aoa.push([], [], [null, 'Dibuat Oleh', null, 'Mengetahui', null, 'Menyetujui'], [], [], [], [],
        [null, sg.made || '', null, sg.known || '', null, sg.approved || ''],
        [null, sg.made_title || 'Pelaksana  ST/ADH', null, sg.known_title || 'SOM', null, sg.approved_title || 'Kepala Cabang']);
      sheets.push({ name: cat === 'PART' ? 'BA Part' : 'BA Bahan', aoa, cols: [14, 16, 14, 16, 22, 16, 10], pct: [[13, 6], [14, 6], [15, 6], [16, 6], [21, 3]],
        kind: 'ba', cat, s, signers: sg, note: note.join('\n').trim(),
        info: { title: title.replace(/\s+/g, ' '), hari: tanggalPanjang(meta.date).replace(', Tanggal :', ','), stockTaking: (cat === 'PART' ? 'Part' : 'Bahan') + ' DDM',
          unit: meta.unit || '', wilayah: cat === 'PART' ? 'Part' : 'Bahan' } });
    };
    ba('BAHAN');
    ba('PART');

    const head = ['NO', 'MATERIAL NO', 'MATERIAL DESCRIPTION', 'PLANT', 'SLOC', 'STORAGE BIN', 'UNIT PRICE', 'UNIT PRICE +PPN', 'CURR.',
      'QTY. BIN.', 'UNR. QTY.', 'PRODUCT CLASS', 'Data Opname', 'Deviasi', 'Keterangan', 'Nilai Stock + PPN', 'Nilai Stock Selisih Inc PPN', 'Dihitung oleh', 'Status'];
    const detail = (cat, name) => {
      const list = rows.filter((r) => r.category === cat);
      const sys = list.filter((r) => !r.extra_by), extra = list.filter((r) => r.extra_by);
      const line = (r, i) => {
        const p = pricePpn(r, ppn);
        const note = [r.note, r.extra_by ? 'Tidak ada di stok sistem' : ''].filter(Boolean).join('; ');
        return [i + 1, r.item_code, r.item_name, r.plant || '3401', r.sloc, r.bin, r.unit_price, Math.round(p), 'IDR', r.qty_bin, r.system_qty, r.product_class,
          r.physical, r.diff, note, Math.round(r.system_qty * p), r.diff == null ? null : Math.round(r.diff * p),
          r.counts.map((c) => c.counter).join(', '), STATUS_LABEL[r.status] || r.status];
      };
      const body = [...sys, ...extra].map(line);
      const sum = (c) => body.reduce((a, r) => a + (Number(r[c]) || 0), 0);
      sheets.push({ name, aoa: [head, ...body], cols: [5, 20, 32, 6, 6, 13, 11, 11, 5, 7, 8, 7, 9, 8, 30, 14, 14, 16, 12],
        kind: 'table', title: 'DETAIL OPNAME ' + (cat === 'PART' ? 'SPARE PART' : 'BAHAN'), head, rows: body,
        fmt: ['int', 't', 't', 'c', 'c', 't', 'rp', 'rp', 'c', 'qty', 'qty', 'c', 'qty', 'qty', 't', 'rp', 'rp', 't', 't'],
        total: [null, null, 'TOTAL', null, null, null, null, null, null, sum(9), sum(10), null, sum(12), sum(13), null, sum(15), sum(16), null, null] });
    };
    detail('PART', 'Part');
    detail('BAHAN', 'Bahan');

    const lt2 = rows.filter((r) => r.area === 'LT2');
    const lt2Head = ['NO', 'MATERIAL NO', 'MATERIAL DESCRIPTION', 'PLANT', 'SLOC', 'STORAGE BIN', 'UNIT PRICE', 'UNIT PRICE +PPN', 'CURR.', 'QTY. BIN.', 'Data Opname'];
    const lt2Rows = lt2.map((r, i) => [i + 1, r.item_code, r.item_name, r.plant || '3401', r.sloc, r.bin, r.unit_price, Math.round(pricePpn(r, ppn)), 'IDR', r.qty_bin, r.physical]);
    sheets.push({ name: 'List Part gd lt2', aoa: [lt2Head, ...lt2Rows], cols: [5, 20, 32, 6, 6, 14, 11, 11, 5, 7, 9],
      kind: 'table', title: 'LIST PART GUDANG LANTAI 2', head: lt2Head, rows: lt2Rows, fmt: ['int', 't', 't', 'c', 'c', 't', 'rp', 'rp', 'c', 'qty', 'qty'] });

    const bad = rows.filter((r) => r.damaged > 0 || r.expired > 0 || r.pack_damaged > 0);
    let tJual = 0, tDpp = 0;
    const badRows = bad.map((r, i) => {
      const qty = Math.max(r.damaged, r.expired, r.pack_damaged);
      const jual = Math.round(qty * pricePpn(r, ppn)), dpp = Math.round(qty * r.unit_price);
      tJual += jual; tDpp += dpp;
      return [i + 1, r.item_code, r.item_name, r.category === 'PART' ? 'Part' : 'Bahan', r.plant || '3401', r.sloc, r.bin, r.unit_price, Math.round(pricePpn(r, ppn)),
        r.physical ?? r.system_qty, qty, r.expired, r.pack_damaged, r.note, jual, dpp];
    });
    const badHead = ['NO', 'MATERIAL NO', 'MATERIAL DESCRIPTION', 'Type Part', 'PLANT', 'SLOC', 'STORAGE BIN', 'UNIT PRICE', 'UNIT PRICE +PPN', 'QTY.', 'Total Damage', 'Expired', 'Kemasan Rusak',
      'Keterangan', 'VS Harga Jual', 'VS Harga DPP (Jual)'];
    const badTotal = [null, null, null, null, null, null, null, null, null, null, null, null, null, 'Total', tJual, tDpp];
    sheets.push({ name: 'Rusak & Kadaluarsa', aoa: [
      [null, null, null, null, null, null, null, null, null, null, 'Kondisi Rusak', null, null, null, 'Potensi Lost'], badHead, ...badRows, badTotal],
    cols: [5, 20, 30, 8, 6, 6, 12, 11, 11, 8, 9, 8, 9, 30, 13, 13],
    kind: 'table', title: 'DAFTAR BARANG RUSAK & KADALUARSA', head: badHead, rows: badRows, total: badTotal,
    group: [[10, 12, 'Kondisi Rusak'], [14, 15, 'Potensi Lost']],
    fmt: ['int', 't', 't', 'c', 'c', 'c', 't', 'rp', 'rp', 'qty', 'qty', 'qty', 'qty', 't', 'rp', 'rp'] });

    const adj = rows.filter((r) => r.diff != null && r.diff !== 0);
    const adjHead = ['NO', 'MATERIAL NO', 'MATERIAL DESCRIPTION', 'SLOC', 'STORAGE BIN', 'Qty Sistem', 'Qty Fisik', 'Selisih', 'Arah', 'Nilai Selisih Inc PPN', 'Keterangan'];
    const adjRows = adj.map((r, i) => [i + 1, r.item_code, r.item_name, r.sloc, r.bin, r.system_qty, r.physical, r.diff, r.diff > 0 ? 'Tambah' : 'Kurang', Math.round(r.diff * pricePpn(r, ppn)), r.note]);
    sheets.push({ name: 'Penyesuaian ADMS', aoa: [adjHead, ...adjRows], cols: [5, 20, 32, 6, 13, 10, 10, 9, 8, 15, 30],
      kind: 'table', title: 'DAFTAR PENYESUAIAN STOK DI ADMS', head: adjHead, rows: adjRows,
      fmt: ['int', 't', 't', 'c', 't', 'qty', 'qty', 'qty', 'c', 'rp', 't'],
      total: [null, null, 'TOTAL', null, null, null, null, adjRows.reduce((a, r) => a + r[7], 0), null, adjRows.reduce((a, r) => a + r[9], 0), null] });
    return sheets;
  }

  const STATUS_LABEL = { BELUM: 'Belum dihitung', COCOK: 'Cocok', SELISIH: 'Selisih', KONFLIK: 'Beda hitungan', ULANG: 'Hitung ulang' };

  // ---- baris Sheets (sama dengan SO_*_COLS di apps-script/Code.gs) ----
  const LINE_COLS = ['session_id', 'line_id', 'item_code', 'item_name', 'category', 'plant', 'sloc', 'bin', 'area', 'unit_price', 'qty_bin', 'system_qty', 'product_class', 'extra_by'];
  const COUNT_COLS = ['session_id', 'line_id', 'counter', 'qty', 'damaged', 'expired', 'pack_damaged', 'note', 'at'];
  const FINAL_COLS = ['session_id', 'line_id', 'final_qty', 'recount', 'note', 'by', 'at'];
  const NUM_LINE = ['unit_price', 'qty_bin', 'system_qty'];

  /** Rapikan baris dari server (angka jadi Number, teks di-trim). */
  function normLines(rows) {
    return (rows || []).map((r) => {
      const o = {};
      for (const c of LINE_COLS) o[c] = NUM_LINE.includes(c) ? Number(r[c]) || 0 : String(r[c] ?? '').trim();
      o.item_code = o.item_code.toUpperCase();
      if (!o.area) o.area = areaOf(o.sloc, o.bin);
      return o;
    });
  }
  const normCounts = (rows) => (rows || []).map((r) => ({ ...r, line_id: String(r.line_id), counter: String(r.counter || '').trim(), qty: num(r.qty),
    damaged: num(r.damaged) || 0, expired: num(r.expired) || 0, pack_damaged: num(r.pack_damaged) || 0, note: String(r.note || ''), at: String(r.at || '') }));

  const api = { AREAS, areaOf, areaLabel, areaRank, compareBin, sortLines, linesFromStock, consolidate, pricePpn, baSummary, progress, reportSheets,
    tanggalPanjang, STATUS_LABEL, LINE_COLS, COUNT_COLS, FINAL_COLS, normLines, normCounts };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.LAEPart = Object.assign(root.LAEPart || {}, { so: api });
})(typeof window !== 'undefined' ? window : globalThis);
