/**
 * Daya-LAE Part Monitor — menu "Stock Opname".
 *   Tab Hitung      : petugas (HP) memilih area, menghitung urut lokasi, kondisi & keterangan. Disimpan dulu di HP, dikirim ke server.
 *   Tab Konsolidasi : Kepala Gudang — progres per area, pembagian petugas, selisih / beda hitungan / hitung ulang, qty final,
 *                     data Berita Acara, unduh laporan Excel (format SO manual), tutup sesi.
 * Logika ada di so.js; file ini hanya tampilan & sinkronisasi.
 */
(function (root) {
  'use strict';
  const L = root.LAEPart;
  const S = L.so;
  const U = L.ui;
  const doc = root.document;
  const $ = (id) => doc.getElementById(id);
  const { esc, num, rp, tgl } = U.fmt;
  const ME_KEY = 'laepart.so.me', Q_KEY = 'laepart.so.queue', META_KEY = 'laepart.so.meta';

  const st = {
    tab: 'count', data: null, rows: [], loading: false, error: '', lastSync: '',
    me: { name: '', code: '', area: '' },
    queue: { session_id: '', counts: {}, extras: [] }, // counts: line_id → hitungan yang belum terkirim
    finals: {}, // line_id → keputusan yang belum disimpan
    filter: { kind: 'ACTION', area: '', q: '' }, countQ: '', newFiles: {}, code: '',
  };

  const load = (k, d) => { try { return JSON.parse(root.localStorage.getItem(k) || 'null') || d; } catch (e) { return d; } };
  const save = (k, v) => { try { root.localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* abaikan */ } };
  const session = () => st.data && st.data.session;
  const isOpen = () => session() && session().status === 'OPEN';
  const meta = () => { try { return JSON.parse((session() && session().meta) || '{}') || {}; } catch (e) { return {}; } };
  const ready = () => Object.values(st.queue.counts).filter((c) => c.qty != null && c.qty !== '');
  const pendingCount = () => ready().length + st.queue.extras.length;

  // ---------- Data ----------
  function rebuild() {
    const d = st.data;
    if (!d || !d.session) { st.rows = []; return; }
    const lines = S.normLines(d.lines);
    const counts = S.normCounts(d.counts);
    const mine = st.queue.session_id === d.session.id;
    if (mine) {
      for (const x of st.queue.extras) if (!lines.some((l) => l.line_id === x.line_id)) lines.push({ ...x, extra_by: st.me.name || 'saya' });
      for (const c of ready()) counts.push({ ...c, counter: st.me.name || 'saya', at: '~belum terkirim' });
    }
    const finals = (d.finals || []).slice();
    for (const [id, f] of Object.entries(st.finals)) finals.push({ line_id: id, ...f, at: '~' });
    st.rows = S.sortLines(S.consolidate(S.sortLines(lines), counts, finals));
  }

  async function refresh(quiet) {
    if (!(L.api && L.api.configured())) { st.error = 'Server belum diatur. Stock Opname membutuhkan server agar beberapa petugas bisa menghitung bersamaan.'; render(); return; }
    if (st.loading) return;
    st.loading = true;
    if (!quiet) renderStatus();
    try {
      const d = await L.api.fetchSo();
      if (!d.api || d.api < 4) throw new Error('Backend Apps Script masih versi lama. Tempel ulang apps-script/Code.gs lalu Deploy → Manage deployments → Edit → New version.');
      st.data = d; st.error = '';
      if (d.session && st.queue.session_id && st.queue.session_id !== d.session.id) {
        // antrean milik sesi lama: buang
        st.queue = { session_id: d.session.id, counts: {}, extras: [] }; save(Q_KEY, st.queue);
      }
      rebuild();
    } catch (e) {
      st.error = /Aksi tidak dikenal|versi lama/.test(e.message)
        ? 'Backend Apps Script masih versi lama, menu Stock Opname belum bisa dipakai. Tempel ulang apps-script/Code.gs lalu Deploy → Manage deployments → Edit → New version.'
        : 'Data SO tidak bisa dimuat: ' + e.message;
    } finally {
      st.loading = false;
    }
    if (!busyTyping()) render(); else renderStatus();
  }

  /** Kirim hitungan yang tersimpan di HP. */
  async function sync() {
    if (!pendingCount() || !isOpen() || st.syncing) return;
    if (!st.me.name || !st.me.code) { st.error = 'Isi nama petugas dan kode SO sebelum mengirim.'; renderStatus(); return; }
    st.syncing = true; renderStatus();
    const counts = ready(), extras = st.queue.extras.slice();
    try {
      await L.api.soPost({ action: 'so_count', code: st.me.code, counter: st.me.name, counts, extras });
      // hapus yang sudah terkirim (yang diubah lagi selama mengirim tetap di antrean)
      for (const c of counts) if (st.queue.counts[c.line_id] === c) delete st.queue.counts[c.line_id];
      st.queue.extras = st.queue.extras.filter((x) => !extras.includes(x));
      save(Q_KEY, st.queue);
      st.lastSync = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
      st.error = '';
      st.syncing = false;
      await refresh(true);
    } catch (e) {
      st.syncing = false;
      st.error = /Kode SO salah/.test(e.message) ? 'Kode SO salah. Minta kode ke Kepala Gudang.' : 'Belum terkirim (' + e.message + '). Data aman di HP ini, coba lagi saat ada sinyal.';
      renderStatus();
    }
  }

  const busyTyping = () => { const a = doc.activeElement; return a && $('soPanel').contains(a) && /INPUT|TEXTAREA|SELECT/.test(a.tagName); };

  // ---------- Tampilan umum ----------
  function renderStatus() {
    const s = session();
    const n = pendingCount();
    let t = '';
    if (st.loading) t = 'Memuat…';
    if (s) t += ` Sesi ${tgl(s.date)} · ${s.status === 'OPEN' ? 'TERBUKA' : 'DITUTUP'}`;
    if (n) t += ` · <b>${n} hitungan belum terkirim</b>`;
    else if (st.lastSync) t += ` · semua terkirim (${st.lastSync})`;
    if (st.syncing) t += ' · mengirim…';
    $('soStatus').innerHTML = t;
    $('soErr').textContent = st.error;
    $('soErr').hidden = !st.error;
    $('btnSoSync').hidden = !n;
    $('soCountPill').hidden = !n;
    $('soCountPill').textContent = n;
  }

  function render() {
    renderStatus();
    doc.querySelectorAll('#soTabs button').forEach((b) => b.classList.toggle('on', b.dataset.tab === st.tab));
    $('soCount').hidden = st.tab !== 'count';
    $('soAdmin').hidden = st.tab !== 'admin';
    if (st.tab === 'count') renderCount(); else renderAdmin();
  }

  // ---------- Tab Hitung ----------
  function areaOptions() {
    const prog = S.progress(st.rows);
    const mine = new Set(((st.data && st.data.assign) || []).filter((a) => sameName(a.counter, st.me.name)).map((a) => a.area));
    const opts = prog.sort((a, b) => (mine.has(b.area) - mine.has(a.area)))
      .map((a) => `<option value="${a.area}"${a.area === st.me.area ? ' selected' : ''}>${mine.has(a.area) ? '★ ' : ''}${esc(a.label)} — ${a.done}/${a.total}</option>`);
    return '<option value="">Pilih area…</option>' + opts.join('');
  }
  const sameName = (a, b) => String(a || '').trim().toUpperCase() === String(b || '').trim().toUpperCase() && !!String(a || '').trim();

  const CHIP = { BELUM: ['c-none', 'Belum'], COCOK: ['c-ok', 'Cocok'], SELISIH: ['c-diff', 'Selisih'], KONFLIK: ['c-conf', 'Beda hitungan'], ULANG: ['c-re', 'Hitung ulang'] };

  function countCard(r) {
    const mine = st.queue.counts[r.line_id] || r.counts.find((c) => sameName(c.counter, st.me.name));
    const others = r.counts.filter((c) => !sameName(c.counter, st.me.name) && c.at !== '~belum terkirim');
    const [cc, cl] = CHIP[r.status];
    const pend = st.queue.counts[r.line_id] ? ' pend' : '';
    const v = (f) => (mine && mine[f] != null && mine[f] !== 0 && mine[f] !== '' ? esc(mine[f]) : '');
    const open = mine && (mine.damaged || mine.expired || mine.pack_damaged || mine.note) ? ' open' : '';
    const done = mine && mine.qty != null ? ' done' : '';
    return `<div class="soi${pend}${done}${r.recount ? ' re' : ''}" data-line="${esc(r.line_id)}">
      <div class="soi-h"><span class="bin">${esc(r.bin || '–')}</span><code>${esc(r.item_code)}</code><span class="chip ${cc}">${r.recount ? 'Hitung ulang' : cl}</span></div>
      <div class="soi-n">${esc(r.item_name)}${r.extra_by ? ' <i>(tidak ada di sistem)</i>' : ''}${r.sloc !== '1000' && r.sloc !== '3000' ? ` · SLOC ${esc(r.sloc)}` : ''}</div>
      <div class="soi-q">
        <span class="sys">Sistem <b>${num(r.system_qty, 2)}</b></span>
        <input class="qty" data-f="qty" type="number" inputmode="decimal" min="0" step="any" placeholder="fisik" value="${mine && mine.qty != null ? esc(mine.qty) : ''}" aria-label="Qty fisik ${esc(r.item_code)}">
        <button class="mini ic eq" data-act="eq" title="Isi sama dengan sistem" aria-label="Sama dengan sistem">=</button>
        <button class="mini ic" data-act="more" title="Kondisi rusak / kadaluarsa & catatan" aria-label="Kondisi dan catatan" aria-expanded="${!!open}">⋯</button>
      </div>
      ${others.length ? `<div class="soi-o">Dihitung juga: ${others.map((c) => `${esc(c.counter)} ${num(c.qty, 2)}`).join(', ')}</div>` : ''}
      <div class="soi-x${open}">
        <label>Rusak (total)<input type="number" inputmode="decimal" min="0" step="any" data-f="damaged" value="${v('damaged')}"></label>
        <label>Kadaluarsa<input type="number" inputmode="decimal" min="0" step="any" data-f="expired" value="${v('expired')}"></label>
        <label>Kemasan rusak<input type="number" inputmode="decimal" min="0" step="any" data-f="pack_damaged" value="${v('pack_damaged')}"></label>
        <label class="w">Keterangan<input type="text" maxlength="200" data-f="note" value="${mine ? esc(mine.note || '') : ''}"></label>
      </div>
    </div>`;
  }

  function renderCount() {
    // nama hanya dari pembagian area yang dibuat Kepala Gudang (tidak diketik bebas)
    const names = [...new Set(((st.data && st.data.assign) || []).map((a) => String(a.counter).trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b));
    const listed = names.some((n) => n === st.me.name);
    const meReady = !!(st.me.name && st.me.code) && listed && !st.editMe;
    $('soMeEdit').hidden = meReady;
    $('soMeShow').hidden = !meReady;
    $('soWho').textContent = st.me.name;
    $('soMeName').innerHTML = names.length
      ? '<option value="">Pilih nama Anda…</option>' + names.map((n) => `<option${n === st.me.name ? ' selected' : ''}>${esc(n)}</option>`).join('')
      : '<option value="">Belum ada pembagian area — hubungi Kepala Gudang</option>';
    $('soMeName').disabled = !names.length;
    if (doc.activeElement !== $('soMeCode')) $('soMeCode').value = st.me.code;
    const open = isOpen();
    $('soCountBody').hidden = !open;
    $('soCountClosed').hidden = open;
    $('soCountClosed').textContent = !session() ? 'Belum ada sesi SO. Kepala Gudang membuka sesi di tab Konsolidasi.' : 'Sesi SO sudah ditutup.';
    if (!open) return;
    $('soArea').innerHTML = areaOptions();
    const q = st.countQ.trim().toUpperCase();
    const list = st.rows.filter((r) => (st.me.area ? r.area === st.me.area : false)
      && (!q || r.item_code.includes(q) || String(r.item_name).toUpperCase().includes(q) || String(r.bin).toUpperCase().includes(q)));
    const recount = st.rows.filter((r) => r.recount && r.area === st.me.area);
    areaInfo(recount.length);
    const sorted = list.slice().sort((a, b) => (b.recount - a.recount));
    $('soList').innerHTML = sorted.map(countCard).join('') || (st.me.area ? '<p class="hint">Tidak ada barang yang cocok.</p>' : '');
    const dash = ((U.state.result && U.state.result.items) || []).map((x) => [x.item_code, x.item_name]);
    $('soCodes').innerHTML = [...new Map([...dash, ...st.rows.map((r) => [r.item_code, r.item_name])]).entries()].slice(0, 3000)
      .map(([c, n]) => `<option value="${esc(c)}">${esc(n)}</option>`).join('');
  }

  /** Progres petugas di area terpilih (bilah & teks di bagian yang menempel). */
  function areaInfo(nRecount = 0) {
    const list = st.rows.filter((r) => r.area === st.me.area);
    const done = list.filter((r) => r.counts.some((c) => sameName(c.counter, st.me.name)) || (st.queue.counts[r.line_id] && st.queue.counts[r.line_id].qty != null)).length;
    $('soAreaInfo').textContent = st.me.area ? `${done} / ${list.length} sudah Anda hitung${nRecount ? ` · ${nRecount} hitung ulang (di atas)` : ''}` : 'Pilih area yang Anda hitung.';
    $('soAreaBar').style.width = (st.me.area && list.length ? Math.round(done / list.length * 100) : 0) + '%';
  }

  function queueCount(lineId, patch) {
    if (st.queue.session_id !== session().id) st.queue = { session_id: session().id, counts: {}, extras: [] };
    const r = st.rows.find((x) => x.line_id === lineId);
    const prev = st.queue.counts[lineId] || r.counts.find((c) => sameName(c.counter, st.me.name)) || {};
    const c = { line_id: lineId, qty: prev.qty ?? null, damaged: prev.damaged || 0, expired: prev.expired || 0, pack_damaged: prev.pack_damaged || 0, note: prev.note || '', ...patch };
    if (c.qty == null || c.qty === '') { // kondisi tanpa qty: tunggu qty diisi
      st.queue.counts[lineId] = c; save(Q_KEY, st.queue);
      return;
    }
    st.queue.counts[lineId] = c;
    save(Q_KEY, st.queue);
    rebuild();
    // perbarui kartu itu saja agar fokus tidak hilang
    const el = doc.querySelector(`.soi[data-line="${CSS.escape(lineId)}"]`);
    const nr = st.rows.find((x) => x.line_id === lineId);
    if (el && nr) {
      const [cc, cl] = CHIP[nr.status];
      const chip = el.querySelector('.chip');
      chip.className = 'chip ' + cc; chip.textContent = nr.recount ? 'Hitung ulang' : cl;
      el.classList.add('pend', 'done');
    }
    areaInfo(st.rows.filter((r) => r.recount && r.area === st.me.area).length);
    renderStatus();
    clearTimeout(queueCount.t);
    queueCount.t = setTimeout(sync, 4000); // kirim otomatis sebentar setelah berhenti mengetik
  }

  function onCountChange(e) {
    const el = e.target, card = el.closest('.soi');
    if (!card || !el.dataset.f) return;
    const f = el.dataset.f;
    if (!st.me.name) { st.error = 'Pilih nama petugas (dan isi kode SO) dulu.'; renderStatus(); $('soMeName').focus(); return; }
    const v = f === 'note' ? el.value.trim() : el.value === '' ? (f === 'qty' ? null : 0) : Number(el.value);
    if (f !== 'note' && v != null && (!Number.isFinite(v) || v < 0)) { el.value = ''; return; }
    queueCount(card.dataset.line, { [f]: v });
  }

  function addExtra(e) {
    e.preventDefault();
    if (!isOpen()) return;
    if (!st.me.name) { st.error = 'Pilih nama petugas (dan isi kode SO) dulu.'; renderStatus(); return; }
    const code = $('soXCode').value.trim().toUpperCase();
    const qty = Number($('soXQty').value);
    if (!code || !Number.isFinite(qty) || qty <= 0) { $('soXMsg').textContent = 'Isi kode barang dan qty fisik.'; return; }
    // harga, nama & kategori: dari daftar SO, atau dari data dashboard (item stok 0 tidak ada di daftar SO)
    const known = st.rows.find((r) => r.item_code === code) || ((U.state.result && U.state.result.items) || []).find((x) => x.item_code === code);
    const bin = $('soXBin').value.trim().toUpperCase();
    const sloc = known && known.sloc ? known.sloc : ($('soXCat').value === 'BAHAN' ? '3000' : '1000');
    const line = { line_id: 'X-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), item_code: code,
      item_name: known ? known.item_name : $('soXName').value.trim() || code, category: known ? known.category : $('soXCat').value, plant: '3401',
      sloc, bin, area: st.me.area || S.areaOf(sloc, bin), unit_price: known ? Number(known.unit_price) || 0 : 0, qty_bin: 0, system_qty: 0, product_class: '' };
    if (st.queue.session_id !== session().id) st.queue = { session_id: session().id, counts: {}, extras: [] };
    st.queue.extras.push(line);
    st.queue.counts[line.line_id] = { line_id: line.line_id, qty, damaged: 0, expired: 0, pack_damaged: 0, note: $('soXNote').value.trim() };
    save(Q_KEY, st.queue);
    $('soXForm').reset(); $('soXMsg').textContent = '';
    $('soXDlg').close();
    rebuild(); render();
    setTimeout(sync, 500);
  }

  // ---------- Tab Konsolidasi ----------
  const KINDS = {
    ACTION: ['Perlu tindakan', (r) => ['SELISIH', 'KONFLIK', 'ULANG'].includes(r.status) || r.extra_by],
    BELUM: ['Belum dihitung', (r) => r.status === 'BELUM'],
    SELISIH: ['Selisih', (r) => r.status === 'SELISIH'],
    KONFLIK: ['Beda hitungan', (r) => r.status === 'KONFLIK'],
    ULANG: ['Hitung ulang', (r) => r.status === 'ULANG'],
    EXTRA: ['Tidak ada di sistem', (r) => !!r.extra_by],
    RUSAK: ['Rusak / kadaluarsa', (r) => r.damaged > 0 || r.expired > 0 || r.pack_damaged > 0],
    ALL: ['Semua', () => true],
  };

  function renderAdmin() {
    const s = session();
    $('soNew').hidden = !!isOpen();
    $('soAdminBody').hidden = !s;
    if (!s) return;
    const m = meta();
    $('soSessInfo').innerHTML = `Sesi <b>${tgl(s.date)}</b> dibuka ${esc(s.created_by || '')} ${esc(s.created_at || '')} · ${s.status === 'OPEN' ? '<b>TERBUKA</b>' : 'DITUTUP'}
      · ${num(st.rows.length, 0)} baris${st.code ? ` · Kode SO untuk petugas: <b class="code-big">${esc(st.code)}</b>` : ''}`;
    $('btnSoCode').hidden = !!st.code || !isOpen();
    $('btnSoClose').hidden = !isOpen();
    $('btnSoReopen').hidden = isOpen();

    // progres & pembagian area
    const assign = {};
    for (const a of (st.data.assign || [])) (assign[a.area] ||= []).push(a.counter);
    $('soProg').innerHTML = S.progress(st.rows).map((a) => {
      const pct = a.total ? Math.round(a.done / a.total * 100) : 0;
      return `<tr data-area="${a.area}"><td class="l"><b>${esc(a.label)}</b></td>
        <td class="l"><input class="t" data-f="assign" value="${esc((assign[a.area] || []).join(', '))}" placeholder="nama petugas" aria-label="Petugas ${esc(a.label)}"></td>
        <td><div class="bar"><span style="width:${pct}%"></span></div>${a.done}/${a.total}</td>
        <td class="num">${a.diff || '–'}</td><td class="num">${a.conflict ? `<b>${a.conflict}</b>` : '–'}</td><td class="num">${a.recount || '–'}</td>
        <td class="l small">${esc(a.counters.filter((c) => c).join(', ') || '–')}</td></tr>`;
    }).join('');

    // BA
    const ppn = Number(m.ppn ?? 11);
    const ba = (cat) => S.baSummary(st.rows, cat, ppn);
    const baHtml = (cat, label) => {
      const b = ba(cat);
      return `<div class="ba"><h4>${label}</h4>
        <div>Saldo awal <b>${num(b.qty, 2)}</b> (${b.lines} baris) · ${rp(b.amount)}</div>
        <div class="plus">Selisih + <b>${num(b.plusQty, 2)}</b> (${b.plusLines}) · ${rp(b.plusAmount)}</div>
        <div class="minus">Selisih − <b>${num(b.minusQty, 2)}</b> (${b.minusLines}) · ${rp(b.minusAmount)}</div>
        <div>Saldo akhir <b>${num(b.endQty, 2)}</b> · ${rp(b.endAmount)} · selisih ${num(b.netPct * 100, 2)}%</div>
        ${b.pending ? `<div class="warn">${b.pending} baris belum selesai</div>` : ''}${b.extra ? `<div>${b.extra} barang tidak ada di sistem</div>` : ''}</div>`;
    };
    $('soBa').innerHTML = baHtml('PART', 'Part') + baHtml('BAHAN', 'Bahan');
    for (const f of ['date', 'unit', 'ppn', 'note_part', 'note_bahan']) { const el = $('soM_' + f); if (el && doc.activeElement !== el) el.value = f === 'date' ? (m.date || s.date) : f === 'ppn' ? (m.ppn ?? 11) : (m[f] || ''); }
    const sg = m.signers || load(META_KEY, {}).signers || {};
    for (const f of ['made', 'made_title', 'known', 'known_title', 'approved', 'approved_title']) { const el = $('soS_' + f); if (el && doc.activeElement !== el) el.value = sg[f] || ''; }

    // daftar
    $('soKinds').innerHTML = Object.entries(KINDS).map(([k, [label, fn]]) =>
      `<button data-kind="${k}" class="${st.filter.kind === k ? 'on' : ''}">${label} <small>${st.rows.filter(fn).length}</small></button>`).join('');
    $('soFArea').innerHTML = '<option value="">Semua area</option>' + S.progress(st.rows).map((a) => `<option value="${a.area}"${st.filter.area === a.area ? ' selected' : ''}>${esc(a.label)}</option>`).join('');
    renderAdminTable();
    const nf = Object.keys(st.finals).length;
    $('btnSoFinals').disabled = !nf;
    $('btnSoFinals').textContent = nf ? `Simpan keputusan (${nf})` : 'Simpan keputusan';
  }

  function renderAdminTable() {
    const q = st.filter.q.trim().toUpperCase();
    const fn = KINDS[st.filter.kind][1];
    const list = st.rows.filter((r) => fn(r) && (!st.filter.area || r.area === st.filter.area)
      && (!q || r.item_code.includes(q) || String(r.item_name).toUpperCase().includes(q) || String(r.bin).toUpperCase().includes(q)));
    const ppn = Number(meta().ppn ?? 11);
    const shown = list.slice(0, 400);
    $('soRows').innerHTML = shown.map((r) => {
      const [cc, cl] = CHIP[r.status];
      const pf = st.finals[r.line_id];
      const fv = pf ? (pf.final_qty ?? '') : r.final && r.final.final_qty !== '' && r.final.final_qty != null ? r.final.final_qty : '';
      const val = r.diff ? Math.round(r.diff * S.pricePpn(r, ppn)) : null;
      return `<tr data-line="${esc(r.line_id)}"${pf ? ' class="pend"' : ''}>
        <td class="l small">${esc(S.areaLabel(r.area))}<br><b>${esc(r.bin || '–')}</b></td>
        <td class="l item"><code>${esc(r.item_code)}</code><small>${esc(r.item_name)}${r.extra_by ? ` · <i>ditemukan ${esc(r.extra_by)}, tidak ada di sistem</i>` : ''}</small></td>
        <td class="num">${num(r.system_qty, 2)}</td>
        <td class="l small">${r.counts.map((c) => `${esc(c.counter)}: <b>${num(c.qty, 2)}</b>${c.note ? ` <i>(${esc(c.note)})</i>` : ''}`).join('<br>') || '–'}</td>
        <td class="l"><span class="chip ${cc}">${cl}</span>${r.physical != null ? `<br><b>${num(r.physical, 2)}</b>` : ''}</td>
        <td class="num${r.diff < 0 ? ' neg' : ''}">${r.diff ? num(r.diff, 2) : r.diff === 0 ? '0' : '–'}${val ? `<br><small>${rp(val)}</small>` : ''}</td>
        <td><input class="n" type="number" inputmode="decimal" min="0" step="any" data-f="final_qty" value="${esc(fv)}" placeholder="–" aria-label="Qty final"></td>
        <td><label class="small"><input type="checkbox" data-f="recount"${(pf ? pf.recount : r.recount) ? ' checked' : ''}> ulang</label></td>
        <td><input class="t" data-f="note" value="${esc(pf ? pf.note || '' : r.final ? r.final.note || '' : '')}" placeholder="catatan" aria-label="Catatan"></td></tr>`;
    }).join('') || '<tr><td colspan="9" class="empty">Tidak ada baris.</td></tr>';
    $('soRowsInfo').textContent = list.length > shown.length ? `Menampilkan ${shown.length} dari ${list.length} baris; persempit dengan area atau pencarian.` : `${list.length} baris`;
  }

  function onFinalChange(e) {
    const el = e.target, tr = el.closest('tr[data-line]');
    if (!tr || !el.dataset.f) return;
    const id = tr.dataset.line;
    const r = st.rows.find((x) => x.line_id === id);
    const cur = st.finals[id] || { final_qty: r.final && r.final.final_qty !== '' ? r.final.final_qty ?? '' : '', recount: r.recount, note: r.final ? r.final.note || '' : '' };
    if (el.dataset.f === 'final_qty') cur.final_qty = el.value === '' ? '' : Number(el.value);
    if (el.dataset.f === 'recount') { cur.recount = el.checked; if (el.checked) cur.final_qty = ''; }
    if (el.dataset.f === 'note') cur.note = el.value.trim();
    st.finals[id] = cur;
    tr.classList.add('pend');
    const nf = Object.keys(st.finals).length;
    $('btnSoFinals').disabled = !nf;
    $('btnSoFinals').textContent = `Simpan keputusan (${nf})`;
  }

  function adminSave(body, okMsg, after) {
    U.openSaveDialog({
      title: 'Stock Opname', hint: okMsg.hint, button: okMsg.button || 'Simpan',
      onSubmit: async (pin, user) => {
        if (!user) throw new Error('isi nama Anda.');
        const res = await L.api.soPost({ pin, user, session_id: session() && session().id, ...body });
        if (res.code) st.code = res.code;
        if (after) after(res);
        await refresh(true);
        render();
        return okMsg.done;
      },
    });
  }

  function readMeta() {
    const m = { date: $('soM_date').value, unit: $('soM_unit').value.trim(), ppn: Number($('soM_ppn').value) || 11,
      note_part: $('soM_note_part').value, note_bahan: $('soM_note_bahan').value, signers: {} };
    for (const f of ['made', 'made_title', 'known', 'known_title', 'approved', 'approved_title']) m.signers[f] = $('soS_' + f).value.trim();
    save(META_KEY, { signers: m.signers, unit: m.unit });
    return m;
  }

  async function downloadReport() {
    if (!session()) return;
    const m = { ...meta(), ...readMeta() };
    const [y, mo, d] = String(m.date || session().date).split('-');
    const name = `Opname Part Bahan ${d}-${mo}-${y}.xlsx`;
    const btn = $('btnSoReport'), label = btn.textContent;
    btn.disabled = true; btn.textContent = 'Menyusun laporan…';
    try {
      // laporan siap cetak (border, A4, margin, judul berulang, tanda tangan)
      const blob = await L.soReport.build(S.reportSheets(st.rows, m), m);
      const a = doc.createElement('a');
      a.href = URL.createObjectURL(blob); a.download = name;
      doc.body.appendChild(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 10000);
      return;
    } catch (e) {
      st.error = 'Laporan rapi gagal dibuat (' + e.message + '); diunduh versi polos.';
      renderStatus();
    } finally {
      btn.disabled = false; btn.textContent = label;
    }
    if (!root.XLSX) return;
    const X = root.XLSX, wb = X.utils.book_new();
    for (const sh of S.reportSheets(st.rows, m)) {
      const ws = X.utils.aoa_to_sheet(sh.aoa);
      ws['!cols'] = sh.cols.map((wch) => ({ wch }));
      for (const [r, c] of sh.pct || []) { const a = X.utils.encode_cell({ r, c }); if (ws[a]) ws[a].z = '0.00%'; }
      X.utils.book_append_sheet(wb, ws, sh.name);
    }
    X.writeFile(wb, name);
  }

  async function createSession() {
    const f = st.newFiles;
    if (!f.stockPart && !f.stockBahan) { $('soNewMsg').textContent = 'Pilih file RptStockStatus Part dan Bahan.'; return; }
    const lines = S.linesFromStock({ stockPart: f.stockPart, stockBahan: f.stockBahan });
    const date = $('soNewDate').value || U.todayISO();
    const saved = load(META_KEY, {});
    adminSave({ action: 'so_create', session: { date, meta: { date, unit: saved.unit || 'Daya Daihatsu Medan', ppn: 11, signers: saved.signers || {} } }, lines },
      { hint: `Membuka sesi SO ${tgl(date)} dengan ${lines.length} baris. Saldo awal dibekukan dari file ini.`, button: 'Buka sesi', done: 'Sesi SO dibuka. Bagikan kode SO ke petugas.' },
      () => { st.newFiles = {}; $('soNewFiles').innerHTML = ''; });
  }

  async function onNewFiles(files) {
    $('soNewMsg').textContent = '';
    for (const file of Array.from(files)) {
      try {
        const { rep, slot } = await U.readReport(file);
        if (slot !== 'stockPart' && slot !== 'stockBahan') throw new Error('bukan laporan Stock Status');
        st.newFiles[slot] = rep;
      } catch (e) { $('soNewMsg').textContent = `${file.name}: ${e.message}`; }
    }
    const f = st.newFiles;
    $('soNewFiles').innerHTML = ['stockPart', 'stockBahan'].map((k) => `<li class="${f[k] ? 'ok' : ''}">${k === 'stockPart' ? 'Stock Status Part' : 'Stock Status Bahan'}: ${f[k]
      ? `stok per ${tgl(f[k].snapshot_date)} · ${f[k].rows.length} baris` : 'belum'}</li>`).join('');
    if (f.stockPart && f.stockBahan && f.stockPart.snapshot_date) $('soNewDate').value = f.stockPart.snapshot_date;
  }

  // ---------- Init ----------
  function open(show) {
    $('soPanel').hidden = !show;
    if (show) { render(); refresh(); }
  }

  function init() {
    st.me = { ...st.me, ...load(ME_KEY, {}) };
    st.queue = { session_id: '', counts: {}, extras: [], ...load(Q_KEY, {}) };
    $('soTabs').addEventListener('click', (e) => { const b = e.target.closest('button'); if (b) { st.tab = b.dataset.tab; render(); } });
    $('btnSoSync').addEventListener('click', sync);
    $('btnSoReload').addEventListener('click', () => refresh());
    const setMe = () => {
      st.me.name = $('soMeName').value; st.me.code = $('soMeCode').value.trim();
      save(ME_KEY, st.me);
    };
    for (const id of ['soMeName', 'soMeCode']) $(id).addEventListener('change', setMe);
    $('btnSoMeOk').addEventListener('click', () => {
      setMe();
      if (!st.me.name || !st.me.code) { st.error = 'Pilih nama petugas dan isi kode SO.'; renderStatus(); return; }
      st.editMe = false; st.error = ''; rebuild(); render(); sync();
    });
    $('btnSoWho').addEventListener('click', () => { st.editMe = true; renderCount(); $('soMeName').focus(); });
    $('soArea').addEventListener('change', (e) => { st.me.area = e.target.value; save(ME_KEY, st.me); renderCount(); });
    $('soCountQ').addEventListener('input', (e) => { st.countQ = e.target.value; renderCount(); });
    $('soList').addEventListener('change', onCountChange);
    $('soList').addEventListener('click', (e) => {
      const b = e.target.closest('[data-act]'); if (!b) return;
      const card = b.closest('.soi');
      if (b.dataset.act === 'more') { card.querySelector('.soi-x').classList.toggle('open'); return; }
      if (b.dataset.act === 'eq') {
        if (!st.me.name) { st.error = 'Pilih nama petugas (dan isi kode SO) dulu.'; renderStatus(); return; }
        const r = st.rows.find((x) => x.line_id === card.dataset.line);
        card.querySelector('input[data-f="qty"]').value = r.system_qty;
        queueCount(r.line_id, { qty: r.system_qty });
      }
    });
    $('btnSoExtra').addEventListener('click', () => { $('soXMsg').textContent = ''; $('soXDlg').showModal(); $('soXCode').focus(); });
    $('soXForm').addEventListener('submit', addExtra);
    $('btnSoXCancel').addEventListener('click', () => $('soXDlg').close());
    $('soXCode').addEventListener('change', () => {
      const c = $('soXCode').value.trim().toUpperCase();
      const k = st.rows.find((r) => r.item_code === c) || ((U.state.result && U.state.result.items) || []).find((x) => x.item_code === c);
      if (k) { $('soXName').value = k.item_name; $('soXCat').value = k.category; }
    });

    // konsolidasi
    $('soKinds').addEventListener('click', (e) => { const b = e.target.closest('button'); if (b) { st.filter.kind = b.dataset.kind; renderAdmin(); } });
    $('soFArea').addEventListener('change', (e) => { st.filter.area = e.target.value; renderAdminTable(); });
    $('soFQ').addEventListener('input', (e) => { st.filter.q = e.target.value; renderAdminTable(); });
    $('soRows').addEventListener('change', onFinalChange);
    $('btnSoFinals').addEventListener('click', () => {
      const finals = Object.entries(st.finals).map(([line_id, f]) => ({ line_id, final_qty: f.final_qty, recount: !!f.recount, note: f.note || '' }));
      adminSave({ action: 'so_admin', finals }, { hint: `${finals.length} keputusan (qty final / hitung ulang / catatan) akan disimpan.`, done: 'Keputusan tersimpan.' },
        () => { st.finals = {}; });
    });
    $('btnSoAssign').addEventListener('click', () => {
      const assign = [];
      doc.querySelectorAll('#soProg tr[data-area]').forEach((tr) => {
        for (const n of tr.querySelector('input').value.split(',').map((x) => x.trim()).filter(Boolean)) assign.push({ area: tr.dataset.area, counter: n });
      });
      adminSave({ action: 'so_admin', assign }, { hint: 'Pembagian area untuk petugas akan disimpan (petugas melihat area miliknya bertanda ★).', done: 'Pembagian area tersimpan.' });
    });
    $('btnSoMeta').addEventListener('click', () => adminSave({ action: 'so_admin', meta: readMeta() }, { hint: 'Data Berita Acara (tanggal, catatan, penanda tangan) akan disimpan.', done: 'Data Berita Acara tersimpan.' }));
    $('btnSoCode').addEventListener('click', () => adminSave({ action: 'so_admin' }, { hint: 'Masukkan PIN untuk melihat kode SO petugas.', button: 'Lihat kode', done: 'Kode SO ditampilkan.' }));
    $('btnSoReport').addEventListener('click', downloadReport);
    $('btnSoClose').addEventListener('click', () => {
      const pend = st.rows.filter((r) => ['BELUM', 'KONFLIK', 'ULANG'].includes(r.status)).length;
      adminSave({ action: 'so_admin', status: 'CLOSED', meta: readMeta() }, { hint: `${pend ? `Masih ada ${pend} baris belum selesai (dihitung tanpa selisih). ` : ''}Setelah ditutup, petugas tidak bisa mengirim hitungan lagi. Laporan tetap bisa diunduh.`,
        button: 'Tutup sesi', done: 'Sesi SO ditutup.' });
    });
    $('btnSoReopen').addEventListener('click', () => adminSave({ action: 'so_admin', status: 'OPEN' }, { hint: 'Buka kembali sesi ini agar petugas bisa mengirim hitungan lagi.', button: 'Buka lagi', done: 'Sesi dibuka kembali.' }));
    $('soNewFile').addEventListener('change', (e) => { onNewFiles(e.target.files); e.target.value = ''; });
    $('btnSoNewPick').addEventListener('click', () => $('soNewFile').click());
    $('btnSoCreate').addEventListener('click', createSession);
    $('soNewDate').value = U.todayISO();
    // tinggi header yang menempel (laptop) → bilah area SO menempel tepat di bawahnya
    const setHdr = () => { const h = doc.querySelector('header'); doc.documentElement.style.setProperty('--hdr', (getComputedStyle(h).position === 'sticky' ? h.offsetHeight : 0) + 'px'); };
    setHdr(); root.addEventListener('resize', setHdr);

    // sinkron berkala selama panel terbuka
    // hitungan tertunda dikirim di halaman mana pun; data baru diambil hanya saat halaman SO terlihat
    setInterval(() => { if (doc.hidden) return; if (pendingCount()) sync(); else if (doc.body.dataset.view === 'so') refresh(true); }, 30000);
    root.addEventListener('online', sync);
    renderStatus();
  }

  L.soUi = { open, state: st, refresh, sync, rebuild };
  if (doc.readyState === 'loading') doc.addEventListener('DOMContentLoaded', init); else init();
})(window);
