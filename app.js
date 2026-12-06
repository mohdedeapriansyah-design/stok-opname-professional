/*!
 * KOMPER AUTO — app.js
 * Antarmuka: navigasi, upload & validasi, proses (Web Worker / fallback main-thread),
 * dashboard, preview + filter, analisa masalah, riwayat (IndexedDB), pengaturan.
 */
(function () {
  'use strict';
  const KA = window.KA;
  const $ = function (s, el) { return (el || document).querySelector(s); };
  const $$ = function (s, el) { return Array.from((el || document).querySelectorAll(s)); };
  const NF = new Intl.NumberFormat('id-ID', { maximumFractionDigits: 2 });
  const num = function (n) { return n === null || n === undefined || n === '' ? '' : NF.format(n); };
  const rp = function (n) { return n === null || n === undefined ? '' : 'Rp' + NF.format(Math.round(n)); };
  const esc = function (s) { return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };
  const fmtSize = function (b) { return b < 1024 ? b + ' B' : b < 1048576 ? (b / 1024).toFixed(1) + ' KB' : (b / 1048576).toFixed(1) + ' MB'; };
  const nowStr = function () { const d = new Date(); const p = function (n) { return String(n).padStart(2, '0'); }; return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes()) + ':' + p(d.getSeconds()); };
  const SHEETJS_CDN = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
  const MAX_FILE = 200 * 1024 * 1024;

  const STATUS_META = {
    MATCH_ODOO: { cls: 's-green', color: '#1e7b46', label: 'Cocok Odoo' },
    MATCH_SAP: { cls: 's-blue', color: '#1f5fae', label: 'Cocok SAP' },
    REVIEW: { cls: 's-yellow', color: '#d29a00', label: 'Perlu pemeriksaan' },
    DUPLICATE: { cls: 's-red', color: '#e0645a', label: 'Duplikat' },
    NOT_FOUND: { cls: 's-red', color: '#b42318', label: 'Tidak ditemukan' },
  };
  const ROW_CLASS = { MATCH_ODOO: 'r-green', MATCH_SAP: 'r-blue', REVIEW: 'r-yellow', DUPLICATE: 'r-red', NOT_FOUND: 'r-red' };

  // ================================================================ settings
  const DEFAULTS = Object.assign({}, KA.Matching.DEFAULT_SETTINGS, {
    nominalMode: 'auto', hasilFormulaPolicy: 'replace', useSheetJsCdn: true, saveOutputs: true, addReportSheets: true,
  });
  const store = {
    get: function (k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } },
    set: function (k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* abaikan */ } },
  };
  let settings = Object.assign({}, DEFAULTS, store.get('komper.settings', {}));

  // ================================================================ state
  const state = {
    template: null, so: [], result: null, processedAt: null, running: false, lastExport: null, lastExportSig: null,
    filter: 'ALL', sheet: 'ALL', q: '', page: 1, pageSize: 50, issue: null, issuePage: 1,
  };

  // ================================================================ util
  function toast(msg, kind, ms) {
    const el = document.createElement('div');
    el.className = 'toast ' + (kind || '');
    el.textContent = msg;
    $('#toasts').appendChild(el);
    setTimeout(function () { el.remove(); }, ms || 4200);
  }
  function confirmDialog(title, text, yes) {
    return new Promise(function (resolve) {
      const d = $('#confirmModal');
      $('#confirmTitle').textContent = title;
      $('#confirmText').textContent = text;
      $('#confirmYes').textContent = yes || 'Lanjutkan';
      const done = function (v) { d.close(); $('#confirmYes').onclick = $('#confirmNo').onclick = null; resolve(v); };
      $('#confirmYes').onclick = function () { done(true); };
      $('#confirmNo').onclick = function () { done(false); };
      d.oncancel = function () { resolve(false); };
      openModal(d);
    });
  }
  function openModal(d) { if (typeof d.showModal === 'function') d.showModal(); else d.setAttribute('open', ''); }
  async function hashBuffer(buf) {
    try {
      if (window.crypto && crypto.subtle) {
        const d = await crypto.subtle.digest('SHA-256', buf);
        return Array.from(new Uint8Array(d)).map(function (b) { return b.toString(16).padStart(2, '0'); }).join('');
      }
    } catch (e) { /* fallback */ }
    // FNV-1a 2×32-bit (konteks non-secure, mis. akses via IP LAN di Android)
    const u8 = new Uint8Array(buf);
    let h1 = 0x811c9dc5, h2 = 0x01000193 ^ u8.length;
    for (let i = 0; i < u8.length; i++) { h1 = Math.imul(h1 ^ u8[i], 16777619) >>> 0; h2 = Math.imul(h2 ^ u8[u8.length - 1 - i], 2246822519) >>> 0; }
    return 'f' + h1.toString(16).padStart(8, '0') + h2.toString(16).padStart(8, '0') + u8.length.toString(16);
  }
  function download(data, name, mime) {
    const blob = data instanceof Blob ? data : new Blob([data], { type: mime || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }
  function loadScript(src) {
    return new Promise(function (res, rej) {
      const s = document.createElement('script');
      s.src = src; s.onload = res; s.onerror = function () { s.remove(); rej(new Error('gagal memuat ' + src)); };
      document.head.appendChild(s);
    });
  }

  // ================================================================ IndexedDB
  const DB = {
    db: null,
    open: function () {
      if (this.db) return Promise.resolve(this.db);
      const self = this;
      return new Promise(function (res, rej) {
        let req;
        try { req = indexedDB.open('komper-auto', 1); } catch (e) { rej(e); return; }
        req.onupgradeneeded = function () {
          const db = req.result;
          const runs = db.createObjectStore('runs', { keyPath: 'id', autoIncrement: true });
          runs.createIndex('combo', 'combo', { unique: false });
          db.createObjectStore('outputs', { keyPath: 'id' });
        };
        req.onsuccess = function () { self.db = req.result; res(self.db); };
        req.onerror = function () { rej(req.error); };
      });
    },
    tx: function (storeName, mode, fn) {
      return this.open().then(function (db) {
        return new Promise(function (res, rej) {
          const t = db.transaction(storeName, mode);
          const out = fn(t.objectStore(storeName));
          t.oncomplete = function () { res(out && out.result !== undefined ? out.result : out); };
          t.onerror = function () { rej(t.error); };
          t.onabort = function () { rej(t.error); };
        });
      });
    },
    addRun: function (rec) { return this.tx('runs', 'readwrite', function (s) { return s.add(rec); }); },
    putRun: function (rec) { return this.tx('runs', 'readwrite', function (s) { return s.put(rec); }); },
    allRuns: function () { return this.tx('runs', 'readonly', function (s) { return s.getAll(); }); },
    byCombo: function (combo) { return this.tx('runs', 'readonly', function (s) { return s.index('combo').getAll(combo); }); },
    putOutput: function (rec) { return this.tx('outputs', 'readwrite', function (s) { return s.put(rec); }); },
    getOutput: function (id) { return this.tx('outputs', 'readonly', function (s) { return s.get(id); }); },
    delRun: function (id) {
      const self = this;
      return this.tx('runs', 'readwrite', function (s) { return s.delete(id); }).then(function () { return self.tx('outputs', 'readwrite', function (s) { return s.delete(id); }); });
    },
    clear: function () {
      const self = this;
      return this.tx('runs', 'readwrite', function (s) { return s.clear(); }).then(function () { return self.tx('outputs', 'readwrite', function (s) { return s.clear(); }); });
    },
  };

  // ================================================================ Runner (worker / inline)
  function cancelErr() { const e = new Error('Proses dibatalkan oleh pengguna.'); e.code = 'CANCELLED'; return e; }
  const Runner = {
    mode: 'inline', worker: null, seq: 0, pending: new Map(), known: new Set(), sheetjs: { ok: false }, cancelFlag: false,
    inlineCache: { files: new Map(), parsed: new Map(), last: null },
    sheetjsUrls: function () { const u = ['vendor/xlsx.full.min.js']; if (settings.useSheetJsCdn) u.push(SHEETJS_CDN); return u; },
    init: async function () {
      try {
        if (location.protocol === 'file:') throw new Error('file://');
        await this.startWorker();
        this.mode = 'worker';
      } catch (e) {
        if (this.worker) this.worker.terminate();
        this.worker = null;
        this.mode = 'inline';
        this.sheetjs = await this.loadSheetJSInline();
      }
      renderEngine();
    },
    startWorker: function () {
      const self = this;
      this.worker = new Worker('worker.js');
      this.known = new Set();
      this.worker.onmessage = function (e) { self.onMsg(e.data); };
      this.worker.onerror = function (e) {
        self.pending.forEach(function (p) { p.rej(new Error('Worker error: ' + (e.message || 'tidak diketahui'))); });
        self.pending.clear();
      };
      return Promise.race([
        this.call('init', { sheetjsUrls: this.sheetjsUrls() }).then(function (r) { self.sheetjs = r.sheetjs; return r; }),
        new Promise(function (_, rej) { setTimeout(function () { rej(new Error('Worker tidak merespons')); }, 20000); }),
      ]);
    },
    loadSheetJSInline: async function () {
      if (window.XLSX) return { ok: true, version: window.XLSX.version, source: 'page' };
      for (const u of this.sheetjsUrls()) {
        try { await loadScript(u); if (window.XLSX) return { ok: true, version: window.XLSX.version, source: u }; } catch (e) { /* lanjut */ }
      }
      return { ok: false };
    },
    call: function (type, payload, onProgress) {
      const id = ++this.seq;
      const self = this;
      return new Promise(function (res, rej) {
        self.pending.set(id, { res, rej, onProgress });
        self.worker.postMessage({ id, type, payload });
      });
    },
    onMsg: function (m) {
      const p = this.pending.get(m.id);
      if (!p) return;
      if (m.type === 'progress') { if (p.onProgress) p.onProgress(m.msg, m.pct); return; }
      this.pending.delete(m.id);
      if (m.type === 'result') p.res(m.result);
      else { const e = new Error(m.error.message); e.code = m.error.code; p.rej(e); }
    },
    register: async function (f) {
      if (this.mode === 'worker') {
        if (this.known.has(f.hash)) return;
        await this.call('register', { hash: f.hash, name: f.name, buf: f.buf });
        this.known.add(f.hash);
      } else {
        this.inlineCache.files.set(f.hash, { buf: f.buf, name: f.name });
      }
    },
    forget: function (hash) {
      if (this.mode === 'worker' && this.worker) { this.known.delete(hash); this.call('forget', { hash }).catch(function () {}); }
      else {
        this.inlineCache.files.delete(hash);
        Array.from(this.inlineCache.parsed.keys()).forEach(function (k) { if (k.startsWith(hash + '|')) this.inlineCache.parsed.delete(k); }, this);
      }
    },
    // ---- inline (tanpa worker): jalankan mesin yang sama di thread utama dengan jeda kooperatif
    inlineParsed: async function (hash, kind, s, ctx) {
      const key = hash + '|' + kind + '|' + (kind === 'so' ? s.qtyColumn : '');
      if (this.inlineCache.parsed.has(key)) return this.inlineCache.parsed.get(key);
      const f = this.inlineCache.files.get(hash);
      const p = kind === 'template' ? await KA.Excel.parseTemplate(f.buf, f.name, s, ctx) : await KA.Excel.parseSoFile(f.buf, f.name, { qtyColumn: s.qtyColumn }, ctx);
      this.inlineCache.parsed.set(key, p);
      return p;
    },
    inspect: async function (f, kind) {
      await this.register(f);
      if (this.mode === 'worker') return this.call('inspect', { hash: f.hash, kind, settings: settings });
      const p = await this.inlineParsed(f.hash, kind, settings, null);
      return KA.Analysis.summarizeParsed(p, kind);
    },
    process: async function (tpl, soList, s, onProgress) {
      this.cancelFlag = false;
      await this.register(tpl);
      for (const f of soList) await this.register(f);
      const payload = { template: { hash: tpl.hash }, so: soList.map(function (f) { return { hash: f.hash }; }), settings: s };
      if (this.mode === 'worker') return this.call('process', payload, onProgress);
      const self = this;
      const ctx = { onProgress: onProgress, isCancelled: function () { return self.cancelFlag; } };
      onProgress('Membaca template…', 2);
      const template = await this.inlineParsed(tpl.hash, 'template', s, ctx);
      const soFiles = [];
      for (let i = 0; i < soList.length; i++) {
        if (this.cancelFlag) throw cancelErr();
        onProgress('Membaca file SO ' + (i + 1) + ' / ' + soList.length + '…', 4 + Math.round((i / soList.length) * 6));
        soFiles.push(await this.inlineParsed(soList[i].hash, 'so', s, ctx));
      }
      const match = await KA.Matching.runMatching(template, soFiles, s, { onProgress: function (m, p) { onProgress(m, 10 + Math.round((p || 0) * 0.85)); }, isCancelled: ctx.isCancelled });
      const analysis = KA.Analysis.analyze(match, template, soFiles);
      this.inlineCache.last = { templateHash: tpl.hash, template, match, analysis, soFiles, settings: s };
      return KA.Analysis.packResult(template, match, analysis, soFiles);
    },
    exportFile: async function (s, processedAt, onProgress) {
      if (this.mode === 'worker') return this.call('export', { settings: s, processedAt }, onProgress);
      const L = this.inlineCache.last;
      if (!L) throw new Error('Belum ada hasil proses.');
      const f = this.inlineCache.files.get(L.templateHash);
      return KA.Export.exportWorkbook(f.buf, {
        template: L.template, match: L.match, analysis: L.analysis, settings: Object.assign({}, L.settings, s),
        soNames: L.soFiles.map(function (x) { return x.fileName; }), templateName: f.name, processedAt,
      }, onProgress);
    },
    cancel: async function () {
      if (this.mode === 'worker' && this.worker) {
        this.worker.terminate();
        this.worker = null;
        this.pending.forEach(function (p) { p.rej(cancelErr()); });
        this.pending.clear();
        try { await this.startWorker(); } catch (e) { this.mode = 'inline'; this.sheetjs = await this.loadSheetJSInline(); renderEngine(); }
      } else {
        this.cancelFlag = true;
      }
    },
  };

  function renderEngine() {
    const sj = Runner.sheetjs && Runner.sheetjs.ok ? 'SheetJS ' + (Runner.sheetjs.version || '') : 'pembaca bawaan (JSZip)';
    $('#engineInfo').textContent = 'Mesin: ' + (Runner.mode === 'worker' ? 'Web Worker' : 'thread utama') + ' · ' + sj;
    $('#engineInfo').title = Runner.mode === 'worker' ? 'Pemrosesan berat berjalan di Web Worker sehingga UI tidak membeku.' : 'Web Worker tidak tersedia (mis. dibuka via file://). Pemrosesan berjalan bertahap di thread utama. Gunakan Live Server agar memakai Web Worker.';
  }

  // ================================================================ navigasi
  const PAGES = {
    dashboard: ['Dashboard', 'Ringkasan hasil komper terakhir'],
    upload: ['Upload File', 'Template komper & file hasil Stock Opname'],
    process: ['Proses Komper', 'Pencocokan Odoo → SAP → verifikasi nama'],
    results: ['Hasil Pencocokan', 'Preview sebelum download'],
    issues: ['Analisa Masalah', 'Setiap masalah beserta penyebabnya'],
    history: ['Riwayat Proses', 'Proses sebelumnya di perangkat ini'],
    settings: ['Pengaturan', 'Konfigurasi sumber data, pencocokan & export'],
  };
  function route() {
    let page = (location.hash || '#dashboard').slice(1);
    if (!PAGES[page]) page = 'dashboard';
    Object.keys(PAGES).forEach(function (p) { $('#page-' + p).hidden = p !== page; });
    $$('.nav a').forEach(function (a) { a.classList.toggle('active', a.dataset.page === page); });
    $('#pageTitle').textContent = PAGES[page][0];
    $('#pageSub').textContent = PAGES[page][1];
    closeDrawer();
    if (page === 'process') renderProcess();
    if (page === 'history') renderHistory();
    if (page === 'settings') fillSettingsForm();
    window.scrollTo(0, 0);
  }
  function closeDrawer() { $('#sidebar').classList.remove('open'); $('#scrim').hidden = true; }

  // ================================================================ upload
  function setupDrop(zoneSel, inputSel, kind) {
    const zone = $(zoneSel), input = $(inputSel);
    zone.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
    ['dragenter', 'dragover'].forEach(function (ev) { zone.addEventListener(ev, function (e) { e.preventDefault(); zone.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { zone.addEventListener(ev, function (e) { e.preventDefault(); zone.classList.remove('over'); }); });
    zone.addEventListener('drop', function (e) { handleFiles(Array.from(e.dataTransfer.files || []), kind); });
    input.addEventListener('change', function () { handleFiles(Array.from(input.files || []), kind); input.value = ''; });
  }

  async function handleFiles(files, kind) {
    if (state.running) { toast('Tunggu proses selesai atau batalkan terlebih dahulu.', 'warn'); return; }
    if (!files.length) return;
    if (kind === 'template' && files.length > 1) toast('Template hanya satu file — file pertama yang dipakai.', 'warn');
    const list = kind === 'template' ? files.slice(0, 1) : files;
    for (const file of list) await addFile(file, kind);
  }

  async function addFile(file, kind) {
    const entry = { id: Math.random().toString(36).slice(2), name: file.name, size: file.size, kind, status: 'checking', info: null, error: null, buf: null, hash: null };
    if (file.size > MAX_FILE) { toast('"' + file.name + '" terlalu besar (' + fmtSize(file.size) + '). Maksimal 200 MB.', 'error'); return; }
    try {
      entry.buf = await file.arrayBuffer();
      KA.Excel.detectFormat(entry.buf, file.name);
      if (kind === 'template' && !/\.(xlsx|xlsm)$/i.test(file.name)) {
        throw Object.assign(new Error('Template harus .xlsx atau .xlsm agar format asli dapat dipertahankan 100%. Buka file di Excel lalu "Save As" .xlsx.'), { code: 'FORMAT' });
      }
      entry.hash = await hashBuffer(entry.buf);
    } catch (e) {
      entry.status = 'error'; entry.error = e.message;
    }
    if (entry.hash) {
      const all = (state.template ? [state.template] : []).concat(state.so);
      const dup = all.find(function (f) { return f.hash === entry.hash && !(kind === 'template' && f === state.template); });
      if (dup) { toast('File "' + file.name + '" identik dengan "' + dup.name + '" yang sudah diunggah — diabaikan agar data tidak terhitung ganda.', 'warn', 6000); return; }
    }
    if (kind === 'template') { if (state.template && state.template.hash) Runner.forget(state.template.hash); state.template = entry; }
    else state.so.push(entry);
    invalidateResult();
    renderUpload();
    if (entry.status === 'error') return;
    try {
      entry.info = await Runner.inspect(entry, kind);
      entry.status = 'ok';
      const w = [];
      if (kind === 'template') entry.info.sheets.forEach(function (s) { w.push.apply(w, s.warnings); });
      else w.push.apply(w, entry.info.warnings || []);
      entry.warnings = w;
    } catch (e) {
      entry.status = 'error'; entry.error = e.message;
      if (e.code === 'CANCELLED') entry.error = 'Validasi dibatalkan. Unggah ulang file.';
    }
    renderUpload();
  }

  function removeFile(id) {
    if (state.running) return;
    if (state.template && state.template.id === id) { if (state.template.hash) Runner.forget(state.template.hash); state.template = null; }
    state.so = state.so.filter(function (f) { if (f.id === id && f.hash) Runner.forget(f.hash); return f.id !== id; });
    invalidateResult();
    renderUpload();
  }

  function invalidateResult() {
    if (state.result) { state.result = null; state.lastExport = null; renderAll(); toast('File berubah — hasil sebelumnya dihapus dari tampilan. Proses ulang untuk hasil baru.', '', 3500); }
  }

  function mapHtml(cols, labels) {
    return '<dl class="map">' + Object.keys(labels).filter(function (k) { return cols[k]; }).map(function (k) { return '<dt>' + labels[k] + '</dt><dd>' + esc(cols[k]) + '</dd>'; }).join('') + '</dl>';
  }

  function fileCard(f) {
    const pill = f.status === 'ok' ? '<span class="pill s-green">Valid</span>' : f.status === 'error' ? '<span class="pill s-red">Ditolak</span>' : '<span class="spinner" aria-label="memeriksa"></span>';
    let body = '';
    if (f.status === 'checking') body = '<div class="file-body">Memeriksa struktur & mendeteksi header…</div>';
    else if (f.status === 'error') body = '<div class="file-body"><span class="err">' + esc(f.error) + '</span></div>';
    else if (f.kind === 'template') {
      const i = f.info;
      const total = i.sheets.reduce(function (s, x) { return s + x.rows; }, 0);
      body = '<div class="file-body">' + i.sheets.length + ' sheet template · ' + NF.format(total) + ' SKU' +
        '<div class="sheet-tags">' + i.sheets.map(function (s) { return '<span class="tag">' + esc(s.name) + ' · ' + s.rows + '</span>'; }).join('') +
        i.skippedSheets.map(function (s) { return '<span class="tag skip" title="' + esc(s.reason) + '">' + esc(s.name) + '</span>'; }).join('') + '</div>' +
        (f.warnings && f.warnings.length ? '<div class="warn-text" style="margin-top:6px">' + f.warnings.map(esc).join('<br>') + '</div>' : '') +
        '<details><summary>Deteksi kolom</summary>' + i.sheets.map(function (s) {
          return '<div style="margin-top:8px"><b>' + esc(s.name) + '</b> — header baris ' + s.headerRow + (s.skippedRows ? ', ' + s.skippedRows + ' baris non-SKU (total/subtotal) dilewati' : '') +
            mapHtml(s.columns, { kode: 'KODE ITEM', nama: 'NAMA PRODUK', pricelist: 'PRICELIST MT', hasilSo: 'HASIL SO', nominalSo: 'NOMINAL SO', kantor: 'KANTOR', selisih: 'SELISIH' }) + '</div>';
        }).join('') + (i.skippedSheets.length ? '<div class="muted">Dilewati: ' + i.skippedSheets.map(function (s) { return esc(s.name) + ' (' + esc(s.reason) + ')'; }).join('; ') + '</div>' : '') + '</details></div>';
    } else {
      const i = f.info;
      body = '<div class="file-body">' + NF.format(i.rows) + ' baris data · ' + i.sheets.length + ' sheet' + (i.engine === 'sheetjs' ? ' · SheetJS' : '') +
        (f.warnings && f.warnings.length ? '<div class="warn-text">' + f.warnings.map(esc).join('<br>') + '</div>' : '') +
        '<details><summary>Deteksi kolom</summary>' + i.sheets.map(function (s) {
          return '<div style="margin-top:8px"><b>' + esc(s.name) + '</b> — header baris ' + s.headerRow + ', ' + s.rows + ' baris' +
            mapHtml(s.columns, { odoo: 'productOdooCode', sap: 'productSapCode', name: 'productName', qty: 'Kuantitas' }) + '</div>';
        }).join('') + (i.skippedSheets.length ? '<div class="muted">Dilewati: ' + i.skippedSheets.map(function (s) { return esc(s.name) + ' (' + esc(s.reason) + ')'; }).join('; ') + '</div>' : '') + '</details></div>';
    }
    return '<div class="file"><div class="file-top">' + pill + '<span class="file-name" title="' + esc(f.name) + '">' + esc(f.name) + '</span><span class="file-size">' + fmtSize(f.size) + '</span>' +
      '<button class="icon-btn" data-remove="' + f.id + '" aria-label="Hapus ' + esc(f.name) + '"' + (state.running ? ' disabled' : '') + '><svg viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18"/></svg></button></div>' + body + '</div>';
  }

  function readyFiles() {
    return { tpl: state.template && state.template.status === 'ok' ? state.template : null, so: state.so.filter(function (f) { return f.status === 'ok'; }) };
  }

  function renderUpload() {
    $('#listTemplate').innerHTML = state.template ? fileCard(state.template) : '';
    $('#listSo').innerHTML = state.so.map(fileCard).join('');
    const r = readyFiles();
    const checking = (state.template && state.template.status === 'checking') || state.so.some(function (f) { return f.status === 'checking'; });
    const ok = r.tpl && r.so.length && !checking;
    $('#toProcess').setAttribute('aria-disabled', ok ? 'false' : 'true');
    $('#uploadHint').textContent = checking ? 'Memeriksa file…' : ok ? 'Siap diproses: 1 template, ' + r.so.length + ' file SO' + (state.so.length > r.so.length ? ' (' + (state.so.length - r.so.length) + ' file ditolak, tidak ikut diproses)' : '') + '.' : 'Unggah template dan minimal satu file SO yang valid.';
    const n = (state.template ? 1 : 0) + state.so.length;
    $('#navUploadBadge').hidden = !n;
    $('#navUploadBadge').textContent = n;
    renderProcess();
  }

  // ================================================================ proses
  function settingsLabel() {
    return [
      ['Sumber qty', settings.qtyColumn + (settings.qtyColumn !== 'qtyFix' ? ' ⚠' : '')],
      ['Kode SAP', settings.sapStripLeadingZeros ? 'utuh; nol di depan diabaikan saat membandingkan' : 'utuh, persis'],
      ['Duplikat', settings.duplicateMode === 'sum' ? 'jumlahkan qtyFix' : 'tandai & kosongkan'],
      ['Nama beda varian', settings.fillOnNameMismatch ? 'tetap isi (kuning)' : 'tahan (kosong)'],
      ['Tidak ditemukan', settings.unmatchedFill === 'zero' ? 'isi 0' : 'biarkan kosong'],
      ['NOMINAL SO', { auto: 'otomatis (pertahankan rumus)', value: 'nilai', formula: 'rumus' }[settings.nominalMode]],
    ];
  }
  function renderProcess() {
    const r = readyFiles();
    $('#procFiles').innerHTML = '<dt>Template</dt><dd>' + (r.tpl ? esc(r.tpl.name) : '<span class="muted">belum ada</span>') + '</dd>' +
      '<dt>File SO</dt><dd>' + (r.so.length ? r.so.map(function (f) { return esc(f.name) + ' <span class="muted">(' + NF.format(f.info.rows) + ' baris)</span>'; }).join('<br>') : '<span class="muted">belum ada</span>') + '</dd>';
    $('#procSettings').innerHTML = settingsLabel().map(function (kv) { return '<dt>' + kv[0] + '</dt><dd>' + esc(kv[1]) + '</dd>'; }).join('');
    $('#procQtyCol').textContent = settings.qtyColumn;
    $('#btnProcess').disabled = state.running || !(r.tpl && r.so.length) || state.so.some(function (f) { return f.status === 'checking'; });
  }

  function comboKey(tpl, so) {
    const s = ['qtyColumn', 'sapStripLeadingZeros', 'duplicateMode', 'fillOnNameMismatch', 'unmatchedFill', 'nameThreshold'].map(function (k) { return settings[k]; }).join('|');
    return tpl.hash + '#' + so.map(function (f) { return f.hash; }).sort().join(',') + '#' + s;
  }

  function setProgress(msg, pct) {
    $('#progressMsg').textContent = msg || '';
    const fill = $('#progressFill');
    if (pct === null || pct === undefined) { fill.classList.add('indeterminate'); $('#progressPct').textContent = ''; }
    else { fill.classList.remove('indeterminate'); fill.style.width = Math.max(0, Math.min(100, pct)) + '%'; $('#progressPct').textContent = Math.round(pct) + '%'; }
  }
  function log(msg) {
    const li = document.createElement('li');
    li.textContent = new Date().toLocaleTimeString('id-ID') + '  ' + msg;
    $('#procLog').appendChild(li);
    $('#procLog').scrollTop = 1e9;
  }

  async function startProcess() {
    const r = readyFiles();
    if (!r.tpl || !r.so.length || state.running) return;
    const combo = comboKey(r.tpl, r.so);
    try {
      const prev = await DB.byCombo(combo);
      if (prev && prev.length) {
        const last = prev[prev.length - 1];
        const go = await confirmDialog('File sudah pernah diproses', 'Kombinasi template, file SO, dan pengaturan yang sama sudah diproses pada ' + last.at + '. Proses lagi? (Hasil lama tetap ada di Riwayat.)', 'Proses lagi');
        if (!go) return;
      }
    } catch (e) { /* IndexedDB tidak tersedia: lanjut */ }

    state.running = true;
    $('#btnProcess').disabled = true;
    $('#btnCancel').hidden = false;
    $('#progress').hidden = false;
    $('#procResult').hidden = true;
    $('#procLog').innerHTML = '';
    renderUpload();
    setProgress('Menyiapkan…', 0);
    log('Mulai proses: ' + r.tpl.name + ' + ' + r.so.length + ' file SO (mode ' + (Runner.mode === 'worker' ? 'Web Worker' : 'thread utama') + ')');
    const t0 = performance.now();
    let lastMsg = '';
    const onProgress = function (msg, pct) { setProgress(msg, pct); if (msg && msg.split(':')[0] !== lastMsg.split(':')[0]) log(msg); lastMsg = msg || ''; };
    const runSettings = Object.assign({}, settings);
    try {
      const result = await Runner.process(r.tpl, r.so, runSettings, onProgress);
      state.processedAt = nowStr();
      state.result = result;
      state.filter = 'ALL'; state.sheet = 'ALL'; state.q = ''; state.page = 1; state.issue = null;
      log('Pencocokan selesai dalam ' + ((performance.now() - t0) / 1000).toFixed(1) + ' dtk.');
      setProgress('Membuat file Excel hasil…', null);
      const out = await Runner.exportFile(exportSettings(), state.processedAt, function (m) { setProgress(m, null); });
      state.lastExport = out;
      state.lastExportSig = JSON.stringify(exportSettings());
      log('File hasil siap: ' + out.fileName + ' (' + fmtSize(out.data.byteLength) + ')');
      out.warnings.forEach(function (w) { log('PERINGATAN: ' + w); });
      setProgress('Selesai', 100);
      await saveHistory(combo, r, result, out, runSettings);
      showProcessResult();
      renderAll();
      toast('Proses komper selesai.', 'ok');
    } catch (e) {
      const box = $('#procResult');
      box.hidden = false;
      if (e.code === 'CANCELLED') {
        box.className = 'result-box cancel';
        box.innerHTML = '<b>Proses dibatalkan.</b> Tidak ada data yang diubah. File tetap tersimpan di halaman Upload.';
        log('Dibatalkan oleh pengguna.');
      } else {
        box.className = 'result-box error';
        box.innerHTML = '<b>Proses gagal.</b> ' + esc(e.message);
        log('GAGAL: ' + e.message);
      }
      $('#progress').hidden = true;
    } finally {
      state.running = false;
      $('#btnCancel').hidden = true;
      renderUpload();
    }
  }

  function exportSettings() {
    return { nominalMode: settings.nominalMode, hasilFormulaPolicy: settings.hasilFormulaPolicy, addReportSheets: true };
  }

  function showProcessResult() {
    const st = state.result.analysis.stats;
    const box = $('#procResult');
    box.hidden = false;
    box.className = 'result-box';
    box.innerHTML = '<b>Selesai.</b> ' + NF.format(st.matchOdoo + st.matchSap) + ' dari ' + NF.format(st.templateSku) + ' SKU cocok (' + st.matchRate + '%) · ' +
      NF.format(st.review) + ' perlu pemeriksaan · ' + NF.format(st.notFound) + ' tidak ditemukan · ' + NF.format(st.duplicate) + ' duplikat · Total nominal ' + rp(st.totalNominal) +
      (state.lastExport && state.lastExport.warnings.length ? '<br><span>' + state.lastExport.warnings.length + ' peringatan export — lihat Analisa Masalah.</span>' : '') +
      '<div class="row"><a class="btn btn-ghost" href="#results">Lihat hasil pencocokan</a><a class="btn btn-ghost" href="#issues">Analisa masalah</a><button class="btn btn-primary" data-action="download">Unduh Excel</button></div>';
  }

  async function saveHistory(combo, r, result, out, runSettings) {
    try {
      const rec = {
        at: state.processedAt, combo,
        template: { name: r.tpl.name, hash: r.tpl.hash, size: r.tpl.size },
        so: r.so.map(function (f) { return { name: f.name, hash: f.hash, size: f.size }; }),
        stats: result.analysis.stats, settings: runSettings, warnings: out.warnings,
        outputName: out.fileName, hasOutput: !!settings.saveOutputs,
      };
      const id = await DB.addRun(rec);
      if (settings.saveOutputs) await DB.putOutput({ id, name: out.fileName, blob: new Blob([out.data], { type: 'application/octet-stream' }) });
    } catch (e) {
      log('Riwayat tidak tersimpan (IndexedDB tidak tersedia): ' + e.message);
    }
  }

  async function doDownload() {
    if (!state.result) { toast('Belum ada hasil untuk diunduh.', 'warn'); return; }
    try {
      const sig = JSON.stringify(exportSettings());
      if (!state.lastExport || state.lastExportSig !== sig) {
        toast('Membuat ulang file sesuai pengaturan export terbaru…');
        state.lastExport = await Runner.exportFile(exportSettings(), state.processedAt);
        state.lastExportSig = sig;
        renderIssues();
      }
      download(state.lastExport.data, state.lastExport.fileName);
      if (state.lastExport.warnings.length) toast(state.lastExport.warnings.length + ' peringatan export — lihat halaman Analisa Masalah.', 'warn', 5000);
    } catch (e) {
      toast('Gagal membuat file: ' + e.message, 'error', 7000);
    }
  }

  // ================================================================ dashboard
  function renderDashboard() {
    const has = !!state.result;
    $('#dashEmpty').hidden = has;
    $('#dashContent').hidden = !has;
    $('#topDownload').hidden = !has;
    if (!has) return;
    const R = state.result, st = R.analysis.stats;
    $('#dashMeta').innerHTML = '<span>Diproses <b>' + esc(state.processedAt) + '</b></span><span>Template <b>' + esc(state.template ? state.template.name : '') + '</b></span><span>File SO <b>' + R.soFiles.map(function (f) { return esc(f.name); }).join(', ') + '</b></span>';
    const k = function (label, value, sub, cls, filter, money) {
      return '<div class="kpi ' + (cls || '') + (filter ? ' clickable" data-filter="' + filter : '') + '"><div class="kpi-label">' + label + '</div><div class="kpi-value' + (money ? ' money' : '') + '">' + value + '</div><div class="kpi-sub">' + sub + '</div></div>';
    };
    $('#kpis').innerHTML = [
      k('Total SKU Template', NF.format(st.templateSku), st.templateSheets + ' sheet brand', '', 'ALL'),
      k('Total SKU Hasil SO', NF.format(st.soUniqueSku), NF.format(st.soRows) + ' baris dari ' + st.soFiles + ' file', ''),
      k('Cocok via Odoo', NF.format(st.matchOdoo), pct(st.matchOdoo, st.templateSku) + ' SKU template', 'green', 'MATCH_ODOO'),
      k('Cocok via SAP', NF.format(st.matchSap), pct(st.matchSap, st.templateSku) + ' SKU template', 'blue', 'MATCH_SAP'),
      k('SKU Tidak Ditemukan', NF.format(st.notFound), NF.format(st.soNotInTemplate) + ' produk SO tidak ada di template', 'red', 'NOT_FOUND'),
      k('SKU Duplikat', NF.format(st.duplicate), st.dupGroups + ' grup kode duplikat', 'red', 'DUPLICATE'),
      k('Perlu Pemeriksaan', NF.format(st.review), 'cek manual sebelum final', 'yellow', 'REVIEW'),
      k('Total Qty Fix', NF.format(st.totalQtyFilled), 'ditulis ke template · semua SO: ' + NF.format(st.totalQtySo), ''),
      k('Total Nominal SO', rp(st.totalNominal), 'HASIL SO × PRICELIST MT', '', null, true),
    ].join('');
    const parts = [['MATCH_ODOO', st.matchOdoo], ['MATCH_SAP', st.matchSap], ['REVIEW', st.review], ['DUPLICATE', st.duplicate], ['NOT_FOUND', st.notFound]];
    $('#statusBar').innerHTML = parts.map(function (p) { return p[1] ? '<span style="width:' + (p[1] / Math.max(1, st.templateSku) * 100) + '%;background:' + STATUS_META[p[0]].color + '" title="' + STATUS_META[p[0]].label + ': ' + p[1] + '"></span>' : ''; }).join('');
    $('#statusLegend').innerHTML = parts.map(function (p) { return '<div><i style="background:' + STATUS_META[p[0]].color + '"></i>' + STATUS_META[p[0]].label + ' <b>' + NF.format(p[1]) + '</b></div>'; }).join('');
    const top = R.analysis.issues.filter(function (i) { return i.count && ['ODOO_FOUND', 'SAP_USED', 'QTY_ZERO', 'FORMAT_DIFF'].indexOf(i.code) < 0; }).sort(function (a, b) { return b.count - a.count; }).slice(0, 6);
    $('#topIssues').innerHTML = top.length ? top.map(function (i) { return '<li data-issue="' + i.code + '"><span class="pill ' + colorCls(i.color) + '">' + i.no + '</span><span class="t">' + esc(i.title) + '</span><b>' + NF.format(i.count) + '</b></li>'; }).join('') : '<li>Tidak ada masalah.</li>';
    const rows = R.analysis.perSheet;
    const sum = function (k2) { return rows.reduce(function (s, x) { return s + x[k2]; }, 0); };
    $('#brandTable').innerHTML = '<thead><tr><th>Sheet / Brand</th><th class="num">SKU</th><th class="num">Odoo</th><th class="num">SAP</th><th class="num">Periksa</th><th class="num">Duplikat</th><th class="num">Tidak ditemukan</th><th class="num">Qty</th><th class="num">Nominal SO</th></tr></thead><tbody>' +
      rows.map(function (p) { return '<tr><td>' + esc(p.sheet) + '</td><td class="num">' + num(p.sku) + '</td><td class="num">' + num(p.odoo) + '</td><td class="num">' + num(p.sap) + '</td><td class="num">' + num(p.review) + '</td><td class="num">' + num(p.duplicate) + '</td><td class="num">' + num(p.notFound) + '</td><td class="num">' + num(p.qty) + '</td><td class="num">' + rp(p.nominal) + '</td></tr>'; }).join('') +
      '</tbody><tfoot><tr><td>Total</td><td class="num">' + num(sum('sku')) + '</td><td class="num">' + num(sum('odoo')) + '</td><td class="num">' + num(sum('sap')) + '</td><td class="num">' + num(sum('review')) + '</td><td class="num">' + num(sum('duplicate')) + '</td><td class="num">' + num(sum('notFound')) + '</td><td class="num">' + num(sum('qty')) + '</td><td class="num">' + rp(sum('nominal')) + '</td></tr></tfoot>';
  }
  function pct(a, b) { return b ? (Math.round(a / b * 1000) / 10) + '%' : '0%'; }
  function colorCls(c) { return { green: 's-green', blue: 's-blue', yellow: 's-yellow', red: 's-red', gray: 's-gray' }[c] || 's-gray'; }

  // ================================================================ hasil
  const FILTERS = [
    ['ALL', 'Semua produk', null], ['MATCH_ODOO', 'Odoo cocok', '#1e7b46'], ['MATCH_SAP', 'SAP cocok', '#1f5fae'],
    ['NOT_FOUND', 'Tidak ditemukan', '#b42318'], ['DUPLICATE', 'Duplikat', '#e0645a'], ['REVIEW', 'Perlu pemeriksaan', '#d29a00'],
  ];
  function matchFilter(r, f) {
    if (f === 'ALL') return true;
    if (f === 'DUPLICATE') return r.status === 'DUPLICATE' || r.dupSummed;
    return r.status === f;
  }
  function filteredRows() {
    const q = state.q.trim().toUpperCase();
    return state.result.rows.filter(function (r) {
      if (!matchFilter(r, state.filter)) return false;
      if (state.sheet !== 'ALL' && r.sheet !== state.sheet) return false;
      if (q && String(r.kode).toUpperCase().indexOf(q) < 0 && String(r.nama).toUpperCase().indexOf(q) < 0 && String(r.kodeKey).indexOf(q) < 0) return false;
      return true;
    });
  }
  function renderResults() {
    const has = !!state.result;
    $('#resEmpty').hidden = has;
    $('#resContent').hidden = !has;
    if (!has) return;
    const R = state.result;
    $('#filterChips').innerHTML = FILTERS.map(function (f) {
      const c = R.rows.filter(function (r) { return matchFilter(r, f[0]); }).length;
      return '<button class="chip' + (state.filter === f[0] ? ' active' : '') + '" data-f="' + f[0] + '" role="tab" aria-selected="' + (state.filter === f[0]) + '">' + (f[2] ? '<i style="background:' + f[2] + '"></i>' : '') + f[1] + ' <b>' + NF.format(c) + '</b></button>';
    }).join('');
    const sel = $('#sheetFilter');
    sel.innerHTML = '<option value="ALL">Semua sheet</option>' + R.templateSheets.map(function (s) { return '<option' + (state.sheet === s ? ' selected' : '') + '>' + esc(s) + '</option>'; }).join('');
    $('#searchBox').value = state.q;
    const rows = filteredRows();
    const pages = Math.max(1, Math.ceil(rows.length / state.pageSize));
    if (state.page > pages) state.page = pages;
    const slice = rows.slice((state.page - 1) * state.pageSize, state.page * state.pageSize);
    $('#resultTable').innerHTML = '<thead><tr><th>KODE ITEM</th><th>NAMA PRODUK</th><th class="num">PRICELIST MT</th><th class="num">HASIL SO</th><th class="num">NOMINAL SO</th><th>METODE PENCOCOKAN</th><th>STATUS</th><th>KETERANGAN MASALAH</th></tr></thead><tbody>' +
      (slice.length ? slice.map(function (r) {
        return '<tr class="' + ROW_CLASS[r.status] + '" data-row="' + r.id + '" tabindex="0"><td class="code" data-label="KODE ITEM">' + esc(r.kode) + '<div class="sub">' + esc(r.sheet) + ' · baris ' + r.rowNum + '</div></td><td class="wrap" data-label="NAMA PRODUK">' + esc(r.nama) + '</td><td class="num" data-label="PRICELIST MT">' + rp(r.pricelist) + '</td>' +
          '<td class="num' + (r.write ? '' : ' empty-val') + '" data-label="HASIL SO">' + (r.write ? num(r.hasilSo) : '—') + '</td><td class="num' + (r.write ? '' : ' empty-val') + '" data-label="NOMINAL SO">' + (r.write && r.nominalSo !== null ? rp(r.nominalSo) : '—') + '</td>' +
          '<td data-label="METODE">' + esc(r.methodLabel) + '</td><td data-label="STATUS"><span class="pill ' + STATUS_META[r.status].cls + '">' + esc(r.statusLabel) + '</span></td><td class="note" data-label="KETERANGAN">' + esc(shortNote(r)) + '</td></tr>';
      }).join('') : '<tr><td colspan="8" class="muted" style="text-align:center;padding:28px">Tidak ada baris yang cocok dengan filter.</td></tr>') + '</tbody>';
    $('#pager').innerHTML = '<span>' + (rows.length ? NF.format((state.page - 1) * state.pageSize + 1) + '–' + NF.format(Math.min(rows.length, state.page * state.pageSize)) + ' dari ' + NF.format(rows.length) : '0') + ' baris</span>' +
      '<div class="btns"><button class="btn btn-ghost btn-sm" data-page="prev"' + (state.page <= 1 ? ' disabled' : '') + '>‹ Sebelumnya</button><span style="align-self:center">Hal ' + state.page + ' / ' + pages + '</span><button class="btn btn-ghost btn-sm" data-page="next"' + (state.page >= pages ? ' disabled' : '') + '>Berikutnya ›</button></div>';
  }
  function shortNote(r) {
    const n = r.notes.filter(Boolean);
    return n.length ? n[0] + (n.length > 1 ? ' (+' + (n.length - 1) + ' catatan)' : '') : '';
  }

  function showDetail(id) {
    const r = state.result.rows[id];
    if (!r) return;
    $('#detailTitle').innerHTML = esc(r.sheet) + ' baris ' + r.rowNum + ' — <span class="pill ' + STATUS_META[r.status].cls + '">' + esc(r.statusLabel) + '</span>';
    const kv = function (pairs) { return '<dl class="kv">' + pairs.map(function (p) { return '<dt>' + p[0] + '</dt><dd>' + (p[2] ? p[1] : esc(p[1] === null || p[1] === undefined || p[1] === '' ? '—' : p[1])) + '</dd>'; }).join('') + '</dl>'; };
    let html = '<div class="audit-grid"><div class="audit-box"><h4>Template</h4>' + kv([
      ['KODE ITEM (asli)', '<code>' + esc(JSON.stringify(r.kode)) + '</code>', true], ['Kode normalisasi', r.kodeKey], ['Nama produk', r.nama], ['PRICELIST MT', rp(r.pricelist)],
      ['HASIL SO', r.write ? num(r.hasilSo) : 'tidak diisi'], ['NOMINAL SO', r.write && r.nominalSo !== null ? rp(r.nominalSo) : 'tidak diisi'], ['Metode', r.methodLabel],
      ['Rumus HASIL SO lama', r.hasilSoFormula || ''],
    ]) + '</div>';
    html += r.sources.length ? r.sources.map(function (s, i) {
      return '<div class="audit-box"><h4>Sumber file SO' + (r.sources.length > 1 ? ' #' + (i + 1) : '') + '</h4>' + kv([
        ['File', s.file], ['Sheet / baris', s.sheet + ' / ' + s.rowNum], ['productOdooCode', '<code>' + esc(JSON.stringify(s.odooRaw)) + '</code>', true],
        ['productSapCode', '<code>' + esc(JSON.stringify(s.sapRaw)) + '</code>', true], ['productName', s.name], ['qtyFix', s.qtyRaw === '' ? '(kosong)' : s.qtyRaw],
      ]) + '</div>';
    }).join('') : '<div class="audit-box"><h4>Sumber file SO</h4><p class="muted">Tidak ada baris SO yang cocok melalui kode Odoo maupun SAP.</p></div>';
    html += '</div>';
    if (r.candidates && r.candidates.length) {
      const kindLbl = { EXACT: 'Nama sama persis', SPELLING: 'Beda penulisan', SIZE_DIFF: 'Beda ukuran', VARIANT_DIFF: 'Beda varian' };
      html += '<h4 style="margin:16px 0 8px">Kandidat berdasarkan nama (saran, tidak diisi otomatis)</h4><div class="table-wrap"><table class="table"><thead><tr><th>Kemiripan</th><th>Nama SO</th><th>Odoo</th><th>SAP</th><th class="num">qtyFix</th><th>Lokasi</th></tr></thead><tbody>' +
        r.candidates.map(function (c) { return '<tr><td><span class="pill ' + (c.kind === 'EXACT' || c.kind === 'SPELLING' ? 's-yellow' : 's-gray') + '">' + kindLbl[c.kind] + '</span> ' + Math.round(c.score * 100) + '%</td><td>' + esc(c.name) + '</td><td class="code">' + esc(c.odooRaw) + '</td><td class="code">' + esc(c.sapRaw) + '</td><td class="num">' + esc(c.qtyRaw) + '</td><td>' + esc(c.file) + ' #' + c.rowNum + '</td></tr>'; }).join('') + '</tbody></table></div>';
    }
    html += '<ul class="audit-notes">' + r.notes.filter(Boolean).map(function (n) { return '<li>' + esc(n) + '</li>'; }).join('') + '</ul>';
    $('#detailBody').innerHTML = html;
    openModal($('#detailModal'));
  }

  // ================================================================ analisa
  function renderIssues() {
    const has = !!state.result;
    $('#issEmpty').hidden = has;
    $('#issContent').hidden = !has;
    const badge = $('#navIssueBadge');
    if (!has) { badge.hidden = true; return; }
    const issues = state.result.analysis.issues;
    const problems = state.result.analysis.stats.review + state.result.analysis.stats.notFound + state.result.analysis.stats.duplicate;
    badge.hidden = !problems; badge.textContent = problems;
    $('#issueGrid').innerHTML = issues.map(function (i) {
      return '<button class="issue c-' + i.color + (i.count ? '' : ' zero') + (state.issue === i.code ? ' active' : '') + '" data-issue="' + i.code + '"><div class="top"><span class="no">#' + i.no + '</span><span class="pill ' + colorCls(i.color) + '">' + { green: 'Berhasil', blue: 'SAP', yellow: 'Periksa', red: 'Masalah', gray: 'Info' }[i.color] + '</span><span class="count">' + NF.format(i.count) + '</span></div><div class="title">' + esc(i.title) + '</div><div class="cause">' + esc(i.cause) + '</div></button>';
    }).join('');
    const w = state.lastExport ? state.lastExport.warnings : [];
    $('#exportWarnCard').hidden = !w.length;
    $('#exportWarnList').innerHTML = w.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('');
    renderIssueDetail();
  }
  function renderIssueDetail() {
    const card = $('#issueDetail');
    const i = state.issue && state.result ? state.result.analysis.issues.find(function (x) { return x.code === state.issue; }) : null;
    card.hidden = !i;
    if (!i) return;
    $('#issueDetailTitle').textContent = '#' + i.no + ' ' + i.title + ' — ' + NF.format(i.count) + ' item';
    $('#issueDetailCause').textContent = 'Penyebab: ' + i.cause;
    const size = 100;
    const pages = Math.max(1, Math.ceil(i.items.length / size));
    if (state.issuePage > pages) state.issuePage = pages;
    const slice = i.items.slice((state.issuePage - 1) * size, state.issuePage * size);
    const isSo = i.items.length && i.items[0].file !== undefined;
    $('#issueTable').innerHTML = '<thead><tr><th>Lokasi</th><th>Kode</th>' + (isSo ? '<th>Odoo</th><th>SAP</th>' : '') + '<th>Nama produk</th>' + (isSo ? '<th class="num">qtyFix</th>' : '') + '<th>Keterangan penyebab</th></tr></thead><tbody>' +
      (slice.length ? slice.map(function (it) {
        return '<tr><td>' + esc(it.ref) + '</td><td class="code">' + esc(it.kode) + '</td>' + (isSo ? '<td class="code">' + esc(it.odoo) + '</td><td class="code">' + esc(it.sap) + '</td>' : '') + '<td class="wrap">' + esc(it.nama) + '</td>' + (isSo ? '<td class="num">' + esc(it.qty) + '</td>' : '') + '<td class="note">' + esc(it.info) + '</td></tr>';
      }).join('') : '<tr><td colspan="7" class="muted">Tidak ada item.</td></tr>') + '</tbody>';
    $('#issuePager').innerHTML = pages > 1 ? '<span>Hal ' + state.issuePage + ' / ' + pages + '</span><div class="btns"><button class="btn btn-ghost btn-sm" data-ipage="prev"' + (state.issuePage <= 1 ? ' disabled' : '') + '>‹</button><button class="btn btn-ghost btn-sm" data-ipage="next"' + (state.issuePage >= pages ? ' disabled' : '') + '>›</button></div>' : '';
  }

  // ================================================================ riwayat
  async function renderHistory() {
    let runs = [];
    try { runs = await DB.allRuns(); } catch (e) {
      $('#historyTable').innerHTML = '';
      $('#historyEmpty').hidden = false;
      $('#historyEmpty').innerHTML = '<p>Riwayat tidak tersedia di browser ini (IndexedDB diblokir / mode privat).</p>';
      return;
    }
    runs.sort(function (a, b) { return b.id - a.id; });
    $('#historyEmpty').hidden = runs.length > 0;
    $('#historyTable').innerHTML = runs.length ? '<thead><tr><th>Waktu</th><th>Template</th><th>File SO</th><th class="num">SKU</th><th class="num">Cocok</th><th class="num">Periksa</th><th class="num">Tidak ditemukan</th><th class="num">Nominal SO</th><th></th></tr></thead><tbody>' +
      runs.map(function (r) {
        const s = r.stats;
        return '<tr><td style="white-space:nowrap">' + esc(r.at) + '</td><td>' + esc(r.template.name) + '</td><td>' + r.so.map(function (f) { return esc(f.name); }).join('<br>') + '</td><td class="num">' + num(s.templateSku) + '</td><td class="num">' + num(s.matchOdoo + s.matchSap) + ' <span class="muted">(' + s.matchRate + '%)</span></td><td class="num">' + num(s.review) + '</td><td class="num">' + num(s.notFound) + '</td><td class="num">' + rp(s.totalNominal) + '</td>' +
          '<td style="white-space:nowrap">' + (r.hasOutput ? '<button class="btn btn-ghost btn-sm" data-hdl="' + r.id + '">Unduh</button> ' : '') + '<button class="btn btn-danger-ghost btn-sm" data-hdel="' + r.id + '">Hapus</button></td></tr>';
      }).join('') + '</tbody>' : '';
  }

  // ================================================================ pengaturan
  function fillSettingsForm() {
    const f = $('#settingsForm');
    const known = ['qtyFix', 'qtyOnHand', 'qtyAvailable', 'qtyAbsoluteDifference'];
    f.qtyColumn.value = known.indexOf(settings.qtyColumn) >= 0 ? settings.qtyColumn : '__custom';
    f.qtyCustom.hidden = f.qtyColumn.value !== '__custom';
    f.qtyCustom.value = known.indexOf(settings.qtyColumn) >= 0 ? '' : settings.qtyColumn;
    $('#qtyWarn').hidden = settings.qtyColumn === 'qtyFix';
    ['sapStripLeadingZeros', 'fillOnNameMismatch', 'useSheetJsCdn', 'saveOutputs'].forEach(function (k) { f[k].checked = !!settings[k]; });
    ['duplicateMode', 'unmatchedFill', 'nominalMode', 'hasilFormulaPolicy'].forEach(function (k) { f[k].value = settings[k]; });
    f.nameThreshold.value = settings.nameThreshold;
  }
  function readSettingsForm() {
    const f = $('#settingsForm');
    let qty = f.qtyColumn.value === '__custom' ? f.qtyCustom.value.trim() : f.qtyColumn.value;
    if (!qty) qty = 'qtyFix';
    const th = parseFloat(f.nameThreshold.value);
    return Object.assign({}, settings, {
      qtyColumn: qty,
      sapStripLeadingZeros: f.sapStripLeadingZeros.checked, fillOnNameMismatch: f.fillOnNameMismatch.checked,
      useSheetJsCdn: f.useSheetJsCdn.checked, saveOutputs: f.saveOutputs.checked,
      duplicateMode: f.duplicateMode.value, unmatchedFill: f.unmatchedFill.value, nominalMode: f.nominalMode.value, hasilFormulaPolicy: f.hasilFormulaPolicy.value,
      nameThreshold: isFinite(th) ? Math.min(0.95, Math.max(0.4, th)) : DEFAULTS.nameThreshold,
    });
  }
  async function applySettings(next) {
    const qtyChanged = next.qtyColumn !== settings.qtyColumn;
    const cdnChanged = next.useSheetJsCdn !== settings.useSheetJsCdn;
    const matchKeys = ['qtyColumn', 'sapStripLeadingZeros', 'duplicateMode', 'fillOnNameMismatch', 'unmatchedFill', 'nameThreshold'];
    const matchChanged = matchKeys.some(function (k) { return next[k] !== settings[k]; });
    settings = next;
    store.set('komper.settings', settings);
    fillSettingsForm();
    renderProcess();
    if (qtyChanged) {
      // validasi ulang file SO dengan kolom kuantitas baru
      for (const f of state.so) {
        if (!f.buf || !f.hash) continue;
        f.status = 'checking'; renderUpload();
        try { f.info = await Runner.inspect(f, 'so'); f.status = 'ok'; f.warnings = f.info.warnings || []; } catch (e) { f.status = 'error'; f.error = e.message; }
      }
      renderUpload();
    }
    if (cdnChanged && !(Runner.sheetjs && Runner.sheetjs.ok) && settings.useSheetJsCdn) {
      if (Runner.mode === 'worker') { await Runner.cancel(); } else { Runner.sheetjs = await Runner.loadSheetJSInline(); }
      renderEngine();
    }
    if (state.result && matchChanged) toast('Pengaturan pencocokan berubah — jalankan Proses Komper lagi agar hasil mengikuti pengaturan baru.', 'warn', 6000);
    else toast('Pengaturan disimpan.', 'ok');
  }

  // ================================================================ render all
  function renderAll() {
    renderDashboard();
    renderResults();
    renderIssues();
    renderProcess();
  }

  // ================================================================ events
  function bind() {
    window.addEventListener('hashchange', route);
    $('#menuBtn').addEventListener('click', function () { $('#sidebar').classList.add('open'); $('#scrim').hidden = false; });
    $('#scrim').addEventListener('click', closeDrawer);
    setupDrop('#dropTemplate', '#inputTemplate', 'template');
    setupDrop('#dropSo', '#inputSo', 'so');
    document.addEventListener('click', function (e) {
      const t = e.target.closest('[data-remove],[data-action],[data-filter],[data-f],[data-row],[data-page],[data-issue],[data-ipage],[data-hdl],[data-hdel],[data-close]');
      if (!t) return;
      if (t.dataset.remove) removeFile(t.dataset.remove);
      else if (t.dataset.action === 'download') doDownload();
      else if (t.dataset.filter) { state.filter = t.dataset.filter; state.page = 1; location.hash = '#results'; renderResults(); }
      else if (t.dataset.f) { state.filter = t.dataset.f; state.page = 1; renderResults(); }
      else if (t.dataset.row !== undefined) showDetail(parseInt(t.dataset.row, 10));
      else if (t.dataset.page && t.tagName === 'BUTTON') { state.page += t.dataset.page === 'next' ? 1 : -1; renderResults(); $('#resultTable').parentElement.scrollTop = 0; }
      else if (t.dataset.issue) { state.issue = t.dataset.issue; state.issuePage = 1; if (location.hash !== '#issues') location.hash = '#issues'; renderIssues(); setTimeout(function () { $('#issueDetail').scrollIntoView({ behavior: 'smooth', block: 'start' }); }, 50); }
      else if (t.dataset.ipage) { state.issuePage += t.dataset.ipage === 'next' ? 1 : -1; renderIssueDetail(); }
      else if (t.dataset.hdl) historyDownload(parseInt(t.dataset.hdl, 10));
      else if (t.dataset.hdel) historyDelete(parseInt(t.dataset.hdel, 10));
      else if (t.dataset.close !== undefined) t.closest('dialog').close();
    });
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' && e.target.matches && e.target.matches('tr[data-row]')) showDetail(parseInt(e.target.dataset.row, 10));
    });
    $('#toProcess').addEventListener('click', function (e) { if (this.getAttribute('aria-disabled') === 'true') e.preventDefault(); });
    $('#btnProcess').addEventListener('click', startProcess);
    $('#btnCancel').addEventListener('click', async function () {
      if (!state.running) return;
      setProgress('Membatalkan…', null);
      await Runner.cancel();
    });
    $('#btnDownload').addEventListener('click', doDownload);
    $('#topDownload').addEventListener('click', doDownload);
    $('#sheetFilter').addEventListener('change', function () { state.sheet = this.value; state.page = 1; renderResults(); });
    let tmr;
    $('#searchBox').addEventListener('input', function () { const v = this.value; clearTimeout(tmr); tmr = setTimeout(function () { state.q = v; state.page = 1; renderResults(); const sb = $('#searchBox'); sb.focus(); sb.setSelectionRange(v.length, v.length); }, 200); });
    $('#issueClose').addEventListener('click', function () { state.issue = null; renderIssues(); });
    $('#btnClearHistory').addEventListener('click', async function () {
      if (!(await confirmDialog('Hapus semua riwayat?', 'Semua catatan proses dan file hasil yang tersimpan di perangkat ini akan dihapus.', 'Hapus semua'))) return;
      try { await DB.clear(); renderHistory(); toast('Riwayat dihapus.', 'ok'); } catch (e) { toast('Gagal: ' + e.message, 'error'); }
    });
    const f = $('#settingsForm');
    f.qtyColumn.addEventListener('change', function () { f.qtyCustom.hidden = this.value !== '__custom'; $('#qtyWarn').hidden = this.value === 'qtyFix'; });
    f.addEventListener('submit', function (e) { e.preventDefault(); if (state.running) { toast('Tunggu proses selesai.', 'warn'); return; } applySettings(readSettingsForm()); });
    $('#btnResetSettings').addEventListener('click', function () { if (!state.running) applySettings(Object.assign({}, DEFAULTS)); });
    window.addEventListener('beforeunload', function (e) { if (state.running) { e.preventDefault(); e.returnValue = ''; } });
  }

  async function historyDownload(id) {
    try {
      const o = await DB.getOutput(id);
      if (!o) { toast('File hasil tidak tersimpan untuk proses ini.', 'warn'); return; }
      download(o.blob, o.name);
    } catch (e) { toast('Gagal mengambil file: ' + e.message, 'error'); }
  }
  async function historyDelete(id) {
    if (!(await confirmDialog('Hapus riwayat?', 'Catatan proses ini dan file hasilnya akan dihapus dari perangkat.', 'Hapus'))) return;
    try { await DB.delRun(id); renderHistory(); } catch (e) { toast('Gagal: ' + e.message, 'error'); }
  }

  // ================================================================ start
  bind();
  route();
  renderAll();
  renderUpload();
  Runner.init();
  if (!window.indexedDB) toast('IndexedDB tidak tersedia — Riwayat Proses tidak dapat disimpan.', 'warn');
  // untuk pengujian otomatis
  window.KomperApp = { state: state, Runner: Runner, getSettings: function () { return settings; } };
})();
