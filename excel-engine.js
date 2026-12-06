/*!
 * KOMPER AUTO — excel-engine.js
 * Membaca file Excel (template komper & hasil stock opname) + deteksi header otomatis.
 *
 * Mesin pembaca:
 *  - SheetJS (XLSX) bila tersedia (vendor/xlsx.full.min.js atau CDN) — mendukung .xlsx/.xlsm/.xls/.csv
 *  - Pembaca OOXML bawaan (JSZip) — selalu dipakai untuk TEMPLATE .xlsx/.xlsm agar alamat sel
 *    identik dengan mesin export, dan sebagai cadangan bila SheetJS tidak dapat dimuat (offline).
 */
(function (root, factory) {
  'use strict';
  const mod = factory(root);
  if (typeof module === 'object' && module.exports) module.exports = mod;
  root.KA = root.KA || {};
  root.KA.Excel = mod;
})(typeof self !== 'undefined' ? self : globalThis, function (root) {
  'use strict';

  const N = (root.KA && root.KA.Normalization) || (typeof require === 'function' ? require('./normalization.js') : null);
  const getJSZip = function () {
    if (root.JSZip) return root.JSZip;
    if (typeof require === 'function') { try { return require('./vendor/jszip.min.js'); } catch (e) { /* ignore */ } }
    throw new Error('Library JSZip tidak ditemukan (vendor/jszip.min.js).');
  };
  const getXLSX = function () { return root.XLSX || null; };

  const tick = function () { return new Promise(function (r) { setTimeout(r, 0); }); };

  class KomperError extends Error {
    constructor(code, message) { super(message); this.code = code; }
  }

  // ------------------------------------------------------------------ util XML
  function decodeXml(s) {
    if (!s) return '';
    return s.replace(/&(lt|gt|amp|quot|apos|#\d+|#x[0-9a-fA-F]+);/g, function (m, e) {
      switch (e) {
        case 'lt': return '<'; case 'gt': return '>'; case 'amp': return '&';
        case 'quot': return '"'; case 'apos': return "'";
        default: return e[1] === 'x' ? String.fromCodePoint(parseInt(e.slice(2), 16)) : String.fromCodePoint(parseInt(e.slice(1), 10));
      }
    }).replace(/_x([0-9A-Fa-f]{4})_/g, function (m, h) { return String.fromCharCode(parseInt(h, 16)); });
  }

  function parseAttrs(s) {
    const o = {};
    if (!s) return o;
    const re = /([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
    let m;
    while ((m = re.exec(s))) o[m[1]] = decodeXml(m[2] !== undefined ? m[2] : m[3]);
    return o;
  }

  function attrLocal(attrs, local) {
    if (attrs[local] !== undefined) return attrs[local];
    for (const k in attrs) { if (k.endsWith(':' + local)) return attrs[k]; }
    return undefined;
  }

  function resolvePath(base, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/');
    parts.pop();
    target.split('/').forEach(function (p) {
      if (p === '..') parts.pop(); else if (p !== '.') parts.push(p);
    });
    return parts.join('/');
  }

  function relsPathFor(partPath) {
    const i = partPath.lastIndexOf('/');
    return partPath.slice(0, i + 1) + '_rels/' + partPath.slice(i + 1) + '.rels';
  }

  function parseRels(xml) {
    const out = {};
    if (!xml) return out;
    const re = /<(?:\w+:)?Relationship\b([^>]*?)\/?>/g;
    let m;
    while ((m = re.exec(xml))) {
      const a = parseAttrs(m[1]);
      out[a.Id] = { id: a.Id, type: a.Type || '', target: a.Target || '', mode: a.TargetMode };
    }
    return out;
  }

  function cellRef(ref) {
    const m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(ref || '');
    if (!m) return null;
    return { c: N.colIndex(m[1]), r: parseInt(m[2], 10) };
  }

  // ------------------------------------------------------------------ format file
  function detectFormat(buf, fileName) {
    const u8 = new Uint8Array(buf, 0, Math.min(8, buf.byteLength));
    const ext = (fileName.split('.').pop() || '').toLowerCase();
    if (buf.byteLength === 0) throw new KomperError('EMPTY', 'File "' + fileName + '" kosong (0 byte).');
    if (u8[0] === 0x50 && u8[1] === 0x4B) return ext === 'xlsm' ? 'xlsm' : 'xlsx';
    if (u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0) return 'xls';
    if (ext === 'csv' || ext === 'txt') return 'csv';
    if (['xlsx', 'xlsm', 'xls'].indexOf(ext) >= 0) {
      throw new KomperError('CORRUPT', 'File "' + fileName + '" berekstensi .' + ext + ' tetapi isinya bukan file Excel yang valid (mungkin rusak atau terenkripsi).');
    }
    throw new KomperError('FORMAT', 'Format file "' + fileName + '" tidak didukung. Gunakan .xlsx, .xlsm, .xls, atau .csv.');
  }

  // ------------------------------------------------------------------ pembaca OOXML bawaan
  /**
   * Membaca workbook OOXML menggunakan JSZip.
   * Hasil: { engine:'builtin', sheets:[{ name, index, state, path, rows:[{ r, cells:[], f:{} }] }] }
   * rows berisi nomor baris absolut (1-based) dan cells berindeks kolom absolut (0-based).
   */
  async function readOoxml(buf, fileName, ctx) {
    const JSZip = getJSZip();
    let zip;
    try { zip = await JSZip.loadAsync(buf); } catch (e) {
      throw new KomperError('CORRUPT', 'File "' + fileName + '" rusak atau tidak dapat dibuka sebagai .xlsx (' + e.message + ').');
    }
    const readText = async function (p) { const f = zip.file(p); return f ? f.async('string') : null; };

    const rootRels = parseRels(await readText('_rels/.rels'));
    let wbPath = 'xl/workbook.xml';
    Object.values(rootRels).forEach(function (r) { if (/\/officeDocument$/.test(r.type)) wbPath = resolvePath('', r.target); });
    const wbXml = await readText(wbPath);
    if (!wbXml) {
      if (zip.file('EncryptionInfo') || zip.file('EncryptedPackage')) throw new KomperError('ENCRYPTED', 'File "' + fileName + '" dilindungi kata sandi. Buka proteksinya di Excel terlebih dahulu.');
      throw new KomperError('CORRUPT', 'File "' + fileName + '" tidak memiliki workbook.xml — bukan file Excel yang valid.');
    }
    const wbRels = parseRels(await readText(relsPathFor(wbPath)));

    // shared strings
    let shared = [];
    const ssRel = Object.values(wbRels).find(function (r) { return /\/sharedStrings$/.test(r.type); });
    if (ssRel) {
      const ssXml = await readText(resolvePath(wbPath, ssRel.target));
      if (ssXml) shared = parseSharedStrings(ssXml);
    }

    const sheets = [];
    const sheetRe = /<(?:\w+:)?sheet\b([^>]*?)\/?>/g;
    let m, idx = 0;
    while ((m = sheetRe.exec(wbXml))) {
      const a = parseAttrs(m[1]);
      const rid = attrLocal(a, 'id');
      const rel = wbRels[rid];
      const entry = { name: a.name, index: idx++, state: a.state || 'visible', rid, sheetId: a.sheetId, path: rel ? resolvePath(wbPath, rel.target) : null, isWorksheet: rel ? /\/worksheet$/.test(rel.type) : false, rows: [] };
      sheets.push(entry);
    }
    for (const sh of sheets) {
      if (ctx && ctx.isCancelled && ctx.isCancelled()) throw new KomperError('CANCELLED', 'Proses dibatalkan.');
      if (!sh.isWorksheet || !sh.path) continue; // chartsheet / dialogsheet
      const xml = await readText(sh.path);
      if (!xml) continue;
      sh.rows = parseSheetXml(xml, shared);
      await tick();
    }
    return { engine: 'builtin', format: 'xlsx', sheets, workbookPath: wbPath };
  }

  function parseSharedStrings(xml) {
    const out = [];
    const re = /<(?:\w+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g;
    let m;
    while ((m = re.exec(xml))) out.push(extractText(m[1] || ''));
    return out;
  }

  function extractText(inner) {
    const clean = inner.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
    let s = '';
    const re = /<(?:\w+:)?t\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?t>)/g;
    let m;
    while ((m = re.exec(clean))) s += decodeXml(m[1] || '');
    return s;
  }

  function sheetDataOf(xml) {
    const s = xml.search(/<(?:\w+:)?sheetData\b/);
    if (s < 0) return '';
    const e = xml.search(/<\/(?:\w+:)?sheetData>/);
    return e < 0 ? '' : xml.slice(s, e);
  }

  function parseSheetXml(xml, shared) {
    const data = sheetDataOf(xml);
    const rows = [];
    const rowRe = /<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g;
    const cRe = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
    let rm, lastR = 0;
    while ((rm = rowRe.exec(data))) {
      const ra = parseAttrs(rm[1]);
      const r = ra.r ? parseInt(ra.r, 10) : lastR + 1;
      lastR = r;
      if (!rm[2]) continue;
      const row = { r, cells: [], f: null };
      let cm, lastC = -1;
      cRe.lastIndex = 0;
      while ((cm = cRe.exec(rm[2]))) {
        const ca = parseAttrs(cm[1]);
        const ref = ca.r ? cellRef(ca.r) : null;
        const c = ref ? ref.c : lastC + 1;
        lastC = c;
        const inner = cm[2] || '';
        const vm = /<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v>/.exec(inner);
        const fm = /<(?:\w+:)?f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f>)/.exec(inner);
        const t = ca.t || 'n';
        let v = null;
        if (t === 's') { v = vm ? shared[parseInt(vm[1], 10)] : null; if (v === undefined) v = null; }
        else if (t === 'inlineStr') v = extractText(inner.replace(/<(?:\w+:)?f\b[\s\S]*?(?:\/>|<\/(?:\w+:)?f>)/, ''));
        else if (t === 'str') v = vm ? decodeXml(vm[1]) : '';
        else if (t === 'b') v = vm ? vm[1] === '1' : null;
        else if (t === 'e') v = vm ? decodeXml(vm[1]) : '#ERR';
        else if (t === 'd') v = vm ? decodeXml(vm[1]) : null;
        else if (vm) {
          const raw = vm[1].trim();
          v = (/^-?\d{16,}$/.test(raw)) ? raw : Number(raw);
          if (typeof v === 'number' && !isFinite(v)) v = raw;
        }
        row.cells[c] = v;
        if (fm) {
          row.f = row.f || {};
          const fa = parseAttrs(fm[1]);
          row.f[c] = { text: decodeXml(fm[2] || ''), shared: fa.t === 'shared', master: fa.t === 'shared' && !!fa.ref, array: fa.t === 'array' };
        }
      }
      rows.push(row);
    }
    return rows;
  }

  // ------------------------------------------------------------------ CSV bawaan
  function parseCsv(text) {
    if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
    const firstLine = text.split(/\r?\n/, 1)[0] || '';
    const counts = { ',': 0, ';': 0, '\t': 0, '|': 0 };
    let q = false;
    for (const ch of firstLine) { if (ch === '"') q = !q; else if (!q && counts[ch] !== undefined) counts[ch]++; }
    const delim = Object.keys(counts).sort(function (a, b) { return counts[b] - counts[a]; })[0];
    const rows = [];
    let row = [], field = '', inQ = false, r = 1;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQ) {
        if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else inQ = false; }
        else field += ch;
      } else if (ch === '"') inQ = true;
      else if (ch === delim) { row.push(field); field = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(field); field = '';
        rows.push({ r: r++, cells: row.map(function (x) { return x === '' ? null : x; }), f: null });
        row = [];
      } else field += ch;
    }
    if (field !== '' || row.length) { row.push(field); rows.push({ r: r++, cells: row.map(function (x) { return x === '' ? null : x; }), f: null }); }
    return rows;
  }

  // ------------------------------------------------------------------ pembaca SheetJS
  function readWithSheetJS(XLSX, buf, fileName, format) {
    let wb;
    try {
      wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellFormula: true, cellHTML: false, cellText: false, cellDates: false, raw: format === 'csv', dense: false });
    } catch (e) {
      throw new KomperError('CORRUPT', 'File "' + fileName + '" rusak atau tidak dapat dibaca (' + e.message + ').');
    }
    const sheets = wb.SheetNames.map(function (name, index) {
      const ws = wb.Sheets[name];
      const byRow = new Map();
      Object.keys(ws).forEach(function (k) {
        if (k[0] === '!') return;
        const a = XLSX.utils.decode_cell(k);
        const cell = ws[k];
        let row = byRow.get(a.r + 1);
        if (!row) { row = { r: a.r + 1, cells: [], f: null }; byRow.set(a.r + 1, row); }
        let v = cell.v === undefined ? null : cell.v;
        if (cell.t === 'e') v = cell.w || '#ERR';
        row.cells[a.c] = v;
        if (cell.f) { row.f = row.f || {}; row.f[a.c] = { text: cell.f, shared: false, master: false, array: !!cell.F }; }
      });
      const rows = Array.from(byRow.values()).sort(function (x, y) { return x.r - y.r; });
      const hidden = wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets[index] && wb.Workbook.Sheets[index].Hidden;
      return { name, index, state: hidden ? 'hidden' : 'visible', rows, isWorksheet: true };
    });
    return { engine: 'sheetjs', format, sheets };
  }

  /**
   * Membaca workbook apa pun.
   * opts.preferBuiltin: paksa pembaca bawaan untuk xlsx/xlsm.
   */
  async function readWorkbook(buf, fileName, opts, ctx) {
    opts = opts || {};
    const format = detectFormat(buf, fileName);
    const XLSX = getXLSX();
    if ((format === 'xlsx' || format === 'xlsm') && (opts.preferBuiltin || !XLSX)) {
      const wb = await readOoxml(buf, fileName, ctx);
      wb.format = format;
      return wb;
    }
    if (format === 'csv' && !XLSX) {
      const text = new TextDecoder('utf-8').decode(buf);
      return { engine: 'builtin', format, sheets: [{ name: fileName.replace(/\.[^.]+$/, ''), index: 0, state: 'visible', isWorksheet: true, rows: parseCsv(text) }] };
    }
    if (!XLSX) {
      throw new KomperError('NEED_SHEETJS', 'File "' + fileName + '" berformat .xls (Excel 97-2003). Format ini membutuhkan SheetJS. Letakkan vendor/xlsx.full.min.js, aktifkan CDN SheetJS di Pengaturan, atau simpan ulang file sebagai .xlsx.');
    }
    return readWithSheetJS(XLSX, buf, fileName, format);
  }

  // ------------------------------------------------------------------ deteksi header
  const TEMPLATE_FIELDS = {
    kode: ['kodeitem', 'kode', 'kodebarang', 'kodeproduk', 'itemcode', 'kodesku', 'sku', 'productcode', 'kodeartikel', 'article'],
    nama: ['namaproduk', 'namabarang', 'namaitem', 'nama', 'productname', 'deskripsi', 'description', 'itemname'],
    pricelist: ['pricelistmt', 'pricelist', 'hargamt', 'hargapricelist', 'harga', 'price', 'hargajual'],
    hasilSo: ['hasilso', 'qtyso', 'hasilstockopname', 'hasilstokopname', 'qtyfisik', 'fisik', 'so'],
    nominalSo: ['nominalso', 'nilaiso', 'rpso', 'amountso', 'nominalhasilso'],
    kantor: ['kantor', 'stokkantor', 'qtykantor', 'stoksistem', 'sistem'],
    selisih: ['selisih', 'selisihqty', 'variance', 'diff'],
  };
  const SO_FIELDS = {
    odoo: ['productodoocode', 'odoocode', 'kodeodoo', 'productdefaultcode', 'defaultcode', 'internalreference', 'odoo'],
    sap: ['productsapcode', 'sapcode', 'kodesap', 'materialsap', 'sap', 'materialcode'],
    name: ['productname', 'namaproduk', 'name', 'nama', 'product', 'produk'],
  };
  // Kolom kuantitas yang TIDAK boleh dipakai otomatis (lihat spesifikasi D).
  const FORBIDDEN_QTY = ['qtyabsolutedifference', 'qtyonhand', 'qtyavailable'];

  function matchField(key, synonyms) {
    if (!key) return 0;
    for (const s of synonyms) {
      if (key === s) return 3;
    }
    for (const s of synonyms) {
      if (s.length >= 5 && key.startsWith(s) && key.length - s.length <= 6) return 2;
    }
    return 0;
  }

  /**
   * Cari baris header terbaik di 60 baris pertama.
   * fields: { field: [synonyms] }; required: field wajib.
   */
  function detectHeader(rows, fields, required, extraQtyKey) {
    let best = null;
    const limit = Math.min(rows.length, 60);
    for (let i = 0; i < limit; i++) {
      const row = rows[i];
      const cols = {};
      let score = 0;
      for (let c = 0; c < row.cells.length; c++) {
        const v = row.cells[c];
        if (v === null || v === undefined || typeof v !== 'string') continue;
        const key = N.headerKey(v);
        if (!key) continue;
        for (const f in fields) {
          const s = matchField(key, fields[f]);
          if (s && (!cols[f] || s > cols[f].score)) cols[f] = { idx: c, letter: N.colLetter(c), header: String(v).trim(), score: s };
        }
        if (extraQtyKey && key === extraQtyKey) { cols.qty = { idx: c, letter: N.colLetter(c), header: String(v).trim(), score: 3 }; }
      }
      // satu kolom tidak boleh dipakai dua field: utamakan skor tertinggi
      const used = {};
      Object.keys(cols).sort(function (a, b) { return cols[b].score - cols[a].score; }).forEach(function (f) {
        if (used[cols[f].idx]) delete cols[f]; else used[cols[f].idx] = f;
      });
      Object.keys(cols).forEach(function (f) { score += cols[f].score; });
      const ok = required.every(function (f) { return !!cols[f]; });
      if (ok && score > 0 && (!best || score > best.score)) best = { rowPos: i, rowNum: row.r, cols, score };
    }
    return best;
  }

  // ------------------------------------------------------------------ TEMPLATE
  const NON_DATA_NAMES = /^(GRAND\s*)?(SUB\s*)?TOTAL\b|^JUMLAH\b|^TOTAL$/i;

  /**
   * Parse template komper (semua sheet). Sheet tanpa header KODE ITEM + HASIL SO dilewati.
   */
  async function parseTemplate(buf, fileName, opts, ctx) {
    const wb = await readWorkbook(buf, fileName, { preferBuiltin: true }, ctx);
    const result = { fileName, format: wb.format, engine: wb.engine, sheets: [], skippedSheets: [], warnings: [], sheetOrder: wb.sheets.map(function (s) { return s.name; }) };
    for (const sh of wb.sheets) {
      if (!sh.isWorksheet) { result.skippedSheets.push({ name: sh.name, reason: 'bukan worksheet (chart/dialog)' }); continue; }
      const hdr = detectHeader(sh.rows, TEMPLATE_FIELDS, ['kode', 'hasilSo']);
      if (!hdr) {
        result.skippedSheets.push({ name: sh.name, reason: 'header KODE ITEM & HASIL SO tidak ditemukan' });
        continue;
      }
      const cols = hdr.cols;
      const sheet = { name: sh.name, index: sh.index, path: sh.path || null, state: sh.state, headerRow: hdr.rowNum, columns: cols, rows: [], skippedRows: 0, warnings: [] };
      ['nama', 'pricelist', 'nominalSo'].forEach(function (f) {
        if (!cols[f]) sheet.warnings.push('Kolom ' + f.toUpperCase() + ' tidak ditemukan pada sheet "' + sh.name + '".');
      });
      const get = function (row, f) { return cols[f] ? row.cells[cols[f].idx] : undefined; };
      for (let i = hdr.rowPos + 1; i < sh.rows.length; i++) {
        const row = sh.rows[i];
        const kode = get(row, 'kode');
        const nama = get(row, 'nama');
        const kodeStr = N.toRawString(kode).trim();
        const namaStr = N.toRawString(nama).trim();
        if (!kodeStr && !namaStr) continue;
        const price = N.parseNumber(get(row, 'pricelist'));
        if (!kodeStr) {
          // baris tanpa kode: total/subtotal/judul kategori dilewati; selain itu tetap diperiksa manual
          if (NON_DATA_NAMES.test(namaStr) || (!price.ok && !N.parseNumber(get(row, 'kantor')).ok)) { sheet.skippedRows++; continue; }
        }
        // jika sel KODE adalah rumus (mis. total), lewati
        if (row.f && cols.kode && row.f[cols.kode.idx]) { sheet.skippedRows++; continue; }
        const fH = row.f && cols.hasilSo ? row.f[cols.hasilSo.idx] : null;
        const fN = row.f && cols.nominalSo ? row.f[cols.nominalSo.idx] : null;
        sheet.rows.push({
          sheet: sh.name,
          rowNum: row.r,
          kodeValue: kode === undefined ? null : kode,
          kodeRaw: N.toRawString(kode),
          nama: namaStr,
          pricelist: price.ok ? price.value : null,
          pricelistRaw: price.raw,
          kantor: get(row, 'kantor') === undefined ? null : get(row, 'kantor'),
          selisih: get(row, 'selisih') === undefined ? null : get(row, 'selisih'),
          hasilSoExisting: get(row, 'hasilSo') === undefined ? null : get(row, 'hasilSo'),
          hasilSoFormula: fH ? fH.text || '(shared)' : null,
          nominalFormula: fN ? fN.text || '(shared)' : null,
        });
      }
      result.sheets.push(sheet);
      if (ctx && ctx.onProgress) ctx.onProgress('Membaca template: sheet ' + sh.name, null);
    }
    if (!result.sheets.length) {
      throw new KomperError('NO_TEMPLATE_SHEET', 'Tidak ada sheet pada "' + fileName + '" yang memiliki header KODE ITEM dan HASIL SO. Pastikan ini file template komper.');
    }
    return result;
  }

  // ------------------------------------------------------------------ FILE HASIL SO
  /**
   * Parse file hasil Stock Opname. Semua sheet dibaca; sheet yang memiliki header
   * productOdooCode/productSapCode + kolom qty terpilih akan dipakai.
   * opts.qtyColumn: nama kolom kuantitas (default qtyFix).
   */
  async function parseSoFile(buf, fileName, opts, ctx) {
    opts = opts || {};
    const qtyName = opts.qtyColumn || 'qtyFix';
    const qtyKey = N.headerKey(qtyName);
    const wb = await readWorkbook(buf, fileName, { preferBuiltin: opts.preferBuiltin }, ctx);
    const res = { fileName, format: wb.format, engine: wb.engine, sheets: [], skippedSheets: [], rows: [], warnings: [] };
    const fields = { odoo: SO_FIELDS.odoo, sap: SO_FIELDS.sap, name: SO_FIELDS.name };
    for (const sh of wb.sheets) {
      if (!sh.isWorksheet) continue;
      let hdr = detectHeader(sh.rows, fields, [], qtyKey);
      if (hdr && (!hdr.cols.qty || !(hdr.cols.odoo || hdr.cols.sap))) {
        const missing = [];
        if (!hdr.cols.qty) missing.push('kolom kuantitas "' + qtyName + '"');
        if (!(hdr.cols.odoo || hdr.cols.sap)) missing.push('kolom productOdooCode / productSapCode');
        res.skippedSheets.push({ name: sh.name, reason: 'tidak ditemukan ' + missing.join(' dan ') });
        continue;
      }
      if (!hdr) { res.skippedSheets.push({ name: sh.name, reason: 'header tidak ditemukan' }); continue; }
      if (FORBIDDEN_QTY.indexOf(qtyKey) >= 0) res.warnings.push('Sumber kuantitas diubah ke "' + qtyName + '" melalui Pengaturan (bukan qtyFix).');
      const cols = hdr.cols;
      const s = { name: sh.name, headerRow: hdr.rowNum, columns: cols, rowCount: 0 };
      for (let i = hdr.rowPos + 1; i < sh.rows.length; i++) {
        const row = sh.rows[i];
        const g = function (f) { return cols[f] ? row.cells[cols[f].idx] : null; };
        const odoo = g('odoo'), sap = g('sap'), name = g('name'), qty = g('qty');
        const any = [odoo, sap, name, qty].some(function (v) { return v !== null && v !== undefined && String(v).trim() !== ''; });
        if (!any) continue;
        res.rows.push({
          file: fileName, sheet: sh.name, rowNum: row.r,
          odooValue: odoo === undefined ? null : odoo,
          sapValue: sap === undefined ? null : sap,
          name: N.toRawString(name).trim(),
          qtyValue: qty === undefined ? null : qty,
        });
        s.rowCount++;
      }
      res.sheets.push(s);
    }
    if (!res.sheets.length) {
      const why = res.skippedSheets.map(function (x) { return '"' + x.name + '": ' + x.reason; }).join('; ');
      throw new KomperError('NO_SO_SHEET', 'File "' + fileName + '" tidak memiliki header hasil SO yang valid (' + why + ').');
    }
    return res;
  }

  return {
    KomperError, detectFormat, readWorkbook, readOoxml, parseSheetXml, parseSharedStrings, parseCsv,
    parseTemplate, parseSoFile, detectHeader, decodeXml, parseAttrs, attrLocal, parseRels, resolvePath, relsPathFor, sheetDataOf, cellRef,
    TEMPLATE_FIELDS, SO_FIELDS, FORBIDDEN_QTY,
  };
});
