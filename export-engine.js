/*!
 * KOMPER AUTO — export-engine.js
 * Menulis hasil ke template ASLI dengan menyunting XML sel secara langsung (via JSZip):
 *  - hanya sel HASIL SO dan NOMINAL SO pada baris yang berhasil dicocokkan yang diubah;
 *  - style, font, warna header, lebar kolom, tinggi baris, urutan sheet, merge, rumus lain,
 *    format angka/mata uang, validasi data, gambar, makro (.xlsm) tetap utuh (byte part lain tidak disentuh);
 *  - menambah sheet ANALISA KOMPER, SKU TIDAK DITEMUKAN, SKU DUPLIKAT, AUDIT PENCOCOKAN di urutan paling akhir.
 * Setiap hal yang tidak dapat dipertahankan dilaporkan sebagai peringatan (tidak diam-diam diubah).
 */
(function (root, factory) {
  'use strict';
  const mod = factory(root);
  if (typeof module === 'object' && module.exports) module.exports = mod;
  root.KA = root.KA || {};
  root.KA.Export = mod;
})(typeof self !== 'undefined' ? self : globalThis, function (root) {
  'use strict';

  const N = (root.KA && root.KA.Normalization) || (typeof require === 'function' ? require('./normalization.js') : null);
  const X = (root.KA && root.KA.Excel) || (typeof require === 'function' ? require('./excel-engine.js') : null);
  const getJSZip = function () {
    if (root.JSZip) return root.JSZip;
    if (typeof require === 'function') return require('./vendor/jszip.min.js');
    throw new Error('JSZip tidak tersedia.');
  };

  const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const CT_SHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
  const REL_SHEET = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';

  const SHEET_NAMES = { analysis: 'ANALISA KOMPER', notFound: 'SKU TIDAK DITEMUKAN', dup: 'SKU DUPLIKAT', audit: 'AUDIT PENCOCOKAN' };

  // ------------------------------------------------------------------ util
  function esc(s) {
    return String(s === null || s === undefined ? '' : s)
      // buang karakter kontrol yang tidak valid di XML
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function numStr(n) {
    if (!isFinite(n)) return '0';
    const r = Math.round(n * 1e6) / 1e6;
    return String(r);
  }
  function attrsToString(attrs) {
    return Object.keys(attrs).map(function (k) { return ' ' + k + '="' + esc(attrs[k]) + '"'; }).join('');
  }

  // ------------------------------------------------------------------ penyuntingan sheet template
  /**
   * Terapkan edit ke XML worksheet.
   * edits: Map<rowNum, Map<colIdx, edit>> dengan edit:
   *   { kind:'value', value }              — tulis angka (rumus lama dibuang)
   *   { kind:'keep', value }               — pertahankan rumus, perbarui nilai cache
   *   { kind:'formula', formula, value }   — tulis rumus baru + nilai cache
   *   { kind:'dropFormula' }               — buang rumus, pertahankan nilai cache (untuk grup shared formula)
   *   { fallbackStyle }                    — style untuk sel yang belum ada
   * Mengembalikan { xml, removedFormulas, written }.
   */
  function applySheetEdits(xml, edits) {
    const sdStart = xml.search(/<(?:\w+:)?sheetData\b/);
    const sdEnd = xml.search(/<\/(?:\w+:)?sheetData>/);
    if (sdStart < 0 || sdEnd < 0) throw new Error('sheetData tidak ditemukan.');
    const head = xml.slice(0, sdStart);
    const data = xml.slice(sdStart, sdEnd);
    const tail = xml.slice(sdEnd);
    let removedFormulas = 0, written = 0;
    const seenRows = new Set();

    const rowRe = /<((?:\w+:)?)row\b([^>]*?)(\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g;
    let lastR = 0;
    const newData = data.replace(rowRe, function (whole, prefix, rowAttrStr, closing, inner) {
      const ra = X.parseAttrs(rowAttrStr);
      const r = ra.r ? parseInt(ra.r, 10) : lastR + 1;
      lastR = r;
      const rowEdits = edits.get(r);
      if (!rowEdits) return whole;
      seenRows.add(r);
      // urai sel
      const cells = [];
      const cRe = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
      let m, lastC = -1, needRefs = false;
      const content = inner || '';
      let lastEnd = 0, extra = '';
      while ((m = cRe.exec(content))) {
        const a = X.parseAttrs(m[1]);
        const ref = a.r ? X.cellRef(a.r) : null;
        if (!ref) needRefs = true;
        const c = ref ? ref.c : lastC + 1;
        lastC = c;
        cells.push({ c, attrs: a, inner: m[2] || '', xml: m[0] });
        lastEnd = cRe.lastIndex;
      }
      extra = content.slice(lastEnd); // mis. <extLst>
      const between = content.slice(0, cells.length ? content.indexOf(cells[0].xml) : 0);

      rowEdits.forEach(function (ed, c) {
        let cell = cells.find(function (x) { return x.c === c; });
        const addr = N.colLetter(c) + r;
        if (!cell) {
          if (ed.kind === 'dropFormula') return;
          const attrs = { r: addr };
          const fbs = typeof ed.fallbackStyle === 'function' ? ed.fallbackStyle() : ed.fallbackStyle;
          if (fbs !== undefined && fbs !== null) attrs.s = fbs;
          cell = { c, attrs, inner: '', isNew: true };
          cells.push(cell);
        }
        const fMatch = /<(?:\w+:)?f\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?f>)/.exec(cell.inner);
        const attrs = Object.assign({}, cell.attrs);
        attrs.r = addr;
        if (ed.kind === 'value') {
          if (fMatch) removedFormulas++;
          delete attrs.t; delete attrs.cm; delete attrs.vm;
          cell.newXml = '<' + prefix + 'c' + attrsToString(attrs) + '><' + prefix + 'v>' + numStr(ed.value) + '</' + prefix + 'v></' + prefix + 'c>';
          written++;
        } else if (ed.kind === 'keep') {
          delete attrs.t; delete attrs.vm;
          cell.newXml = '<' + prefix + 'c' + attrsToString(attrs) + '>' + (fMatch ? fMatch[0] : '') + '<' + prefix + 'v>' + numStr(ed.value) + '</' + prefix + 'v></' + prefix + 'c>';
          written++;
        } else if (ed.kind === 'formula') {
          if (fMatch) removedFormulas++;
          delete attrs.t; delete attrs.cm; delete attrs.vm;
          cell.newXml = '<' + prefix + 'c' + attrsToString(attrs) + '><' + prefix + 'f>' + esc(ed.formula) + '</' + prefix + 'f><' + prefix + 'v>' + numStr(ed.value) + '</' + prefix + 'v></' + prefix + 'c>';
          written++;
        } else if (ed.kind === 'dropFormula') {
          if (!fMatch) return;
          removedFormulas++;
          delete attrs.cm;
          const rest = cell.inner.replace(fMatch[0], '');
          cell.newXml = rest.trim() ? '<' + prefix + 'c' + attrsToString(attrs) + '>' + rest + '</' + prefix + 'c>' : '<' + prefix + 'c' + attrsToString(attrs) + '/>';
        }
      });

      cells.sort(function (a, b) { return a.c - b.c; });
      const out = cells.map(function (x) {
        if (x.newXml) return x.newXml;
        if (needRefs && !x.attrs.r) {
          const a = Object.assign({ r: N.colLetter(x.c) + r }, x.attrs);
          return x.inner ? '<' + prefix + 'c' + attrsToString(a) + '>' + x.inner + '</' + prefix + 'c>' : '<' + prefix + 'c' + attrsToString(a) + '/>';
        }
        return x.xml;
      }).join('');

      // perbarui spans bila sel baru berada di luar rentang
      let rowAttrOut = rowAttrStr;
      if (ra.spans && cells.length) {
        const sp = /^(\d+):(\d+)$/.exec(ra.spans);
        if (sp) {
          const lo = Math.min(parseInt(sp[1], 10), cells[0].c + 1);
          const hi = Math.max(parseInt(sp[2], 10), cells[cells.length - 1].c + 1);
          rowAttrOut = rowAttrStr.replace(/spans\s*=\s*["'][^"']*["']/, 'spans="' + lo + ':' + hi + '"');
        }
      }
      return '<' + prefix + 'row' + rowAttrOut + '>' + between + out + extra + '</' + prefix + 'row>';
    });
    const missing = [];
    edits.forEach(function (_, r) { if (!seenRows.has(r)) missing.push(r); });
    return { xml: head + newData + tail, removedFormulas, written, missingRows: missing };
  }

  /** Kumpulkan informasi sel: style per kolom & grup shared formula. */
  function scanSheet(xml) {
    const data = X.sheetDataOf(xml);
    const cellsByAddr = new Map(); // "r:c" => {s, f:{shared, si, master}}
    const sharedGroups = new Map(); // si => [{r,c,master}]
    const rowRe = /<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g;
    const cRe = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g;
    let rm, lastR = 0;
    while ((rm = rowRe.exec(data))) {
      const ra = X.parseAttrs(rm[1]);
      const r = ra.r ? parseInt(ra.r, 10) : lastR + 1;
      lastR = r;
      if (!rm[2]) continue;
      let cm, lastC = -1;
      cRe.lastIndex = 0;
      while ((cm = cRe.exec(rm[2]))) {
        const a = X.parseAttrs(cm[1]);
        const ref = a.r ? X.cellRef(a.r) : null;
        const c = ref ? ref.c : lastC + 1;
        lastC = c;
        const fm = /<(?:\w+:)?f\b([^>]*?)(?:\/>|>)/.exec(cm[2] || '');
        let f = null;
        if (fm) {
          const fa = X.parseAttrs(fm[1]);
          f = { shared: fa.t === 'shared', si: fa.si, master: fa.t === 'shared' && !!fa.ref, array: fa.t === 'array', arrayRef: fa.ref };
          if (f.shared) {
            if (!sharedGroups.has(fa.si)) sharedGroups.set(fa.si, []);
            sharedGroups.get(fa.si).push({ r, c, master: f.master });
          }
        }
        cellsByAddr.set(r + ':' + c, { s: a.s, f });
      }
    }
    // style default kolom dari <cols>
    const colStyles = {};
    const colsRe = /<(?:\w+:)?col\b([^>]*?)\/?>/g;
    let mm;
    const colsBlock = /<(?:\w+:)?cols\b[\s\S]*?<\/(?:\w+:)?cols>/.exec(xml);
    if (colsBlock) {
      while ((mm = colsRe.exec(colsBlock[0]))) {
        const a = X.parseAttrs(mm[1]);
        if (a.style === undefined) continue;
        for (let i = parseInt(a.min, 10); i <= parseInt(a.max, 10) && i < 16385; i++) colStyles[i - 1] = a.style;
      }
    }
    return { cellsByAddr, sharedGroups, colStyles };
  }

  // ------------------------------------------------------------------ styles.xml
  /** Tambahkan elemen ke koleksi (<fonts>, <fills>, ...). Mengembalikan indeks awal elemen baru. */
  function appendToCollection(xml, collTag, childTag, items, insertBeforeTags) {
    const openRe = new RegExp('<((?:\\w+:)?)' + collTag + '\\b([^>]*?)(\\/?)>');
    const m = openRe.exec(xml);
    if (!m) {
      // koleksi belum ada: buat baru sebelum tag pertama yang ditemukan dari daftar
      let pos = -1;
      for (const t of insertBeforeTags) { const p = xml.search(new RegExp('<(?:\\w+:)?' + t + '\\b')); if (p >= 0) { pos = p; break; } }
      if (pos < 0) pos = xml.search(/<\/(?:\w+:)?styleSheet>/);
      const prefix = (/<(\w+:)styleSheet\b/.exec(xml) || [])[1] || '';
      const block = '<' + prefix + collTag + ' count="' + items.length + '">' + items.map(function (s) { return s.replace(/<(\/?)(?!\w+:)/g, '<$1' + prefix); }).join('') + '</' + prefix + collTag + '>';
      return { xml: xml.slice(0, pos) + block + xml.slice(pos), start: 0, prefix };
    }
    const prefix = m[1];
    const fix = function (s) { return prefix ? s.replace(/<(\/?)(?!\w+:)/g, '<$1' + prefix) : s; };
    if (m[3] === '/') {
      const block = '<' + prefix + collTag + ' count="' + items.length + '">' + items.map(fix).join('') + '</' + prefix + collTag + '>';
      return { xml: xml.slice(0, m.index) + block + xml.slice(m.index + m[0].length), start: 0, prefix };
    }
    const closeTag = '</' + prefix + collTag + '>';
    const closePos = xml.indexOf(closeTag, m.index);
    const body = xml.slice(m.index + m[0].length, closePos);
    const childRe = new RegExp('<' + prefix.replace(':', '\\:') + childTag + '\\b', 'g');
    const existing = (body.match(childRe) || []).length;
    const newOpen = '<' + prefix + collTag + m[2].replace(/\scount\s*=\s*["']\d*["']/, '') + ' count="' + (existing + items.length) + '">';
    const out = xml.slice(0, m.index) + newOpen + body + items.map(fix).join('') + xml.slice(closePos);
    return { xml: out, start: existing, prefix };
  }

  function addStyles(stylesXml) {
    let xml = stylesXml;
    // numFmt kustom Rp — id baru > id kustom yang sudah ada
    let maxId = 163;
    (xml.match(/numFmtId\s*=\s*"(\d+)"/g) || []).forEach(function (s) { const n = parseInt(/(\d+)/.exec(s)[1], 10); if (n > maxId) maxId = n; });
    const rpId = maxId + 1;
    let r = appendToCollection(xml, 'numFmts', 'numFmt', ['<numFmt numFmtId="' + rpId + '" formatCode="&quot;Rp&quot;#,##0;[Red]\\-&quot;Rp&quot;#,##0"/>'], ['fonts']);
    xml = r.xml;
    const fonts = [
      '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>', // 0 header
      '<font><b/><sz val="14"/><color rgb="FF1F3864"/><name val="Calibri"/><family val="2"/></font>', // 1 title
      '<font><b/><sz val="12"/><color rgb="FF1F3864"/><name val="Calibri"/><family val="2"/></font>', // 2 section
      '<font><b/><sz val="10"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>', // 3 bold
      '<font><sz val="10"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>',     // 4 normal
      '<font><i/><sz val="9"/><color rgb="FF595959"/><name val="Calibri"/><family val="2"/></font>',  // 5 note
    ];
    r = appendToCollection(xml, 'fonts', 'font', fonts, ['fills']); xml = r.xml; const F = r.start;
    const fill = function (rgb) { return '<fill><patternFill patternType="solid"><fgColor rgb="FF' + rgb + '"/><bgColor indexed="64"/></patternFill></fill>'; };
    r = appendToCollection(xml, 'fills', 'fill', [fill('1F3864'), fill('C6EFCE'), fill('DDEBF7'), fill('FFEB9C'), fill('FFC7CE'), fill('F2F2F2')], ['borders']); xml = r.xml; const FL = r.start;
    const side = function (n) { return '<' + n + ' style="thin"><color rgb="FFBFBFBF"/></' + n + '>'; };
    r = appendToCollection(xml, 'borders', 'border', ['<border>' + side('left') + side('right') + side('top') + side('bottom') + '<diagonal/></border>'], ['cellStyleXfs']); xml = r.xml; const B = r.start;
    const xf = function (numFmt, font, fillId, border, align) {
      return '<xf numFmtId="' + numFmt + '" fontId="' + font + '" fillId="' + fillId + '" borderId="' + border + '" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' + (align || '<alignment vertical="top"/>') + '</xf>';
    };
    const wrap = '<alignment vertical="top" wrapText="1"/>';
    const center = '<alignment horizontal="center" vertical="center" wrapText="1"/>';
    const xfs = [
      xf(0, F + 0, FL + 0, B, center),   // 0 HEADER
      xf(0, F + 1, 0, 0, '<alignment vertical="center"/>'), // 1 TITLE
      xf(0, F + 2, 0, 0, '<alignment vertical="center"/>'), // 2 SECTION
      xf(49, F + 4, 0, B),               // 3 TEXT (format teks "@")
      xf(0, F + 4, 0, B),                // 4 GENERAL number
      xf(3, F + 4, 0, B),                // 5 #,##0
      xf(rpId, F + 4, 0, B),             // 6 Rp
      xf(0, F + 3, FL + 1, B, center),   // 7 GREEN
      xf(0, F + 3, FL + 2, B, center),   // 8 BLUE
      xf(0, F + 3, FL + 3, B, center),   // 9 YELLOW
      xf(0, F + 3, FL + 4, B, center),   // 10 RED
      xf(0, F + 3, FL + 5, B),           // 11 LABEL
      xf(49, F + 4, 0, B, wrap),         // 12 TEXT WRAP
      xf(0, F + 5, 0, 0, '<alignment vertical="top"/>'), // 13 NOTE
      xf(0, F + 3, FL + 5, B, center),   // 14 GRAY status
    ];
    r = appendToCollection(xml, 'cellXfs', 'xf', xfs, ['cellStyles', 'dxfs']); xml = r.xml; const X0 = r.start;
    const S = {
      HEADER: X0, TITLE: X0 + 1, SECTION: X0 + 2, TEXT: X0 + 3, NUM: X0 + 4, INT: X0 + 5, RP: X0 + 6,
      GREEN: X0 + 7, BLUE: X0 + 8, YELLOW: X0 + 9, RED: X0 + 10, LABEL: X0 + 11, WRAP: X0 + 12, NOTE: X0 + 13, GRAY: X0 + 14,
    };
    return { xml, S };
  }

  // ------------------------------------------------------------------ pembuat worksheet baru
  /**
   * rows: array of array cell; cell = null | string | number | {v, s, t}
   * opts: { widths:[], freeze: rowNum, autoFilter: 'A3:S100', merges:[] }
   */
  function buildSheet(rows, opts) {
    opts = opts || {};
    let maxC = 0;
    const rowsXml = rows.map(function (row, ri) {
      if (!row) return '';
      const r = ri + 1;
      if (row.length > maxC) maxC = row.length;
      const cells = row.map(function (cell, ci) {
        if (cell === null || cell === undefined) return '';
        const o = typeof cell === 'object' ? cell : { v: cell };
        if (o.v === null || o.v === undefined || o.v === '') return o.s !== undefined ? '<c r="' + N.colLetter(ci) + r + '" s="' + o.s + '"/>' : '';
        const sAttr = o.s !== undefined ? ' s="' + o.s + '"' : '';
        const ref = N.colLetter(ci) + r;
        if (typeof o.v === 'number' && o.t !== 's') return '<c r="' + ref + '"' + sAttr + '><v>' + numStr(o.v) + '</v></c>';
        const txt = String(o.v);
        const sp = /^\s|\s$/.test(txt) ? ' xml:space="preserve"' : '';
        return '<c r="' + ref + '"' + sAttr + ' t="inlineStr"><is><t' + sp + '>' + esc(txt.slice(0, 32000)) + '</t></is></c>';
      }).join('');
      return '<row r="' + r + '"' + (opts.heights && opts.heights[ri] ? ' ht="' + opts.heights[ri] + '" customHeight="1"' : '') + '>' + cells + '</row>';
    }).join('');
    const dim = 'A1:' + N.colLetter(Math.max(0, maxC - 1)) + Math.max(1, rows.length);
    const pane = opts.freeze ? '<pane ySplit="' + (opts.freeze - 1) + '" topLeftCell="A' + opts.freeze + '" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A' + opts.freeze + '" sqref="A' + opts.freeze + '"/>' : '';
    const cols = (opts.widths || []).length ? '<cols>' + opts.widths.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols>' : '';
    const af = opts.autoFilter ? '<autoFilter ref="' + opts.autoFilter + '"/>' : '';
    const merges = (opts.merges || []).length ? '<mergeCells count="' + opts.merges.length + '">' + opts.merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('') + '</mergeCells>' : '';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' + NS_REL + '">' +
      '<sheetPr>' + (opts.tabColor ? '<tabColor rgb="FF' + opts.tabColor + '"/>' : '') + '</sheetPr>' +
      '<dimension ref="' + dim + '"/>' +
      '<sheetViews><sheetView workbookViewId="0">' + pane + '</sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="15"/>' + cols +
      '<sheetData>' + rowsXml + '</sheetData>' + af + merges +
      '<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
      '<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>' +
      '</worksheet>';
  }

  function statusStyle(S, status) {
    return { MATCH_ODOO: S.GREEN, MATCH_SAP: S.BLUE, REVIEW: S.YELLOW, DUPLICATE: S.RED, NOT_FOUND: S.RED }[status] || S.GRAY;
  }
  function colorStyle(S, color) {
    return { green: S.GREEN, blue: S.BLUE, yellow: S.YELLOW, red: S.RED, gray: S.GRAY }[color] || S.GRAY;
  }
  const T = function (S, v) { return { v: v === null || v === undefined ? '' : String(v), s: S.TEXT, t: 's' }; };
  const W = function (S, v) { return { v: v === null || v === undefined ? '' : String(v), s: S.WRAP, t: 's' }; };
  const Nm = function (S, v, style) { return v === null || v === undefined || v === '' ? { v: '', s: style || S.NUM } : { v: Number(v), s: style || S.NUM }; };

  function buildAnalysisSheet(S, ctx) {
    const a = ctx.analysis, st = a.stats;
    const rows = [];
    const H = function (arr) { return arr.map(function (h) { return { v: h, s: S.HEADER, t: 's' }; }); };
    rows.push([{ v: 'ANALISA KOMPER — KOMPER AUTO', s: S.TITLE, t: 's' }]);
    rows.push([{ v: 'Template: ' + ctx.templateName + '   |   File SO: ' + ctx.soNames.join(', '), s: S.NOTE, t: 's' }]);
    rows.push([{ v: 'Diproses: ' + ctx.processedAt + '   |   Sumber qty: ' + ctx.settings.qtyColumn + '   |   Mode duplikat: ' + (ctx.settings.duplicateMode === 'sum' ? 'jumlahkan' : 'tandai & kosongkan'), s: S.NOTE, t: 's' }]);
    rows.push(null);
    rows.push([{ v: 'RINGKASAN', s: S.SECTION, t: 's' }]);
    rows.push(H(['Indikator', 'Nilai', 'Keterangan']));
    const kv = [
      ['Total SKU Template', st.templateSku, st.templateSheets + ' sheet brand', S.INT],
      ['Total baris Hasil SO', st.soRows, st.soFiles + ' file; ' + st.soUniqueSku + ' SKU unik', S.INT],
      ['Berhasil dicocokkan melalui Odoo', st.matchOdoo, 'Status hijau', S.INT],
      ['Berhasil dicocokkan melalui SAP', st.matchSap, 'Status biru', S.INT],
      ['SKU perlu pemeriksaan manual', st.review, 'Status kuning', S.INT],
      ['SKU duplikat (baris template)', st.duplicate, st.dupGroups + ' grup kode duplikat', S.INT],
      ['SKU tidak ditemukan', st.notFound, 'Status merah', S.INT],
      ['Produk SO tidak ada di template', st.soNotInTemplate, 'Lihat sheet ' + SHEET_NAMES.notFound, S.INT],
      ['Total Qty Fix (ditulis ke template)', st.totalQtyFilled, 'Total qtyFix seluruh file SO: ' + st.totalQtySo, S.NUM],
      ['Total Nominal SO', st.totalNominal, 'HASIL SO × PRICELIST MT', S.RP],
      ['Tingkat kecocokan', st.matchRate / 100, '(Odoo + SAP) / Total SKU template', S.NUM],
    ];
    kv.forEach(function (k) { rows.push([{ v: k[0], s: S.LABEL, t: 's' }, k[0] === 'Tingkat kecocokan' ? { v: st.matchRate + '%', s: S.TEXT, t: 's' } : Nm(S, k[1], k[3]), W(S, k[2])]); });
    rows.push(null);
    rows.push([{ v: 'RINGKASAN PER SHEET / BRAND', s: S.SECTION, t: 's' }]);
    rows.push(H(['Sheet', 'Total SKU', 'Cocok Odoo', 'Cocok SAP', 'Perlu Periksa', 'Duplikat', 'Tidak Ditemukan', 'Total Qty', 'Total Nominal SO']));
    a.perSheet.forEach(function (p) {
      rows.push([T(S, p.sheet), Nm(S, p.sku, S.INT), Nm(S, p.odoo, S.INT), Nm(S, p.sap, S.INT), Nm(S, p.review, S.INT), Nm(S, p.duplicate, S.INT), Nm(S, p.notFound, S.INT), Nm(S, p.qty), Nm(S, p.nominal, S.RP)]);
    });
    rows.push(null);
    rows.push([{ v: 'KATEGORI MASALAH', s: S.SECTION, t: 's' }]);
    rows.push(H(['Masalah', 'Jumlah', 'Indikator', 'Penyebab']));
    const colorName = { green: 'HIJAU', blue: 'BIRU', yellow: 'KUNING', red: 'MERAH', gray: 'INFO' };
    a.issues.forEach(function (i) {
      rows.push([T(S, i.no + '. ' + i.title), Nm(S, i.count, S.INT), { v: colorName[i.color], s: colorStyle(S, i.color), t: 's' }, W(S, i.cause)]);
    });
    rows.push(null);
    rows.push([{ v: 'DETAIL MASALAH', s: S.SECTION, t: 's' }]);
    rows.push([{ v: '(Kategori "Kode Odoo ditemukan" dan "Kode SAP berhasil digunakan" dirinci pada sheet ' + SHEET_NAMES.audit + ')', s: S.NOTE, t: 's' }]);
    rows.push(H(['Masalah', 'Lokasi', 'Kode', 'Nama Produk', 'Keterangan Penyebab']));
    a.issues.forEach(function (i) {
      if (i.code === 'ODOO_FOUND' || i.code === 'SAP_USED') return;
      i.items.forEach(function (it) {
        rows.push([{ v: i.no + '. ' + i.title, s: colorStyle(S, i.color), t: 's' }, T(S, it.ref), T(S, it.kode), T(S, it.nama), W(S, it.info)]);
      });
    });
    return buildSheet(rows, { widths: [44, 30, 18, 52, 90, 14, 14, 14, 18], tabColor: '1F3864' });
  }

  function buildNotFoundSheet(S, ctx) {
    const a = ctx.analysis;
    const rows = [];
    const H = function (arr) { return arr.map(function (h) { return { v: h, s: S.HEADER, t: 's' }; }); };
    rows.push([{ v: 'SKU TIDAK DITEMUKAN', s: S.TITLE, t: 's' }]);
    rows.push(null);
    rows.push([{ v: 'A. SKU TEMPLATE YANG TIDAK ADA DI FILE SO (' + a.templateNotInSo.length + ')', s: S.SECTION, t: 's' }]);
    rows.push(H(['Sheet', 'Baris', 'KODE ITEM', 'NAMA PRODUK', 'PRICELIST MT', 'Status', 'Keterangan / Saran']));
    const byLoc = new Map();
    ctx.match.rows.forEach(function (r) { byLoc.set(r.sheet + '!' + r.rowNum, r); });
    a.templateNotInSo.forEach(function (it) {
      const r = byLoc.get(it.ref);
      rows.push([T(S, r.sheet), Nm(S, r.rowNum, S.INT), T(S, r.kode), T(S, r.nama), Nm(S, r.pricelist, S.RP), { v: r.statusLabel, s: statusStyle(S, r.status), t: 's' }, W(S, r.notes.join(' '))]);
    });
    if (!a.templateNotInSo.length) rows.push([T(S, 'Tidak ada')]);
    rows.push(null);
    rows.push([{ v: 'B. PRODUK FILE SO YANG TIDAK TERDAPAT DI TEMPLATE (' + a.soNotInTemplate.length + ')', s: S.SECTION, t: 's' }]);
    rows.push(H(['File SO', 'Sheet', 'Baris', 'productOdooCode', 'productSapCode', 'productName', 'qtyFix', 'Keterangan']));
    a.soNotInTemplate.forEach(function (it) {
      rows.push([T(S, it.file), T(S, it.sheet), Nm(S, it.rowNum, S.INT), T(S, it.odoo), T(S, it.sap), T(S, it.nama), T(S, it.qty), W(S, it.info)]);
    });
    if (!a.soNotInTemplate.length) rows.push([T(S, 'Tidak ada')]);
    return buildSheet(rows, { widths: [24, 14, 14, 18, 52, 16, 22, 70], tabColor: 'C00000' });
  }

  function buildDupSheet(S, ctx) {
    const a = ctx.analysis;
    const rows = [];
    rows.push([{ v: 'SKU DUPLIKAT', s: S.TITLE, t: 's' }]);
    rows.push([{ v: a.dupGroups.length + ' grup kode duplikat. Baris duplikat TIDAK diambil sembarangan; HASIL SO dikosongkan kecuali mode "jumlahkan" diaktifkan.', s: S.NOTE, t: 's' }]);
    const head = ['Sumber', 'Jenis Kode', 'Kode (normalisasi)', 'Jumlah Kemunculan', 'Lokasi', 'Kode Odoo', 'Kode SAP', 'Nama Produk', 'Qty Fix', 'Dipakai Template', 'Tindakan'];
    rows.push(head.map(function (h) { return { v: h, s: S.HEADER, t: 's' }; }));
    a.dupGroups.forEach(function (g) {
      g.entries.forEach(function (e) {
        rows.push([T(S, g.side), T(S, g.type), T(S, g.key), Nm(S, g.count, S.INT), T(S, e.ref), T(S, e.odoo), T(S, e.sap), T(S, e.nama), T(S, e.qty), T(S, g.usedBy || '-'), { v: g.action, s: S.RED, t: 's' }]);
      });
    });
    if (!a.dupGroups.length) rows.push([T(S, 'Tidak ada kode duplikat')]);
    return buildSheet(rows, { widths: [12, 14, 18, 12, 36, 14, 16, 48, 10, 20, 44], freeze: 4, autoFilter: a.dupGroups.length ? 'A3:K' + (rows.length) : null, tabColor: 'C00000' });
  }

  function buildAuditSheet(S, ctx) {
    const rows = [];
    rows.push([{ v: 'AUDIT PENCOCOKAN — asal setiap angka HASIL SO', s: S.TITLE, t: 's' }]);
    rows.push([{ v: 'Satu baris per SKU template. Kolom "Sumber" menunjukkan baris file SO yang dipakai. Bila lebih dari satu sumber (duplikat), nilai dipisahkan " | ".', s: S.NOTE, t: 's' }]);
    const head = ['Sheet', 'Baris', 'KODE ITEM (asli template)', 'Kode Normalisasi', 'NAMA PRODUK (template)', 'PRICELIST MT', 'HASIL SO', 'NOMINAL SO', 'Metode Pencocokan', 'Status', 'Kode Odoo Sumber', 'Kode SAP Sumber', 'Nama Produk Sumber', 'Qty Fix Sumber', 'File Sumber', 'Sheet Sumber', 'Baris Sumber', 'Ditulis ke Template', 'Keterangan Masalah'];
    rows.push(head.map(function (h) { return { v: h, s: S.HEADER, t: 's' }; }));
    const j = function (arr, k) { return arr.map(function (s) { return s[k] === null || s[k] === undefined || s[k] === '' ? '(kosong)' : s[k]; }).join(' | '); };
    ctx.match.rows.forEach(function (r) {
      const src = r.sources;
      const writeTxt = r.write ? (ctx.writeLog.get(r.sheet + '!' + r.rowNum) || 'YA') : 'TIDAK';
      rows.push([
        T(S, r.sheet), Nm(S, r.rowNum, S.INT), T(S, r.kode), T(S, r.kodeKey), T(S, r.nama), Nm(S, r.pricelist, S.RP),
        Nm(S, r.hasilSo), Nm(S, r.nominalSo, S.RP), T(S, r.methodLabel), { v: r.statusLabel, s: statusStyle(S, r.status), t: 's' },
        T(S, src.length ? j(src, 'odooRaw') : ''), T(S, src.length ? j(src, 'sapRaw') : ''), T(S, src.length ? j(src, 'name') : ''),
        T(S, src.length ? j(src, 'qtyRaw') : ''), T(S, src.length ? j(src, 'file') : ''), T(S, src.length ? j(src, 'sheet') : ''), T(S, src.length ? j(src, 'rowNum') : ''),
        T(S, writeTxt), W(S, r.notes.join(' ')),
      ]);
    });
    return buildSheet(rows, { widths: [14, 7, 16, 14, 46, 14, 10, 15, 16, 20, 16, 16, 46, 10, 22, 12, 10, 18, 80], freeze: 4, autoFilter: 'A3:S' + rows.length, tabColor: '2E75B6' });
  }

  // ------------------------------------------------------------------ export utama
  /**
   * @param {ArrayBuffer} templateBuf  file template asli
   * @param {object} ctx { template, match, analysis, settings, soNames, templateName, processedAt }
   * @returns {Promise<{data:Uint8Array, warnings:string[], summary:object, fileName:string}>}
   */
  async function exportWorkbook(templateBuf, ctx, progress) {
    const report = progress || function () {};
    const settings = ctx.settings;
    const warnings = [];
    const format = X.detectFormat(templateBuf, ctx.templateName);
    if (format !== 'xlsx' && format !== 'xlsm') {
      throw new Error('Template berformat .' + format + '. Agar format asli 100% dipertahankan, simpan template sebagai .xlsx di Excel lalu proses ulang. (Penulisan .xls/.csv akan menghilangkan style.)');
    }
    const JSZip = getJSZip();
    const zip = await JSZip.loadAsync(templateBuf);
    const readText = async function (p) { const f = zip.file(p); return f ? f.async('string') : null; };

    const rootRels = X.parseRels(await readText('_rels/.rels'));
    let wbPath = 'xl/workbook.xml';
    Object.values(rootRels).forEach(function (r) { if (/\/officeDocument$/.test(r.type)) wbPath = X.resolvePath('', r.target); });
    let wbXml = await readText(wbPath);
    const wbRelsPath = X.relsPathFor(wbPath);
    let wbRelsXml = await readText(wbRelsPath);
    const wbRels = X.parseRels(wbRelsXml);

    // peta nama sheet -> path
    const sheetPaths = {};
    const existingNames = [];
    let maxSheetId = 0;
    const sheetRe = /<(?:\w+:)?sheet\b([^>]*?)\/?>/g;
    let m;
    while ((m = sheetRe.exec(wbXml))) {
      const a = X.parseAttrs(m[1]);
      existingNames.push(a.name);
      maxSheetId = Math.max(maxSheetId, parseInt(a.sheetId, 10) || 0);
      const rel = wbRels[X.attrLocal(a, 'id')];
      if (rel) sheetPaths[a.name] = X.resolvePath(wbPath, rel.target);
    }

    // ---------- 1. tulis HASIL SO & NOMINAL SO
    const writeLog = new Map();
    let totalWritten = 0, totalRemovedFormulas = 0, skippedFormulaCells = 0;
    const nominalMode = settings.nominalMode || 'auto';
    const hasilPolicy = settings.hasilFormulaPolicy || 'replace';
    for (const sh of ctx.template.sheets) {
      const path = sheetPaths[sh.name];
      if (!path) { warnings.push('Sheet "' + sh.name + '" tidak ditemukan saat export — dilewati.'); continue; }
      const rows = ctx.match.rows.filter(function (r) { return r.sheet === sh.name && r.write; });
      if (!rows.length) continue;
      report('Menulis sheet ' + sh.name + '…');
      let xml = await readText(path);
      const scan = scanSheet(xml);
      const hIdx = sh.columns.hasilSo.idx;
      const nIdx = sh.columns.nominalSo ? sh.columns.nominalSo.idx : null;
      const pIdx = sh.columns.pricelist ? sh.columns.pricelist.idx : null;
      if (nIdx === null) warnings.push('Sheet "' + sh.name + '": kolom NOMINAL SO tidak ada — hanya HASIL SO yang diisi.');

      // style cadangan untuk sel yang belum ada: style kolom, atau sel terdekat di atas/bawahnya pada kolom yang sama.
      // Dihitung malas (hanya bila sel belum ada) dengan pencarian biner agar tetap cepat untuk puluhan ribu baris.
      const styleRowsByCol = {};
      const styleRows = function (c) {
        if (styleRowsByCol[c]) return styleRowsByCol[c];
        const list = [];
        scan.cellsByAddr.forEach(function (info, key) {
          const i = key.indexOf(':');
          if (+key.slice(i + 1) === c && info.s !== undefined) list.push([+key.slice(0, i), info.s]);
        });
        list.sort(function (a, b) { return a[0] - b[0]; });
        return (styleRowsByCol[c] = list);
      };
      const fallbackStyle = function (r, c) {
        return function () {
          if (scan.colStyles[c] !== undefined) return scan.colStyles[c];
          const list = styleRows(c);
          let lo = 0, hi = list.length - 1, best = -1;
          while (lo <= hi) { const mid = (lo + hi) >> 1; if (list[mid][0] < r) { best = mid; lo = mid + 1; } else hi = mid - 1; }
          if (best >= 0 && list[best][0] > sh.headerRow) return list[best][1];
          const nxt = best + 1;
          if (nxt < list.length && list[nxt][0] > r && list[nxt][0] < r + 50) return list[nxt][1];
          return null;
        };
      };

      const edits = new Map();
      const setEdit = function (r, c, ed) { if (!edits.has(r)) edits.set(r, new Map()); edits.get(r).set(c, ed); };
      const convertedGroups = new Set();
      // apakah sel berformula boleh diganti nilai? (tangani shared formula)
      const canReplace = function (r, c) {
        const info = scan.cellsByAddr.get(r + ':' + c);
        if (!info || !info.f) return true;
        if (info.f.array && info.f.arrayRef && info.f.arrayRef.indexOf(':') >= 0) return false;
        if (info.f.shared && info.f.master) {
          const group = scan.sharedGroups.get(info.f.si) || [];
          if (group.some(function (g) { return g.c !== c; })) return false;
          if (!convertedGroups.has(info.f.si)) {
            convertedGroups.add(info.f.si);
            group.forEach(function (g) { if (!(edits.get(g.r) && edits.get(g.r).has(g.c))) setEdit(g.r, g.c, { kind: 'dropFormula' }); });
            warnings.push('Sheet "' + sh.name + '": rumus shared di kolom ' + N.colLetter(c) + ' (grup ' + group.length + ' sel) diubah menjadi nilai karena sel induknya diisi.');
          }
        }
        return true;
      };

      rows.forEach(function (r) {
        const hInfo = scan.cellsByAddr.get(r.rowNum + ':' + hIdx);
        if (hInfo && hInfo.f && hasilPolicy === 'skip') {
          skippedFormulaCells++;
          writeLog.set(r.sheet + '!' + r.rowNum, 'TIDAK (HASIL SO berisi rumus — dilewati sesuai pengaturan)');
          return;
        }
        if (!canReplace(r.rowNum, hIdx)) {
          skippedFormulaCells++;
          writeLog.set(r.sheet + '!' + r.rowNum, 'TIDAK (HASIL SO bagian dari rumus array/shared lintas kolom)');
          warnings.push(sh.name + '!' + N.colLetter(hIdx) + r.rowNum + ': sel HASIL SO bagian dari rumus array/shared lintas kolom — tidak diubah.');
          return;
        }
        setEdit(r.rowNum, hIdx, { kind: 'value', value: r.hasilSo, fallbackStyle: fallbackStyle(r.rowNum, hIdx) });
        let log = 'YA (HASIL SO';
        if (nIdx !== null && r.nominalSo !== null) {
          const nInfo = scan.cellsByAddr.get(r.rowNum + ':' + nIdx);
          const hasF = nInfo && nInfo.f;
          if (nominalMode === 'formula' && pIdx !== null) {
            if (canReplace(r.rowNum, nIdx)) {
              setEdit(r.rowNum, nIdx, { kind: 'formula', formula: N.colLetter(hIdx) + r.rowNum + '*' + N.colLetter(pIdx) + r.rowNum, value: r.nominalSo, fallbackStyle: fallbackStyle(r.rowNum, nIdx) });
              log += ' + NOMINAL SO rumus';
            }
          } else if (hasF && nominalMode === 'auto') {
            setEdit(r.rowNum, nIdx, { kind: 'keep', value: r.nominalSo });
            log += ' + NOMINAL SO via rumus asli';
          } else if (canReplace(r.rowNum, nIdx)) {
            setEdit(r.rowNum, nIdx, { kind: 'value', value: r.nominalSo, fallbackStyle: fallbackStyle(r.rowNum, nIdx) });
            log += ' + NOMINAL SO nilai';
          }
        }
        writeLog.set(r.sheet + '!' + r.rowNum, log + ')');
      });
      const res = applySheetEdits(xml, edits);
      if (res.missingRows.length) warnings.push('Sheet "' + sh.name + '": ' + res.missingRows.length + ' baris tidak ditemukan di XML (' + res.missingRows.slice(0, 5).join(', ') + ').');
      totalWritten += res.written;
      totalRemovedFormulas += res.removedFormulas;
      zip.file(path, res.xml);
    }
    if (skippedFormulaCells) warnings.push(skippedFormulaCells + ' sel HASIL SO berisi rumus dan tidak ditimpa (lihat kolom "Ditulis ke Template" di sheet ' + SHEET_NAMES.audit + ').');
    if (totalRemovedFormulas) warnings.push(totalRemovedFormulas + ' rumus lama pada kolom HASIL SO/NOMINAL SO diganti dengan nilai hasil komper.');

    // ---------- 2. rantai kalkulasi & hitung ulang saat dibuka
    if (totalRemovedFormulas) {
      const ccRel = Object.values(wbRels).find(function (r) { return /\/calcChain$/.test(r.type); });
      if (ccRel) {
        const ccPath = X.resolvePath(wbPath, ccRel.target);
        zip.remove(ccPath);
        wbRelsXml = wbRelsXml.replace(new RegExp('<(?:\\w+:)?Relationship\\b[^>]*Id="' + ccRel.id + '"[^>]*?\\/?>(?:<\\/(?:\\w+:)?Relationship>)?'), '');
        const ct = await readText('[Content_Types].xml');
        zip.file('[Content_Types].xml', ct.replace(new RegExp('<(?:\\w+:)?Override\\b[^>]*PartName="/' + ccPath.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"[^>]*?\\/?>'), ''));
        warnings.push('calcChain.xml (cache urutan hitung) dihapus agar konsisten; Excel membuatnya ulang otomatis.');
      }
    }
    const calcRe = /<((?:\w+:)?)calcPr\b([^>]*?)\/?>/;
    if (calcRe.test(wbXml)) {
      wbXml = wbXml.replace(calcRe, function (all, p, attrs) {
        const a = attrs.replace(/\sfullCalcOnLoad\s*=\s*["'][^"']*["']/, '');
        return '<' + p + 'calcPr' + a + ' fullCalcOnLoad="1"/>';
      });
    } else {
      const p = (/<(\w+:)?workbook\b/.exec(wbXml) || [])[1] || '';
      let pos = -1;
      ['sheets', 'functionGroups', 'externalReferences', 'definedNames'].forEach(function (t) {
        const re = new RegExp('<\\/(?:\\w+:)?' + t + '>');
        const mm = re.exec(wbXml);
        if (mm && mm.index + mm[0].length > pos) pos = mm.index + mm[0].length;
      });
      if (pos > 0) wbXml = wbXml.slice(0, pos) + '<' + p + 'calcPr fullCalcOnLoad="1"/>' + wbXml.slice(pos);
    }

    // ---------- 3. sheet tambahan
    if (settings.addReportSheets !== false) {
      report('Membuat sheet laporan…');
      const stylesRel = Object.values(wbRels).find(function (r) { return /\/styles$/.test(r.type); });
      let S;
      if (stylesRel) {
        const sp = X.resolvePath(wbPath, stylesRel.target);
        const st = addStyles(await readText(sp));
        zip.file(sp, st.xml);
        S = st.S;
      } else {
        warnings.push('styles.xml tidak ada — sheet laporan dibuat tanpa warna.');
        S = { HEADER: 0, TITLE: 0, SECTION: 0, TEXT: 0, NUM: 0, INT: 0, RP: 0, GREEN: 0, BLUE: 0, YELLOW: 0, RED: 0, LABEL: 0, WRAP: 0, NOTE: 0, GRAY: 0 };
      }
      const bctx = Object.assign({}, ctx, { writeLog });
      const newSheets = [
        [SHEET_NAMES.analysis, buildAnalysisSheet(S, bctx)],
        [SHEET_NAMES.notFound, buildNotFoundSheet(S, bctx)],
        [SHEET_NAMES.dup, buildDupSheet(S, bctx)],
        [SHEET_NAMES.audit, buildAuditSheet(S, bctx)],
      ];
      const lower = existingNames.map(function (n) { return n.toLowerCase(); });
      const wbDir = wbPath.slice(0, wbPath.lastIndexOf('/') + 1);
      const wsPrefix = (/<(\w+:)?sheets\b/.exec(wbXml) || [])[1] || '';
      const relPrefix = (/<(\w+:)?Relationships\b/.exec(wbRelsXml) || [])[1] || '';
      let ct = await readText('[Content_Types].xml');
      const ctPrefix = (/<(\w+:)?Types\b/.exec(ct) || [])[1] || '';
      let n = 1;
      const usedIds = new Set(Object.keys(X.parseRels(wbRelsXml)));
      let sheetXmlAdd = '', relAdd = '', ctAdd = '';
      for (const pair of newSheets) {
        let name = pair[0], k = 2;
        while (lower.indexOf(name.toLowerCase()) >= 0) { name = (pair[0].slice(0, 26) + ' (' + k++ + ')'); }
        if (name !== pair[0]) warnings.push('Sheet "' + pair[0] + '" sudah ada di template — sheet baru dinamai "' + name + '".');
        lower.push(name.toLowerCase());
        while (zip.file(wbDir + 'worksheets/sheet' + n + '.xml')) n++;
        const target = 'worksheets/sheet' + n + '.xml';
        zip.file(wbDir + target, pair[1]);
        let rid = 'rIdKA' + n;
        while (usedIds.has(rid)) rid += 'x';
        usedIds.add(rid);
        maxSheetId++;
        sheetXmlAdd += '<' + wsPrefix + 'sheet xmlns:r="' + NS_REL + '" name="' + esc(name) + '" sheetId="' + maxSheetId + '" r:id="' + rid + '"/>';
        relAdd += '<' + relPrefix + 'Relationship Id="' + rid + '" Type="' + REL_SHEET + '" Target="' + target + '"/>';
        ctAdd += '<' + ctPrefix + 'Override PartName="/' + wbDir + target + '" ContentType="' + CT_SHEET + '"/>';
        n++;
      }
      wbXml = wbXml.replace(/<\/((?:\w+:)?)sheets>/, sheetXmlAdd + '</$1sheets>');
      wbRelsXml = wbRelsXml.replace(/<\/((?:\w+:)?)Relationships>/, relAdd + '</$1Relationships>');
      ct = ct.replace(/<\/((?:\w+:)?)Types>/, ctAdd + '</$1Types>');
      zip.file('[Content_Types].xml', ct);
    }
    zip.file(wbPath, wbXml);
    zip.file(wbRelsPath, wbRelsXml);

    report('Mengemas file Excel…');
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const base = ctx.templateName.replace(/\.(xlsx|xlsm)$/i, '');
    const stamp = (ctx.processedAt || '').replace(/[^0-9]/g, '').slice(0, 12);
    return {
      data, warnings,
      fileName: base + ' - KOMPER AUTO' + (stamp ? ' ' + stamp : '') + '.' + format,
      summary: { cellsWritten: totalWritten, formulasReplaced: totalRemovedFormulas, skippedFormulaCells },
    };
  }

  return { exportWorkbook, applySheetEdits, scanSheet, addStyles, buildSheet, SHEET_NAMES };
});
