/*!
 * KOMPER AUTO — analysis-engine.js
 * Statistik dashboard, katalog masalah (ANALISA KOMPER), daftar duplikat, SKU tidak ditemukan.
 */
(function (root, factory) {
  'use strict';
  const mod = factory(root);
  if (typeof module === 'object' && module.exports) module.exports = mod;
  root.KA = root.KA || {};
  root.KA.Analysis = mod;
})(typeof self !== 'undefined' ? self : globalThis, function (root) {
  'use strict';

  // color: green | blue | yellow | red | gray
  const ISSUE_CATALOG = [
    { no: 1, code: 'ODOO_FOUND', title: 'Kode Odoo ditemukan', color: 'green', side: 'template',
      cause: 'KODE ITEM template sama dengan productOdooCode di file SO (setelah normalisasi spasi & nol di depan).' },
    { no: 2, code: 'ODOO_EMPTY', title: 'Kode Odoo kosong', color: 'yellow', side: 'so',
      cause: 'Baris SO tidak memiliki productOdooCode. Pencocokan dialihkan ke productSapCode bila tersedia.' },
    { no: 3, code: 'SAP_USED', title: 'Kode SAP berhasil digunakan', color: 'blue', side: 'template',
      cause: 'Kode Odoo kosong/tidak cocok, tetapi KODE ITEM template sama dengan productSapCode (kode SAP utuh, tidak dipotong).' },
    { no: 4, code: 'NOT_FOUND', title: 'Kode Odoo dan SAP tidak ditemukan', color: 'red', side: 'template',
      cause: 'KODE ITEM template tidak ada sebagai kode Odoo maupun kode SAP di seluruh file SO.' },
    { no: 5, code: 'DUPLICATE', title: 'Kode duplikat', color: 'red', side: 'mixed',
      cause: 'Kode yang sama muncul lebih dari sekali (di file SO atau di template). Data tidak diambil sembarangan.' },
    { no: 6, code: 'NAME_DIFF', title: 'Nama produk berbeda', color: 'yellow', side: 'template',
      cause: 'Nama template berbeda dengan nama di file SO (penulisan berbeda, atau nama sama tetapi kode berbeda).' },
    { no: 7, code: 'VARIANT_DIFF', title: 'Produk mirip tetapi berbeda varian/ukuran', color: 'yellow', side: 'template',
      cause: 'Nama mirip tetapi ukuran (mis. 15G vs 30G) atau warna/shade (mis. 20C vs 21N) berbeda — bukan produk yang sama.' },
    { no: 8, code: 'QTY_EMPTY', title: 'Qty Fix kosong', color: 'yellow', side: 'so',
      cause: 'Kolom qtyFix kosong pada baris SO. HASIL SO tidak diisi karena belum valid.' },
    { no: 9, code: 'QTY_ZERO', title: 'Qty Fix bernilai nol', color: 'green', side: 'so',
      cause: 'qtyFix = 0. Tetap dianggap hasil valid jika kodenya cocok (stok fisik nol).' },
    { no: 10, code: 'FORMAT_DIFF', title: 'Kode dengan format berbeda', color: 'gray', side: 'template',
      cause: 'Kode tersimpan dengan format berbeda (teks vs angka, nol di depan, spasi) namun identik setelah normalisasi.' },
    { no: 11, code: 'SO_NOT_IN_TEMPLATE', title: 'Produk SO tidak terdapat dalam template', color: 'red', side: 'so',
      cause: 'Baris SO yang kodenya tidak cocok dengan KODE ITEM mana pun di template (atau tidak memiliki kode sama sekali).' },
    { no: 12, code: 'TEMPLATE_NOT_IN_SO', title: 'Produk template tidak ada di file SO', color: 'red', side: 'template',
      cause: 'SKU template yang tidak memperoleh data dari file SO melalui kode Odoo maupun SAP.' },
    // tambahan
    { no: 13, code: 'SO_NO_CODE', title: 'Baris SO tanpa kode Odoo & SAP', color: 'yellow', side: 'so',
      cause: 'productOdooCode dan productSapCode sama-sama kosong. Wajib pemeriksaan manual.' },
    { no: 14, code: 'QTY_INVALID', title: 'Qty Fix tidak valid', color: 'yellow', side: 'mixed',
      cause: 'qtyFix berisi teks atau bernilai negatif.' },
    { no: 15, code: 'PRICE_EMPTY', title: 'PRICELIST MT kosong', color: 'yellow', side: 'template',
      cause: 'PRICELIST MT kosong/tidak valid sehingga NOMINAL SO tidak dapat dihitung.' },
    { no: 16, code: 'TEMPLATE_CODE_EMPTY', title: 'KODE ITEM template kosong', color: 'yellow', side: 'template',
      cause: 'Baris template memiliki nama/harga tetapi KODE ITEM kosong.' },
    { no: 17, code: 'CODE_CONFLICT', title: 'Konflik kode Odoo vs SAP', color: 'yellow', side: 'template',
      cause: 'KODE ITEM cocok dengan kode Odoo satu produk sekaligus kode SAP produk lain.' },
  ];

  function soRef(r) { return r.file + ' [' + r.sheet + '] baris ' + r.rowNum; }

  function analyze(match, template, soFiles) {
    const rows = match.rows;
    const recs = match.soRecords;
    const byIssue = {};
    ISSUE_CATALOG.forEach(function (c) { byIssue[c.code] = []; });
    const push = function (code, item) { byIssue[code].push(item); };
    const tItem = function (r, info) { return { ref: r.sheet + '!' + r.rowNum, sheet: r.sheet, rowNum: r.rowNum, kode: r.kode, nama: r.nama, status: r.status, info: info || r.notes.join(' ') }; };
    const sItem = function (s, info) { return { ref: soRef(s), sheet: s.sheet, rowNum: s.rowNum, file: s.file, kode: s.odoo.raw || s.sap.raw, odoo: s.odoo.raw, sap: s.sap.raw, nama: s.name, qty: s.qty.raw, info: info }; };

    // ---- template side
    rows.forEach(function (r) {
      const has = function (c) { return r.issues.indexOf(c) >= 0; };
      if (r.method === 'ODOO' && r.status !== 'DUPLICATE') push('ODOO_FOUND', tItem(r, 'Kode Odoo sumber: ' + r.sources.map(function (s) { return s.odooRaw; }).join(', ')));
      if (r.method === 'SAP' && r.status !== 'DUPLICATE') push('SAP_USED', tItem(r, 'Kode SAP sumber: ' + r.sources.map(function (s) { return s.sapRaw; }).join(', ')));
      if (has('NOT_FOUND')) push('NOT_FOUND', tItem(r));
      if (has('NAME_DIFF') || has('NAME_SAME_CODE_DIFF')) push('NAME_DIFF', tItem(r));
      if (has('VARIANT_DIFF')) push('VARIANT_DIFF', tItem(r));
      if (has('FORMAT_DIFF')) push('FORMAT_DIFF', tItem(r));
      if (has('PRICE_EMPTY')) push('PRICE_EMPTY', tItem(r));
      if (has('TEMPLATE_CODE_EMPTY')) push('TEMPLATE_CODE_EMPTY', tItem(r));
      if (has('CODE_CONFLICT')) push('CODE_CONFLICT', tItem(r));
      if (has('QTY_INVALID')) push('QTY_INVALID', tItem(r));
      if (!r.sources.length) push('TEMPLATE_NOT_IN_SO', tItem(r));
    });

    // ---- SO side
    const soNotInTemplate = [];
    recs.forEach(function (s) {
      if (!s.odoo.key) push('ODOO_EMPTY', sItem(s, s.sap.key ? 'SAP tersedia: ' + s.sap.raw : 'SAP juga kosong'));
      if (s.qty.state === 'empty') push('QTY_EMPTY', sItem(s, s.consumedBy.length ? 'Dipakai template, HASIL SO tidak diisi' : 'Tidak dipakai template'));
      if (s.qty.state === 'ok' && s.qty.value === 0) push('QTY_ZERO', sItem(s, 'Hasil valid (0)'));
      if (s.qty.state === 'invalid' || s.qty.state === 'negative') push('QTY_INVALID', sItem(s, 'qtyFix = "' + s.qty.raw + '"'));
      if (!s.odoo.key && !s.sap.key) push('SO_NO_CODE', sItem(s, 'Pemeriksaan manual: cocokkan berdasarkan nama secara hati-hati.'));
      if (!s.consumedBy.length) {
        let reason = !s.odoo.key && !s.sap.key ? 'Kode Odoo & SAP kosong — pemeriksaan manual.' : 'Kode Odoo "' + (s.odoo.raw || '-') + '" / SAP "' + (s.sap.raw || '-') + '" tidak ada di template.';
        if (s.suggestedFor.length) {
          const t = rows[s.suggestedFor[0]];
          reason += ' Kemungkinan terkait template ' + t.sheet + '!' + t.rowNum + ' "' + t.nama + '" (perlu verifikasi).';
        }
        const it = sItem(s, reason);
        soNotInTemplate.push(it);
        push('SO_NOT_IN_TEMPLATE', it);
      }
    });

    // ---- grup duplikat
    const dupGroups = [];
    const usedBy = function (ids) {
      const set = new Set();
      ids.forEach(function (id) { recs[id].consumedBy.forEach(function (t) { set.add(rows[t].sheet + '!' + rows[t].rowNum); }); });
      return Array.from(set).join(', ');
    };
    const action = match.settings.duplicateMode === 'sum' ? 'qtyFix dijumlahkan (pengaturan)' : 'HASIL SO tidak diisi — pilih baris yang benar secara manual';
    [['ODOO', match.odooIdx], ['SAP', match.sapIdx]].forEach(function (pair) {
      pair[1].forEach(function (ids, key) {
        if (ids.length < 2) return;
        dupGroups.push({
          side: 'FILE SO', type: 'KODE ' + pair[0], key, count: ids.length, usedBy: usedBy(ids),
          action: usedBy(ids) ? action : 'Tidak dipakai template',
          entries: ids.map(function (id) { const s = recs[id]; return { ref: soRef(s), odoo: s.odoo.raw, sap: s.sap.raw, nama: s.name, qty: s.qty.raw }; }),
        });
      });
    });
    match.templateDup.forEach(function (list, key) {
      if (list.length < 2) return;
      dupGroups.push({
        side: 'TEMPLATE', type: 'KODE ITEM', key, count: list.length, usedBy: list.map(function (t) { return t.sheet + '!' + t.rowNum; }).join(', '),
        action: 'HASIL SO tidak diisi — hapus/perbaiki baris ganda di template',
        entries: list.map(function (t) { return { ref: t.sheet + '!' + t.rowNum, odoo: '', sap: '', nama: t.nama, qty: '' }; }),
      });
    });
    dupGroups.forEach(function (g) { push('DUPLICATE', { ref: g.side + ' / ' + g.type, kode: g.key, nama: g.entries.map(function (e) { return e.nama; }).filter(Boolean)[0] || '', info: g.count + 'x — ' + g.entries.map(function (e) { return e.ref; }).join('; ') + ' → ' + g.action }); });

    // ---- statistik
    const count = function (st) { return rows.filter(function (r) { return r.status === st; }).length; };
    const filled = rows.filter(function (r) { return r.write; });
    const soKeys = new Set();
    recs.forEach(function (s) { soKeys.add(s.odoo.key ? 'O:' + s.odoo.key : s.sap.key ? 'S:' + s.sap.key : 'N:' + s.name + '#' + s.id); });
    const stats = {
      templateSku: rows.length,
      templateSheets: template.sheets.length,
      soRows: recs.length,
      soUniqueSku: soKeys.size,
      soFiles: soFiles.length,
      matchOdoo: count('MATCH_ODOO'),
      matchSap: count('MATCH_SAP'),
      review: count('REVIEW'),
      duplicate: count('DUPLICATE'),
      notFound: count('NOT_FOUND'),
      dupGroups: dupGroups.length,
      filled: filled.length,
      totalQtyFilled: round2(filled.reduce(function (s, r) { return s + (r.hasilSo || 0); }, 0)),
      totalQtySo: round2(recs.reduce(function (s, r) { return s + (r.qty.state === 'ok' ? r.qty.value : 0); }, 0)),
      totalNominal: round2(filled.reduce(function (s, r) { return s + (r.nominalSo || 0); }, 0)),
      soNotInTemplate: soNotInTemplate.length,
      soNoCode: byIssue.SO_NO_CODE.length,
    };
    stats.matchRate = stats.templateSku ? Math.round(((stats.matchOdoo + stats.matchSap) / stats.templateSku) * 1000) / 10 : 0;

    // ---- per sheet
    const perSheet = template.sheets.map(function (sh) {
      const rs = rows.filter(function (r) { return r.sheet === sh.name; });
      const c = function (st) { return rs.filter(function (r) { return r.status === st; }).length; };
      return {
        sheet: sh.name, sku: rs.length, odoo: c('MATCH_ODOO'), sap: c('MATCH_SAP'), review: c('REVIEW'), duplicate: c('DUPLICATE'), notFound: c('NOT_FOUND'),
        qty: round2(rs.reduce(function (s, r) { return s + (r.write ? r.hasilSo : 0); }, 0)),
        nominal: round2(rs.reduce(function (s, r) { return s + (r.write && r.nominalSo ? r.nominalSo : 0); }, 0)),
      };
    });

    const issues = ISSUE_CATALOG.map(function (c) { return Object.assign({}, c, { count: byIssue[c.code].length, items: byIssue[c.code] }); });
    return {
      stats, issues, perSheet, dupGroups, soNotInTemplate,
      templateNotInSo: byIssue.TEMPLATE_NOT_IN_SO,
    };
  }

  function round2(n) { return Math.round(n * 100) / 100; }

  /** Ringkasan file untuk kartu validasi di halaman Upload. */
  function summarizeParsed(p, kind) {
    if (kind === 'template') {
      return {
        kind, engine: p.engine, format: p.format,
        sheets: p.sheets.map(function (s) {
          return { name: s.name, headerRow: s.headerRow, rows: s.rows.length, skippedRows: s.skippedRows, warnings: s.warnings,
            columns: Object.keys(s.columns).reduce(function (o, k) { o[k] = s.columns[k].letter + ' · ' + s.columns[k].header; return o; }, {}) };
        }),
        skippedSheets: p.skippedSheets, sheetOrder: p.sheetOrder,
      };
    }
    return {
      kind, engine: p.engine, format: p.format, rows: p.rows.length, warnings: p.warnings,
      sheets: p.sheets.map(function (s) {
        return { name: s.name, headerRow: s.headerRow, rows: s.rowCount,
          columns: Object.keys(s.columns).reduce(function (o, k) { o[k] = s.columns[k].letter + ' · ' + s.columns[k].header; return o; }, {}) };
      }),
      skippedSheets: p.skippedSheets,
    };
  }

  /** Hasil yang dikirim ke UI (tanpa indeks internal yang besar). */
  function packResult(template, match, analysis, soFiles) {
    return {
      rows: match.rows.map(function (r) {
        return {
          id: r.id, sheet: r.sheet, rowNum: r.rowNum, kode: r.kode, kodeKey: r.kodeKey, nama: r.nama, pricelist: r.pricelist,
          hasilSo: r.hasilSo, nominalSo: r.nominalSo, write: r.write, method: r.method, methodLabel: r.methodLabel,
          status: r.status, statusLabel: r.statusLabel, issues: r.issues, notes: r.notes, sources: r.sources, candidates: r.candidates,
          dupSummed: !!r.dupSummed, hasilSoFormula: r.hasilSoFormula,
        };
      }),
      analysis: { stats: analysis.stats, perSheet: analysis.perSheet, dupGroups: analysis.dupGroups,
        issues: analysis.issues.map(function (i) { return Object.assign({}, i); }) },
      templateSheets: template.sheets.map(function (s) { return s.name; }),
      soFiles: soFiles.map(function (f) { return { name: f.fileName, rows: f.rows.length }; }),
    };
  }

  return { analyze, ISSUE_CATALOG, summarizeParsed, packResult };
});
