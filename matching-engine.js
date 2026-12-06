/*!
 * KOMPER AUTO — matching-engine.js
 * Pencocokan bertingkat: (1) kode Odoo → (2) kode SAP → (3) verifikasi nama (saran, tidak mengisi).
 * Qty diambil HANYA dari kolom qtyFix (atau kolom yang dipilih pengguna di Pengaturan).
 */
(function (root, factory) {
  'use strict';
  const mod = factory(root);
  if (typeof module === 'object' && module.exports) module.exports = mod;
  root.KA = root.KA || {};
  root.KA.Matching = mod;
})(typeof self !== 'undefined' ? self : globalThis, function (root) {
  'use strict';

  const N = (root.KA && root.KA.Normalization) || (typeof require === 'function' ? require('./normalization.js') : null);

  const STATUS = {
    MATCH_ODOO: 'MATCH_ODOO',   // hijau
    MATCH_SAP: 'MATCH_SAP',     // biru
    REVIEW: 'REVIEW',           // kuning
    DUPLICATE: 'DUPLICATE',     // merah
    NOT_FOUND: 'NOT_FOUND',     // merah
  };
  const STATUS_LABEL = {
    MATCH_ODOO: 'COCOK (ODOO)', MATCH_SAP: 'COCOK (SAP)', REVIEW: 'PERLU PEMERIKSAAN',
    DUPLICATE: 'DUPLIKAT', NOT_FOUND: 'TIDAK DITEMUKAN',
  };
  const METHOD_LABEL = { ODOO: 'KODE ODOO', SAP: 'KODE SAP', NAME: 'NAMA (SARAN)', NONE: '-' };

  const DEFAULT_SETTINGS = {
    qtyColumn: 'qtyFix',
    sapStripLeadingZeros: true,
    duplicateMode: 'flag',          // 'flag' = tandai & kosongkan | 'sum' = jumlahkan qtyFix
    fillOnNameMismatch: true,       // kode cocok tetapi nama beda varian: tetap isi HASIL SO (status kuning)
    unmatchedFill: 'blank',         // 'blank' | 'zero' untuk SKU template yang tidak ada di file SO
    nameThreshold: 0.6,
  };

  const tick = function () { return new Promise(function (r) { setTimeout(r, 0); }); };
  const round2 = function (n) { return Math.round(n * 100) / 100; };

  function cancelled(ctx) {
    if (ctx && ctx.isCancelled && ctx.isCancelled()) {
      const e = new Error('Proses dibatalkan oleh pengguna.'); e.code = 'CANCELLED'; throw e;
    }
  }

  function qtyInfo(v) {
    const p = N.parseNumber(v);
    if (p.empty) return { state: 'empty', value: null, raw: p.raw };
    if (!p.ok) return { state: 'invalid', value: null, raw: p.raw };
    if (p.value < 0) return { state: 'negative', value: p.value, raw: p.raw };
    return { state: 'ok', value: p.value, raw: p.raw };
  }

  /** Siapkan rekaman SO + indeks Odoo & SAP. */
  function buildSoIndex(soFiles, settings) {
    const records = [];
    const odooIdx = new Map();
    const sapIdx = new Map();
    soFiles.forEach(function (f) {
      f.rows.forEach(function (r) {
        const rec = {
          id: records.length,
          file: r.file, sheet: r.sheet, rowNum: r.rowNum,
          odoo: N.normalizeOdoo(r.odooValue),
          sap: N.normalizeSap(r.sapValue, settings),
          name: r.name,
          nameInfo: N.analyzeName(r.name),
          qty: qtyInfo(r.qtyValue),
          consumedBy: [],
          suggestedFor: [],
        };
        records.push(rec);
        if (rec.odoo.key) { if (!odooIdx.has(rec.odoo.key)) odooIdx.set(rec.odoo.key, []); odooIdx.get(rec.odoo.key).push(rec.id); }
        if (rec.sap.key) { if (!sapIdx.has(rec.sap.key)) sapIdx.set(rec.sap.key, []); sapIdx.get(rec.sap.key).push(rec.id); }
      });
    });
    return { records, odooIdx, sapIdx };
  }

  function sourceOf(rec) {
    return {
      soId: rec.id, file: rec.file, sheet: rec.sheet, rowNum: rec.rowNum,
      odooRaw: rec.odoo.raw, odooKey: rec.odoo.key, sapRaw: rec.sap.raw, sapKey: rec.sap.key,
      name: rec.name, qtyRaw: rec.qty.raw, qty: rec.qty.value, qtyState: rec.qty.state,
    };
  }

  /** Kunci duplikasi kode template (kode numerik tanpa nol di depan). */
  function templateDupKey(v) {
    const c = N.cleanCode(v);
    return N.isNumericCode(c) ? N.stripLeadingZeros(c) : c;
  }

  /**
   * Jalankan pencocokan.
   * @returns {Promise<{rows, soRecords, soIndexStats, settings}>}
   */
  async function runMatching(template, soFiles, userSettings, ctx) {
    const settings = Object.assign({}, DEFAULT_SETTINGS, userSettings || {});
    const report = function (msg, pct) { if (ctx && ctx.onProgress) ctx.onProgress(msg, pct); };

    report('Membangun indeks kode Odoo & SAP…', 0);
    const so = buildSoIndex(soFiles, settings);
    const recs = so.records;

    // ---- daftar baris template + deteksi duplikat di template
    const tRows = [];
    template.sheets.forEach(function (sh) { sh.rows.forEach(function (r) { tRows.push(r); }); });
    const tDup = new Map();
    tRows.forEach(function (t) {
      const k = templateDupKey(t.kodeValue);
      if (!k) return;
      if (!tDup.has(k)) tDup.set(k, []);
      tDup.get(k).push(t);
    });

    const results = [];
    const total = tRows.length || 1;

    // ---------------------------------------------------------- TAHAP 1 & 2: kode
    for (let i = 0; i < tRows.length; i++) {
      if (i % 1500 === 0) { cancelled(ctx); report('Mencocokkan kode: ' + i + ' / ' + tRows.length, Math.round((i / total) * 70)); await tick(); }
      const t = tRows[i];
      const codes = N.normalizeTemplateCode(t.kodeValue, settings);
      const res = {
        id: i, sheet: t.sheet, rowNum: t.rowNum,
        kode: t.kodeRaw, kodeKey: codes.odoo.key, nama: t.nama,
        pricelist: t.pricelist, pricelistRaw: t.pricelistRaw,
        hasilSo: null, nominalSo: null, write: false,
        method: 'NONE', status: STATUS.NOT_FOUND,
        issues: [], notes: [], sources: [], candidates: [],
        hasilSoFormula: t.hasilSoFormula, nominalFormula: t.nominalFormula,
        kantor: t.kantor, selisih: t.selisih,
      };
      results.push(res);
      const addIssue = function (code, note) { if (res.issues.indexOf(code) < 0) res.issues.push(code); if (note) res.notes.push(note); };

      if (!codes.odoo.key) {
        res.status = STATUS.REVIEW;
        addIssue('TEMPLATE_CODE_EMPTY', 'KODE ITEM pada template kosong — tidak dapat dicocokkan berdasarkan kode.');
        res._needName = true;
        continue;
      }
      if (codes.odoo.changed && codes.odoo.notes.length) addIssue('FORMAT_DIFF', 'Format KODE ITEM template "' + t.kodeRaw + '" dinormalisasi menjadi "' + codes.odoo.key + '" (' + codes.odoo.notes.join(', ') + ').');

      // PRIORITAS 1: Odoo
      let hits = so.odooIdx.get(codes.odoo.key) || null;
      let method = hits ? 'ODOO' : null;
      // PRIORITAS 2: SAP
      if (!hits) {
        hits = so.sapIdx.get(codes.sap.key) || null;
        if (hits) method = 'SAP';
      }
      if (!hits) { res._needName = true; continue; }

      res.method = method;
      const hitRecs = hits.map(function (id) { return recs[id]; });
      hitRecs.forEach(function (r) { r.consumedBy.push(res.id); res.sources.push(sourceOf(r)); });

      // konflik: kode template juga cocok dengan SAP milik produk lain
      if (method === 'ODOO') {
        const sapHits = (so.sapIdx.get(codes.sap.key) || []).filter(function (id) { return hits.indexOf(id) < 0; });
        if (sapHits.length) {
          addIssue('CODE_CONFLICT', 'KODE ITEM juga sama dengan kode SAP produk lain di file SO (' + sapHits.map(function (id) { return recs[id].name || recs[id].sap.raw; }).slice(0, 3).join('; ') + '). Dipakai hasil Odoo, mohon verifikasi.');
        }
      }

      // format kode berbeda (sumber vs template)
      hitRecs.forEach(function (r) {
        const src = method === 'ODOO' ? r.odoo : r.sap;
        if (src.raw !== String(t.kodeRaw)) {
          addIssue('FORMAT_DIFF', 'Format kode berbeda: SO "' + src.raw + '" vs template "' + t.kodeRaw + '" → keduanya dinormalisasi menjadi "' + src.key + '".');
        }
        if (method === 'SAP' && !r.odoo.key) addIssue('ODOO_EMPTY', 'Kode Odoo kosong pada file SO (' + r.file + ' baris ' + r.rowNum + '); dicocokkan melalui kode SAP ' + r.sap.raw + '.');
        if (method === 'SAP' && r.odoo.key) addIssue('ODOO_MISMATCH', 'Kode Odoo di file SO (' + r.odoo.raw + ') tidak sama dengan KODE ITEM template; dicocokkan melalui kode SAP.');
      });

      // ---- duplikat di file SO
      if (hitRecs.length > 1) {
        const allOk = hitRecs.every(function (r) { return r.qty.state === 'ok'; });
        const locs = hitRecs.map(function (r) { return r.file + ' [' + r.sheet + '] baris ' + r.rowNum + ' (qty ' + (r.qty.raw || 'kosong') + ')'; }).join('; ');
        if (settings.duplicateMode === 'sum' && allOk) {
          res.hasilSo = round2(hitRecs.reduce(function (s, r) { return s + r.qty.value; }, 0));
          res.status = method === 'ODOO' ? STATUS.MATCH_ODOO : STATUS.MATCH_SAP;
          res.dupSummed = true;
          addIssue('DUPLICATE', 'Kode ' + (method === 'ODOO' ? 'Odoo' : 'SAP') + ' muncul ' + hitRecs.length + ' kali; qtyFix DIJUMLAHKAN sesuai pengaturan: ' + locs + '.');
        } else {
          res.status = STATUS.DUPLICATE;
          addIssue('DUPLICATE', 'Kode ' + (method === 'ODOO' ? 'Odoo' : 'SAP') + ' "' + (method === 'ODOO' ? codes.odoo.key : codes.sap.key) + '" muncul ' + hitRecs.length + ' kali di file SO: ' + locs + '. HASIL SO tidak diisi agar tidak mengambil data sembarangan.' + (settings.duplicateMode === 'sum' && !allOk ? ' (Tidak dijumlahkan karena ada qtyFix kosong/tidak valid.)' : ''));
          continue;
        }
      } else {
        const r = hitRecs[0];
        res.status = method === 'ODOO' ? STATUS.MATCH_ODOO : STATUS.MATCH_SAP;
        if (r.qty.state === 'empty') {
          res.status = STATUS.REVIEW;
          addIssue('QTY_EMPTY', 'Qty Fix kosong pada ' + r.file + ' baris ' + r.rowNum + ' — HASIL SO tidak diisi.');
        } else if (r.qty.state === 'invalid') {
          res.status = STATUS.REVIEW;
          addIssue('QTY_INVALID', 'Qty Fix bukan angka ("' + r.qty.raw + '") pada ' + r.file + ' baris ' + r.rowNum + ' — HASIL SO tidak diisi.');
        } else if (r.qty.state === 'negative') {
          res.status = STATUS.REVIEW;
          addIssue('QTY_INVALID', 'Qty Fix bernilai negatif (' + r.qty.raw + ') pada ' + r.file + ' baris ' + r.rowNum + ' — HASIL SO tidak diisi.');
        } else {
          res.hasilSo = r.qty.value;
          if (r.qty.value === 0) addIssue('QTY_ZERO', 'Qty Fix = 0 — hasil valid (produk dihitung dan stok fisik nol).');
        }
      }

      // ---- verifikasi nama untuk hasil kode
      if (t.nama) {
        hitRecs.forEach(function (r) {
          if (!r.name) return;
          const cmp = N.compareNames(t.nama, r.nameInfo);
          if (cmp.kind === 'SPELLING') addIssue('NAME_DIFF', 'Nama berbeda penulisan (kode cocok): template "' + t.nama + '" vs SO "' + r.name + '".');
          else if (cmp.kind === 'SIZE_DIFF' || cmp.kind === 'VARIANT_DIFF') {
            addIssue('VARIANT_DIFF', 'Kode cocok tetapi nama menunjukkan ' + cmp.detail + ': template "' + t.nama + '" vs SO "' + r.name + '". Periksa master data kode.');
            if (res.status === STATUS.MATCH_ODOO || res.status === STATUS.MATCH_SAP) res.status = STATUS.REVIEW;
            if (!settings.fillOnNameMismatch) { res.hasilSo = null; res.notes.push('HASIL SO ditahan (pengaturan: jangan isi bila nama beda varian).'); }
          } else if (cmp.kind === 'DIFFERENT') {
            addIssue('NAME_DIFF', 'Kode cocok tetapi nama sangat berbeda: template "' + t.nama + '" vs SO "' + r.name + '". Periksa master data kode.');
            if (res.status === STATUS.MATCH_ODOO || res.status === STATUS.MATCH_SAP) res.status = STATUS.REVIEW;
            if (!settings.fillOnNameMismatch) { res.hasilSo = null; res.notes.push('HASIL SO ditahan (pengaturan: jangan isi bila nama berbeda).'); }
          }
        });
      }
      if (res.issues.indexOf('CODE_CONFLICT') >= 0 && res.status !== STATUS.DUPLICATE) res.status = STATUS.REVIEW;
    }

    // ---------------------------------------------------------- duplikat di template
    const byLoc = new Map();
    results.forEach(function (r) { byLoc.set(r.sheet + '\u0000' + r.rowNum, r); });
    tDup.forEach(function (list, key) {
      if (list.length < 2) return;
      const where = list.map(function (t) { return t.sheet + '!' + t.rowNum; }).join(', ');
      list.forEach(function (t) {
        const res = byLoc.get(t.sheet + '\u0000' + t.rowNum);
        if (!res) return;
        res.issues.push('TEMPLATE_DUPLICATE');
        res.notes.push('KODE ITEM "' + key + '" muncul ' + list.length + ' kali di template (' + where + '). HASIL SO tidak diisi untuk mencegah penghitungan ganda.');
        res.status = STATUS.DUPLICATE;
        res.hasilSo = null;
        res.dupSummed = false;
      });
    });

    // ---------------------------------------------------------- TAHAP 3: verifikasi nama (saran saja)
    cancelled(ctx);
    report('Verifikasi nama produk…', 75);
    const free = recs.filter(function (r) { return r.consumedBy.length === 0 && r.nameInfo.tokens.length; });
    const tokenIdx = new Map();
    free.forEach(function (r) {
      new Set(r.nameInfo.tokens.concat(r.nameInfo.sizes)).forEach(function (tok) {
        if (!tokenIdx.has(tok)) tokenIdx.set(tok, []);
        tokenIdx.get(tok).push(r.id);
      });
    });
    const maxDf = Math.max(50, Math.floor(free.length * 0.3));
    const needName = results.filter(function (r) { return r._needName; });
    for (let i = 0; i < needName.length; i++) {
      if (i % 500 === 0) { cancelled(ctx); report('Verifikasi nama: ' + i + ' / ' + needName.length, 75 + Math.round((i / Math.max(1, needName.length)) * 20)); await tick(); }
      const res = needName[i];
      delete res._needName;
      const isCodeEmpty = res.issues.indexOf('TEMPLATE_CODE_EMPTY') >= 0;
      if (!isCodeEmpty && res.status !== STATUS.DUPLICATE) {
        res.status = STATUS.NOT_FOUND;
        res.issues.push('NOT_FOUND');
        res.notes.push('KODE ITEM "' + res.kode + '" tidak ditemukan sebagai kode Odoo maupun kode SAP di file SO.');
      }
      if (!res.nama) continue;
      const tInfo = N.analyzeName(res.nama);
      const counts = new Map();
      new Set(tInfo.tokens.concat(tInfo.sizes)).forEach(function (tok) {
        const ids = tokenIdx.get(tok);
        if (!ids || ids.length > maxDf) return;
        ids.forEach(function (id) { counts.set(id, (counts.get(id) || 0) + 1); });
      });
      const minShared = Math.min(2, tInfo.tokens.length);
      const cands = [];
      counts.forEach(function (c, id) {
        if (c < minShared) return;
        const r = recs[id];
        const cmp = N.compareNames(tInfo, r.nameInfo);
        if (cmp.kind === 'DIFFERENT' || cmp.score < settings.nameThreshold && cmp.kind !== 'EXACT' && cmp.kind !== 'SPELLING') return;
        cands.push({ soId: id, kind: cmp.kind, score: Math.round(cmp.score * 100) / 100, detail: cmp.detail, name: r.name, odooRaw: r.odoo.raw, sapRaw: r.sap.raw, qtyRaw: r.qty.raw, file: r.file, rowNum: r.rowNum });
      });
      const rank = { EXACT: 4, SPELLING: 3, SIZE_DIFF: 1, VARIANT_DIFF: 1 };
      cands.sort(function (a, b) { return (rank[b.kind] - rank[a.kind]) || (b.score - a.score); });
      res.candidates = cands.slice(0, 3);
      res.candidates.forEach(function (c) { recs[c.soId].suggestedFor.push(res.id); });
      const best = res.candidates[0];
      if (!best) continue;
      const codeTxt = function (c) { return 'Odoo "' + (c.odooRaw || 'kosong') + '", SAP "' + (c.sapRaw || 'kosong') + '"'; };
      if (best.kind === 'EXACT' || best.kind === 'SPELLING') {
        if (res.status !== STATUS.DUPLICATE) res.status = STATUS.REVIEW;
        res.method = 'NAME';
        res.issues.push(best.kind === 'EXACT' ? 'NAME_SAME_CODE_DIFF' : 'NAME_DIFF');
        res.notes.push((best.kind === 'EXACT' ? 'Nama sama persis' : 'Nama mirip (beda penulisan)') + ' dengan produk SO "' + best.name + '" (' + codeTxt(best) + ', qtyFix ' + (best.qtyRaw || 'kosong') + ', ' + best.file + ' baris ' + best.rowNum + ') tetapi KODE berbeda/kosong. HASIL SO TIDAK diisi otomatis — verifikasi manual.');
      } else {
        res.issues.push('VARIANT_DIFF');
        res.notes.push('Ada produk mirip tetapi ' + best.detail + ': "' + best.name + '" (' + codeTxt(best) + '). Bukan produk yang sama — tidak dicocokkan.');
      }
    }

    // ---------------------------------------------------------- isi nol untuk SKU tak ditemukan (opsional)
    if (settings.unmatchedFill === 'zero') {
      results.forEach(function (r) {
        if (r.status === STATUS.NOT_FOUND) { r.hasilSo = 0; r.notes.push('HASIL SO diisi 0 (pengaturan: SKU template yang tidak ada di file SO dianggap 0).'); }
      });
    }

    // ---------------------------------------------------------- TAHAP 4: nominal
    report('Menghitung NOMINAL SO…', 96);
    results.forEach(function (r) {
      if (r.hasilSo === null || r.hasilSo === undefined) { r.nominalSo = null; r.write = false; return; }
      r.write = true;
      if (r.pricelist === null || r.pricelist === undefined) {
        r.nominalSo = null;
        r.issues.push('PRICE_EMPTY');
        r.notes.push('PRICELIST MT kosong/tidak valid ("' + (r.pricelistRaw || '') + '") — NOMINAL SO tidak dihitung.');
        if (r.status === STATUS.MATCH_ODOO || r.status === STATUS.MATCH_SAP) r.status = STATUS.REVIEW;
      } else {
        r.nominalSo = round2(r.hasilSo * r.pricelist);
      }
    });

    // label
    results.forEach(function (r) {
      r.statusLabel = STATUS_LABEL[r.status];
      r.methodLabel = METHOD_LABEL[r.method];
      if (!r.notes.length) r.notes.push(r.method === 'ODOO' ? 'Cocok melalui kode Odoo.' : r.method === 'SAP' ? 'Cocok melalui kode SAP.' : '');
    });

    report('Pencocokan selesai.', 100);
    return { rows: results, soRecords: recs, settings, odooIdx: so.odooIdx, sapIdx: so.sapIdx, templateDup: tDup };
  }

  return { runMatching, buildSoIndex, STATUS, STATUS_LABEL, METHOD_LABEL, DEFAULT_SETTINGS, templateDupKey };
});
