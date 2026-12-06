/*!
 * KOMPER AUTO — normalization.js
 * Normalisasi kode Odoo, kode SAP, nama produk, angka, dan header.
 * Dapat dipakai di browser (window), Web Worker (self) dan Node.js (module.exports).
 */
(function (root, factory) {
  'use strict';
  const mod = factory();
  if (typeof module === 'object' && module.exports) module.exports = mod;
  root.KA = root.KA || {};
  root.KA.Normalization = mod;
})(typeof self !== 'undefined' ? self : globalThis, function () {
  'use strict';

  // Karakter tak terlihat yang sering ikut dari copy-paste / ekspor sistem.
  const INVISIBLE_RE = /[ ​‌‍⁠﻿  ]/g;

  /** Ubah nilai sel apa pun menjadi string mentah (tanpa trim) untuk audit. */
  function toRawString(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') {
      if (!isFinite(v)) return '';
      return Number.isInteger(v) ? expandScientific(String(v)) : String(v);
    }
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    return String(v);
  }

  /**
   * Ubah notasi ilmiah (4.000103297E9) menjadi deret digit utuh tanpa kehilangan digit.
   * Mengembalikan string asli bila bukan notasi ilmiah.
   */
  function expandScientific(s) {
    const m = /^([+-]?)(\d+)(?:\.(\d+))?[eE]([+-]?\d+)$/.exec(s);
    if (!m) return s;
    const sign = m[1] === '-' ? '-' : '';
    const intPart = m[2];
    const frac = m[3] || '';
    const exp = parseInt(m[4], 10);
    let digits = intPart + frac;
    let pointPos = intPart.length + exp;
    if (pointPos <= 0) return sign + '0.' + '0'.repeat(-pointPos) + digits;
    if (pointPos >= digits.length) return sign + digits + '0'.repeat(pointPos - digits.length);
    return sign + digits.slice(0, pointPos) + '.' + digits.slice(pointPos);
  }

  /** Bersihkan string kode: hapus spasi tak terlihat, spasi, ubah ke huruf besar. */
  function cleanCode(v) {
    let s = toRawString(v).replace(INVISIBLE_RE, ' ').trim();
    if (!s) return '';
    // Hapus tanda kutip pembuka (format teks Excel) dan semua spasi di dalam kode.
    s = s.replace(/^'+/, '').replace(/\s+/g, '').toUpperCase();
    s = expandScientific(s);
    // "8477.0" / "8477.00" (angka yang tersimpan sebagai float) => "8477"
    const dec = /^(\d+)\.0+$/.exec(s);
    if (dec) s = dec[1];
    return s;
  }

  function isNumericCode(s) {
    return /^\d+$/.test(s);
  }

  function stripLeadingZeros(s) {
    const t = s.replace(/^0+/, '');
    return t === '' ? '0' : t;
  }

  /**
   * Normalisasi kode Odoo (PRIORITAS 1).
   * - spasi dibuang, huruf besar
   * - kode numerik: nol di depan dihapus (08477 => 8477, 0009 => 9)
   * Mengembalikan { key, raw, changed, notes[] }.
   */
  function normalizeOdoo(v) {
    const raw = toRawString(v);
    let key = cleanCode(v);
    const notes = [];
    if (!key) return { key: '', raw, changed: false, notes };
    if (isNumericCode(key)) {
      const z = stripLeadingZeros(key);
      if (z !== key) notes.push('nol di depan dihapus');
      key = z;
    }
    if (typeof v === 'number') notes.push('tersimpan sebagai angka');
    if (raw.trim() !== raw || /\s/.test(raw.trim())) notes.push('mengandung spasi');
    const changed = key !== raw;
    return { key, raw, changed, notes };
  }

  /**
   * Normalisasi kode SAP (PRIORITAS 2) — terpisah dari Odoo.
   * - kode TIDAK dipotong, seluruh digit dipertahankan (4000103297 tetap 4000103297)
   * - opsi alpha: nol di depan diabaikan HANYA untuk pembandingan (konvensi ALPHA SAP:
   *   000000004000103297 == 4000103297). Kode asli tetap disimpan untuk audit.
   */
  function normalizeSap(v, opts) {
    const stripZeros = !opts || opts.sapStripLeadingZeros !== false;
    const raw = toRawString(v);
    let key = cleanCode(v);
    const notes = [];
    if (!key) return { key: '', raw, changed: false, notes };
    if (isNumericCode(key) && stripZeros) {
      const z = stripLeadingZeros(key);
      if (z !== key) notes.push('nol di depan (format ALPHA SAP) diabaikan');
      key = z;
    }
    if (typeof v === 'number') notes.push('tersimpan sebagai angka');
    if (raw.trim() !== raw || /\s/.test(raw.trim())) notes.push('mengandung spasi');
    const changed = key !== raw;
    return { key, raw, changed, notes };
  }

  /** Kunci kode template (KODE ITEM) — dibandingkan dengan indeks Odoo & SAP. */
  function normalizeTemplateCode(v, opts) {
    // Template dibandingkan dengan dua indeks; masing-masing memakai aturannya sendiri.
    return {
      odoo: normalizeOdoo(v),
      sap: normalizeSap(v, opts),
    };
  }

  // ---------------------------------------------------------------- angka
  /**
   * Parse angka dari sel. Mendukung number asli dan teks gaya Indonesia
   * ("Rp142.000", "1.234,5") maupun gaya internasional ("1,234.5").
   * Mengembalikan { ok, value, empty, raw }.
   */
  function parseNumber(v) {
    if (v === null || v === undefined) return { ok: false, empty: true, value: null, raw: '' };
    if (typeof v === 'number') return isFinite(v) ? { ok: true, empty: false, value: v, raw: String(v) } : { ok: false, empty: false, value: null, raw: String(v) };
    if (typeof v === 'boolean') return { ok: false, empty: false, value: null, raw: String(v) };
    let s = String(v).replace(INVISIBLE_RE, ' ').trim();
    if (s === '' || s === '-') return { ok: false, empty: true, value: null, raw: String(v) };
    const raw = s;
    s = s.replace(/^rp\.?/i, '').replace(/\s+/g, '');
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (s.startsWith('-')) { neg = !neg; s = s.slice(1); }
    if (!/^[\d.,]+([eE][+-]?\d+)?$/.test(s)) return { ok: false, empty: false, value: null, raw };
    const hasDot = s.includes('.'), hasComma = s.includes(',');
    if (hasDot && hasComma) {
      // pemisah desimal = tanda yang muncul terakhir
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.');
      else s = s.replace(/,/g, '');
    } else if (hasComma) {
      // "1,5" => desimal; "1,234" atau "1,234,567" => ribuan
      s = /^\d{1,3}(,\d{3})+$/.test(s) ? s.replace(/,/g, '') : s.replace(',', '.');
    } else if (hasDot) {
      // "142.000" / "1.234.567" => ribuan (gaya Indonesia); "1.5" => desimal
      if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');
    }
    const n = Number(s);
    if (!isFinite(n)) return { ok: false, empty: false, value: null, raw };
    return { ok: true, empty: false, value: neg ? -n : n, raw };
  }

  // ---------------------------------------------------------------- nama produk
  const UNIT_MAP = {
    ML: 'ML', MLT: 'ML', L: 'L', LT: 'L', LTR: 'L', LITER: 'L',
    G: 'G', GR: 'G', GRM: 'G', GRAM: 'G', GM: 'G', GRS: 'G', KG: 'KG', MG: 'MG',
    OZ: 'OZ', PCS: 'PCS', PC: 'PCS', S: 'S', SHEET: 'S', SHEETS: 'S', SACHET: 'SACHET', SCT: 'SACHET',
  };
  const SIZE_RE = /(\d+(?:[.,]\d+)?)\s*(ML|MLT|LTR|LITER|LT|L|GRAM|GRM|GRS|GR|GM|G|KG|MG|OZ|PCS|PC|SHEETS|SHEET|SACHET|SCT|S)(?![A-Z])/g;

  function baseName(v) {
    return toRawString(v).replace(INVISIBLE_RE, ' ').toUpperCase()
      .replace(/&/g, ' AND ')
      .replace(/[^A-Z0-9.,]+/g, ' ')
      .replace(/(\D)[.,]|[.,](\D)/g, '$1 $2')
      .replace(/\s+/g, ' ').trim();
  }

  /**
   * Analisis nama: token dasar, token ukuran (dinormalisasi: "15 GR" => "15G"),
   * token varian (mengandung angka / kode shade seperti 20C, 02).
   */
  function analyzeName(v) {
    const b = baseName(v);
    const sizes = [];
    const withoutSizes = b.replace(SIZE_RE, function (_, num, unit) {
      sizes.push(num.replace(',', '.').replace(/\.0+$/, '') + UNIT_MAP[unit]);
      return ' ';
    }).replace(/\s+/g, ' ').trim();
    const tokens = withoutSizes ? withoutSizes.split(' ').filter(Boolean) : [];
    const compact = tokens.join('');
    return { base: b, tokens, sizes: sizes.sort(), compact, full: tokens.concat(sizes).join(' ') };
  }

  function levenshtein(a, b, max) {
    if (a === b) return 0;
    if (Math.abs(a.length - b.length) > max) return max + 1;
    let prev = new Array(b.length + 1);
    for (let j = 0; j <= b.length; j++) prev[j] = j;
    for (let i = 1; i <= a.length; i++) {
      const cur = [i];
      let rowMin = i;
      for (let j = 1; j <= b.length; j++) {
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
        if (cur[j] < rowMin) rowMin = cur[j];
      }
      if (rowMin > max) return max + 1;
      prev = cur;
    }
    return prev[b.length];
  }

  function bigrams(s) {
    const m = new Map();
    for (let i = 0; i < s.length - 1; i++) {
      const g = s.substr(i, 2);
      m.set(g, (m.get(g) || 0) + 1);
    }
    return m;
  }

  function dice(a, b) {
    if (!a.length || !b.length) return 0;
    if (a === b) return 1;
    const A = bigrams(a), B = bigrams(b);
    let inter = 0, total = 0;
    A.forEach(function (c, g) { total += c; if (B.has(g)) inter += Math.min(c, B.get(g)); });
    B.forEach(function (c) { total += c; });
    return total ? (2 * inter) / total : 0;
  }

  const hasDigit = function (t) { return /\d/.test(t); };

  /**
   * Bandingkan dua nama produk dan klasifikasikan perbedaannya.
   * kind:
   *   EXACT         nama sama persis (setelah normalisasi huruf/spasi)
   *   SPELLING      penulisan berbeda, isi sama (spasi/tanda baca/typo kecil)
   *   SIZE_DIFF     mirip tetapi ukuran berbeda (15G vs 30G)
   *   VARIANT_DIFF  mirip tetapi warna/shade/varian berbeda (20C vs 21N, RED vs PINK)
   *   DIFFERENT     nama tidak mirip
   */
  function compareNames(a, b) {
    const A = typeof a === 'object' && a && a.tokens ? a : analyzeName(a);
    const B = typeof b === 'object' && b && b.tokens ? b : analyzeName(b);
    if (!A.base || !B.base) return { kind: 'DIFFERENT', score: 0, detail: 'nama kosong' };
    if (A.base === B.base) return { kind: 'EXACT', score: 1, detail: 'nama sama persis' };

    const score = dice(A.full.replace(/ /g, ''), B.full.replace(/ /g, ''));
    const sizeSame = A.sizes.join('|') === B.sizes.join('|');
    const setA = new Set(A.tokens), setB = new Set(B.tokens);
    const onlyA = A.tokens.filter(function (t) { return !setB.has(t); });
    const onlyB = B.tokens.filter(function (t) { return !setA.has(t); });
    const shared = A.tokens.filter(function (t) { return setB.has(t); }).length;
    const jacc = shared / Math.max(1, new Set(A.tokens.concat(B.tokens)).size);

    // Token sama tetapi beda penulisan (spasi, tanda baca, satuan "15 GR" vs "15G").
    let tokensEquivalent = A.compact === B.compact;
    if (!tokensEquivalent && onlyA.length && onlyA.length === onlyB.length) {
      // typo kecil pada kata non-angka (COLORFIT vs COLOURFIT)
      tokensEquivalent = onlyA.every(function (t) {
        if (hasDigit(t) || t.length < 4) return false;
        return onlyB.some(function (u) { return !hasDigit(u) && u.length >= 4 && levenshtein(t, u, 1) <= 1; });
      });
    }

    if (tokensEquivalent && sizeSame) return { kind: 'SPELLING', score: Math.max(score, 0.95), detail: 'nama sama, penulisan berbeda' };
    if (tokensEquivalent && !sizeSame) {
      return { kind: 'SIZE_DIFF', score, detail: 'ukuran berbeda: ' + (A.sizes.join(',') || '-') + ' vs ' + (B.sizes.join(',') || '-') };
    }
    const similar = score >= 0.6 || jacc >= 0.5;
    if (!similar) return { kind: 'DIFFERENT', score, detail: 'nama tidak mirip' };
    if (!sizeSame && (A.sizes.length || B.sizes.length) && onlyA.length === 0 && onlyB.length === 0) {
      return { kind: 'SIZE_DIFF', score, detail: 'ukuran berbeda: ' + (A.sizes.join(',') || '-') + ' vs ' + (B.sizes.join(',') || '-') };
    }
    const parts = [];
    if (onlyA.length || onlyB.length) parts.push('varian berbeda: ' + (onlyA.join(' ') || '-') + ' vs ' + (onlyB.join(' ') || '-'));
    if (!sizeSame) parts.push('ukuran berbeda: ' + (A.sizes.join(',') || '-') + ' vs ' + (B.sizes.join(',') || '-'));
    return { kind: !sizeSame && !(onlyA.length || onlyB.length) ? 'SIZE_DIFF' : 'VARIANT_DIFF', score, detail: parts.join('; ') };
  }

  // ---------------------------------------------------------------- header
  /** Kunci header: huruf kecil, tanpa spasi/underscore/tanda baca. "KODE ITEM" => "kodeitem" */
  function headerKey(v) {
    return toRawString(v).replace(INVISIBLE_RE, ' ').toLowerCase().replace(/[^a-z0-9]/g, '');
  }

  /** Huruf kolom Excel dari indeks 0-based (0 => A). */
  function colLetter(idx) {
    let s = '';
    let n = idx + 1;
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  /** Indeks 0-based dari huruf kolom (A => 0). */
  function colIndex(letters) {
    let n = 0;
    for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
    return n - 1;
  }

  return {
    toRawString, expandScientific, cleanCode, isNumericCode, stripLeadingZeros,
    normalizeOdoo, normalizeSap, normalizeTemplateCode,
    parseNumber, analyzeName, compareNames, dice, levenshtein,
    headerKey, colLetter, colIndex,
  };
});
