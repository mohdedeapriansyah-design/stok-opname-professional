/*!
 * KOMPER AUTO — worker.js
 * Web Worker: membaca, mencocokkan, menganalisis dan mengekspor di luar thread UI
 * sehingga browser tidak membeku saat memproses puluhan ribu SKU.
 *
 * Pesan masuk : { id, type: 'init'|'register'|'inspect'|'forget'|'process'|'export', payload }
 * Pesan keluar: { id, type: 'progress'|'result'|'error', ... }
 */
/* global importScripts, KA */
'use strict';
importScripts('vendor/jszip.min.js', 'normalization.js', 'excel-engine.js', 'matching-engine.js', 'analysis-engine.js', 'export-engine.js');

const cache = {
  files: new Map(),   // hash -> { buf, name }
  parsed: new Map(),  // hash|kind|qty -> parsed
  last: null,         // hasil proses terakhir (untuk export)
};

function post(id, type, data, transfer) { self.postMessage(Object.assign({ id, type }, data), transfer || []); }

function loadSheetJS(urls) {
  for (const u of urls || []) {
    try { importScripts(u); if (self.XLSX) return { ok: true, version: self.XLSX.version, source: u }; } catch (e) { /* coba berikutnya */ }
  }
  return { ok: false };
}

async function getParsed(hash, kind, settings, ctx) {
  const key = hash + '|' + kind + '|' + (kind === 'so' ? settings.qtyColumn : '');
  if (cache.parsed.has(key)) return cache.parsed.get(key);
  const f = cache.files.get(hash);
  if (!f) throw new Error('File tidak ada di memori worker. Unggah ulang file.');
  const parsed = kind === 'template'
    ? await KA.Excel.parseTemplate(f.buf, f.name, settings, ctx)
    : await KA.Excel.parseSoFile(f.buf, f.name, { qtyColumn: settings.qtyColumn }, ctx);
  cache.parsed.set(key, parsed);
  return parsed;
}

self.onmessage = async function (e) {
  const { id, type, payload } = e.data || {};
  const ctx = { onProgress: function (msg, pct) { post(id, 'progress', { msg, pct }); }, isCancelled: function () { return false; } };
  try {
    if (type === 'init') {
      const sj = payload && payload.sheetjsUrls ? loadSheetJS(payload.sheetjsUrls) : { ok: false };
      post(id, 'result', { result: { ready: true, sheetjs: sj } });
    } else if (type === 'register') {
      // payload: { hash, name, buf } — simpan buffer file di memori worker
      cache.files.set(payload.hash, { buf: payload.buf, name: payload.name });
      post(id, 'result', { result: true });
    } else if (type === 'inspect') {
      // payload: { hash, kind, settings } — file harus sudah di-register
      const parsed = await getParsed(payload.hash, payload.kind, payload.settings, ctx);
      post(id, 'result', { result: KA.Analysis.summarizeParsed(parsed, payload.kind) });
    } else if (type === 'forget') {
      cache.files.delete(payload.hash);
      Array.from(cache.parsed.keys()).forEach(function (k) { if (k.startsWith(payload.hash + '|')) cache.parsed.delete(k); });
      post(id, 'result', { result: true });
    } else if (type === 'process') {
      // payload: { template:{hash}, so:[{hash}], settings }
      const s = payload.settings;
      ctx.onProgress('Membaca template…', 2);
      const template = await getParsed(payload.template.hash, 'template', s, ctx);
      const soFiles = [];
      for (let i = 0; i < payload.so.length; i++) {
        ctx.onProgress('Membaca file SO ' + (i + 1) + ' / ' + payload.so.length + '…', 4 + Math.round((i / payload.so.length) * 6));
        soFiles.push(await getParsed(payload.so[i].hash, 'so', s, ctx));
      }
      const match = await KA.Matching.runMatching(template, soFiles, s, {
        onProgress: function (msg, pct) { post(id, 'progress', { msg, pct: 10 + Math.round((pct || 0) * 0.85) }); },
        isCancelled: function () { return false; },
      });
      ctx.onProgress('Menyusun analisa masalah…', 97);
      const analysis = KA.Analysis.analyze(match, template, soFiles);
      cache.last = { templateHash: payload.template.hash, template, match, analysis, soFiles, settings: s };
      post(id, 'result', { result: KA.Analysis.packResult(template, match, analysis, soFiles) });
    } else if (type === 'export') {
      if (!cache.last) throw new Error('Belum ada hasil proses untuk diekspor.');
      const f = cache.files.get(cache.last.templateHash);
      const out = await KA.Export.exportWorkbook(f.buf, {
        template: cache.last.template, match: cache.last.match, analysis: cache.last.analysis,
        settings: Object.assign({}, cache.last.settings, payload.settings || {}),
        soNames: cache.last.soFiles.map(function (x) { return x.fileName; }),
        templateName: f.name, processedAt: payload.processedAt,
      }, function (msg) { post(id, 'progress', { msg, pct: null }); });
      post(id, 'result', { result: out }, [out.data.buffer]);
    } else {
      throw new Error('Perintah worker tidak dikenal: ' + type);
    }
  } catch (err) {
    post(id, 'error', { error: { message: err.message || String(err), code: err.code || 'ERROR' } });
  }
};
