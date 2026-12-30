/* Pure helpers — no DOM, no storage. Testable with node --test. */
(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.WSCore = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';
  const LIMITS = { fileBytes: 10 * 1024 * 1024, rows: 20000, qtyMax: 1000000000, nameMax: 200, codeMax: 64, notesMax: 500 };

  function arabicDigitsToLatin(s) {
    return String(s == null ? '' : s)
      .replace(/[٠-٩]/g, d => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
      .replace(/[۰-۹]/g, d => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)));
  }
  // Strip control chars, normalize digits, collapse whitespace.
  function clean(s, max) {
    let out = arabicDigitsToLatin(s).replace(/[\u0000-\u001F\u007F]/g, ' ').replace(/\s+/g, ' ').trim();
    if (max && out.length > max) out = out.slice(0, max);
    return out;
  }
  // Forgiving Arabic search folding: hamza forms, teh marbuta, alef maksura, diacritics, tatweel.
  function fold(s) {
    return clean(s).toLowerCase()
      .replace(/[\u064B-\u0652\u0640]/g, '')
      .replace(/[إأآا]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي')
      .replace(/ؤ/g, 'و').replace(/ئ/g, 'ي');
  }
  function matchesQuery(item, q) {
    const needle = fold(q);
    if (!needle) return true;
    return [item.code, item.name, item.location, item.unit].some(v => fold(v || '').includes(needle));
  }
  // "12345 - اسم المادة" or "12345 | name" or plain code.
  function parseCodeName(text) {
    const t = clean(text);
    const m = t.match(/^([A-Za-z0-9._\/]+)(\s*[-–—|:]\s*)(.+)$/);
    // Only split when the separator has surrounding space or the name looks like
    // text (Arabic / contains a space) — so codes like "ABC-9" stay intact.
    if (m && (/\s/.test(m[2]) || /[\u0600-\u06FF]/.test(m[3]) || /\s/.test(m[3])))
      return { code: clean(m[1], LIMITS.codeMax), name: clean(m[3], LIMITS.nameMax) };
    return { code: clean(t, LIMITS.codeMax), name: '' };
  }
  function stripLeadingZeros(code) {
    const c = clean(code);
    return /^\d+$/.test(c) ? (c.replace(/^0+(?=\d)/, '')) : c;
  }
  // Exact match first; only then fall back to leading-zero-insensitive match.
  function findInCatalog(catalog, code) {
    const c = clean(code);
    if (!c || !Array.isArray(catalog)) return null;
    const exact = catalog.find(e => clean(e.code) === c) || catalog.find(e => e.barcode && clean(e.barcode) === c);
    if (exact) return exact;
    const stripped = stripLeadingZeros(c);
    return catalog.find(e => stripLeadingZeros(e.code) === stripped) || null;
  }
  function findDuplicates(catalog) {
    const seen = new Map(), dups = [];
    for (const e of catalog || []) {
      const k = clean(e.code);
      if (!k) continue;
      if (seen.has(k)) dups.push(k); else seen.set(k, e);
    }
    return [...new Set(dups)];
  }
  const HEADER_ALIASES = {
    code: ['code', 'item code', 'sku', 'الكود', 'كود', 'كود المادة', 'رقم المادة', 'رمز المادة', 'رقم الصنف', 'كود الصنف', 'رمز الصنف', 'item no', 'item number'],
    barcode: ['barcode', 'ean', 'الباركود', 'باركود', 'رقم الباركود', 'باركود المادة', 'باركود الصنف'],
    name: ['name', 'item name', 'description', 'الاسم', 'اسم', 'اسم المادة', 'الوصف', 'بيان المادة', 'المادة', 'اسم الصنف', 'وصف الصنف', 'البيان', 'الصنف'],
    unit: ['unit', 'uom', 'الوحدة', 'وحده', 'وحدة'],
    bookQty: ['book qty', 'book quantity', 'system qty', 'balance', 'الكمية الدفترية', 'الرصيد', 'رصيد', 'الكمية بالنظام', 'الكمية'],
    location: ['location', 'shelf', 'bin', 'الموقع', 'الرف', 'مكان التخزين'],
  };
  // Map header row -> {code: idx, name: idx, ...}; falls back to first two columns.
  function matchColumns(headers) {
    const folded = (headers || []).map(h => fold(h));
    const out = {};
    for (const [field, aliases] of Object.entries(HEADER_ALIASES)) {
      const idx = folded.findIndex(h => aliases.some(a => fold(a) === h));
      if (idx >= 0) out[field] = idx;
    }
    if (out.code == null) out.code = out.barcode != null ? out.barcode : 0;
    if (out.name == null) out.name = folded.length > 1 ? 1 : 0;
    return out;
  }
  // Reports often have title lines above the table: the first row that names both a code and a name column.
  function findHeaderRow(rows) {
    const has = (row, field) => row.some(h => HEADER_ALIASES[field].some(a => fold(a) === fold(h)));
    return Math.max(0, (rows || []).slice(0, 25).findIndex(r => (has(r, 'code') || has(r, 'barcode')) && has(r, 'name')));
  }
  function rowsToCatalog(rows) {
    if (!rows || !rows.length) return { entries: [], duplicates: [], skipped: 0 };
    const cols = matchColumns(rows[0]);
    const entries = []; let skipped = 0;
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const code = clean(r[cols.code], LIMITS.codeMax);
      const name = clean(r[cols.name], LIMITS.nameMax);
      if (!code && !name) { skipped++; continue; }
      if (!code) { skipped++; continue; }
      entries.push({
        code, name,
        barcode: cols.barcode != null ? clean(r[cols.barcode], LIMITS.codeMax) : '',
        unit: cols.unit != null ? clean(r[cols.unit], 32) : '',
        location: cols.location != null ? clean(r[cols.location], 64) : '',
        bookQty: cols.bookQty != null ? parseQty(r[cols.bookQty]) : null,
      });
    }
    return { entries, duplicates: findDuplicates(entries), skipped };
  }
  // Minimal RFC4180-ish CSV parser: quotes, escaped quotes, comma/semicolon/tab delimiter sniffing.
  function parseCSV(text) {
    const src = String(text || '').replace(/^\uFEFF/, '');
    const firstLine = src.split(/\r?\n/, 1)[0] || '';
    const delim = [';', '\t', ','].sort((a, b) => firstLine.split(b).length - firstLine.split(a).length)[0];
    const rows = []; let row = [], field = '', inQ = false;
    for (let i = 0; i < src.length; i++) {
      const ch = src[i];
      if (inQ) {
        if (ch === '"') { if (src[i + 1] === '"') { field += '"'; i++; } else inQ = false; }
        else field += ch;
      } else if (ch === '"') inQ = true;
      else if (ch === delim) { row.push(field); field = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && src[i + 1] === '\n') i++;
        row.push(field); field = '';
        if (row.some(c => c.trim() !== '')) rows.push(row);
        row = [];
      } else field += ch;
    }
    row.push(field);
    if (row.some(c => c.trim() !== '')) rows.push(row);
    return rows;
  }
  function csvEscape(v) {
    const s = v == null ? '' : String(v);
    return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }
  function toCSV(rows) { return rows.map(r => r.map(csvEscape).join(',')).join('\r\n'); }
  function parseQty(v) {
    if (v == null || v === '') return null;
    const n = Number(arabicDigitsToLatin(String(v)).replace(/[,٬\s]/g, ''));
    return Number.isFinite(n) ? n : null;
  }
  function validateQty(v) {
    const n = parseQty(v);
    if (n == null) return { ok: false, error: 'qtyRequired' };
    if (n < 0 || n > LIMITS.qtyMax) return { ok: false, error: 'qtyRange' };
    return { ok: true, value: n };
  }
  function validateItem(raw) {
    const errors = [];
    const code = clean(raw.code, LIMITS.codeMax);
    const name = clean(raw.name, LIMITS.nameMax);
    if (!code) errors.push('codeRequired');
    if (String(raw.code || '').length > LIMITS.codeMax) errors.push('codeTooLong');
    if (String(raw.name || '').length > LIMITS.nameMax) errors.push('nameTooLong');
    const q = validateQty(raw.qty);
    if (!q.ok) errors.push(q.error);
    let bookQty = null;
    if (raw.bookQty !== '' && raw.bookQty != null) {
      const b = validateQty(raw.bookQty);
      if (!b.ok) errors.push('bookQtyRange'); else bookQty = b.value;
    }
    return {
      ok: errors.length === 0, errors,
      value: { code, name, qty: q.ok ? q.value : null, bookQty,
        unit: clean(raw.unit, 32), location: clean(raw.location, 64), notes: clean(raw.notes, LIMITS.notesMax) },
    };
  }
  function stockDiff(item) {
    if (!item || item.bookQty == null || item.qty == null) return null;
    return item.qty - item.bookQty;
  }
  // Unique, timestamped export name (local time) so a new export is never
  // confused with an older file of the same name in the phone's Downloads.
  function exportFilename(ext, date) {
    const d = date instanceof Date && !isNaN(date) ? date : new Date();
    const p = n => String(n).padStart(2, '0');
    return 'stocktake-' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate())
      + '-' + p(d.getHours()) + p(d.getMinutes()) + '.' + String(ext || 'xlsx').replace(/^\./, '');
  }
  return { LIMITS, clean, fold, matchesQuery, parseCodeName, stripLeadingZeros, findInCatalog,
    findDuplicates, matchColumns, findHeaderRow, rowsToCatalog, parseCSV, toCSV, parseQty, validateQty, validateItem, stockDiff,
    exportFilename };
});
