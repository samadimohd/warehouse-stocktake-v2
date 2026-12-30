/* Warehouse Stocktake v2 — vanilla JS. User data is only ever rendered via textContent. */
(function () {
  'use strict';
  const { LIMITS, clean, matchesQuery, parseCodeName, findInCatalog, findHeaderRow, rowsToCatalog, parseCSV, toCSV, validateItem, stockDiff, exportFilename } = window.WSCore;
  const store = window.WSStore;
  const $ = id => document.getElementById(id);
  const t = key => window.WSI18n.t(state.lang, key);

  const state = {
    lang: localStorage.getItem('ws-lang') || 'ar',
    warehouses: [], warehouseId: localStorage.getItem('ws-warehouse') || 'main',
    catalog: [], items: [], editingId: null,
    pendingPhoto: null, photoTouched: false, previewUrl: null, listUrls: [],
    stream: null, decoder: null, scanning: false, lastScan: { code: '', count: 0 },
    undo: null, undoTimer: null, saving: false,
  };
  const scanCanvas = document.createElement('canvas'); // single reused canvas

  /* ---------- i18n / tabs ---------- */
  function applyLang(lang) {
    state.lang = lang;
    localStorage.setItem('ws-lang', lang);
    document.documentElement.lang = lang;
    document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';
    document.title = t('appTitle');
    document.querySelectorAll('[data-i18n]').forEach(el => { el.textContent = t(el.dataset.i18n); });
    document.querySelectorAll('[data-i18n-ph]').forEach(el => { el.placeholder = t(el.dataset.i18nPh); });
    $('photoPreview').alt = t('photoAlt');
    if (typeof updateInstallUI === 'function') updateInstallUI();
    renderItems();
    updateStorageInfo();
  }
  function switchTab(name) {
    if (name !== 'scan') stopCamera(); // camera always stops when leaving scan tab, any viewport
    document.querySelectorAll('[role="tab"]').forEach(btn => {
      const active = btn.dataset.tab === name;
      btn.setAttribute('aria-selected', String(active));
      btn.tabIndex = active ? 0 : -1;
      $('tab-' + btn.dataset.tab).hidden = !active;
    });
  }
  document.querySelectorAll('[role="tab"]').forEach(btn => {
    btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    btn.addEventListener('keydown', e => {
      if (e.key !== 'ArrowRight' && e.key !== 'ArrowLeft') return;
      const tabs = [...document.querySelectorAll('[role="tab"]')];
      const next = tabs[(tabs.indexOf(btn) + (e.key === 'ArrowRight' ? 1 : tabs.length - 1)) % tabs.length];
      next.focus(); switchTab(next.dataset.tab);
    });
  });

  /* ---------- toast / undo ---------- */
  function toast(message, actionLabel, actionFn) {
    const box = $('toast');
    box.replaceChildren();
    const span = document.createElement('span'); span.textContent = message; box.appendChild(span);
    if (actionLabel) {
      const btn = document.createElement('button'); btn.type = 'button'; btn.textContent = actionLabel;
      btn.addEventListener('click', () => { hideToast(); actionFn && actionFn(); });
      box.appendChild(btn);
    }
    box.hidden = false;
    clearTimeout(state.undoTimer);
    state.undoTimer = setTimeout(hideToast, actionLabel ? 8000 : 4000);
  }
  function hideToast() { $('toast').hidden = true; state.undo = null; }

  /* ---------- warehouses / data ---------- */
  async function loadWarehouseData() {
    state.catalog = await store.loadCatalog(state.warehouseId);
    state.items = await store.listItems(state.warehouseId);
    $('catalogCount').textContent = String(state.catalog.length);
    renderItems();
    checkReminder();
  }
  function renderWarehouses() {
    const sel = $('warehouseSelect');
    sel.replaceChildren();
    for (const wh of state.warehouses) {
      const opt = document.createElement('option');
      opt.value = wh.id; opt.textContent = wh.name;
      sel.appendChild(opt);
    }
    sel.value = state.warehouseId;
  }
  $('warehouseSelect').addEventListener('change', async e => {
    state.warehouseId = e.target.value;
    localStorage.setItem('ws-warehouse', state.warehouseId);
    resetForm();
    await loadWarehouseData();
  });
  $('addWarehouseBtn').addEventListener('click', async () => {
    const name = clean($('newWarehouseName').value, 64);
    $('warehouseError').textContent = '';
    if (!name) return;
    if (state.warehouses.some(w => w.name === name)) { $('warehouseError').textContent = t('warehouseExists'); return; }
    const id = 'wh-' + Date.now().toString(36);
    state.warehouses.push({ id, name });
    await store.saveWarehouses(state.warehouses);
    state.warehouseId = id;
    localStorage.setItem('ws-warehouse', id);
    $('newWarehouseName').value = '';
    renderWarehouses();
    await loadWarehouseData();
  });

  /* ---------- items list ---------- */
  async function renderItems() {
    for (const u of state.listUrls) URL.revokeObjectURL(u);
    state.listUrls = [];
    const q = $('searchInput').value || '';
    const visible = state.items.filter(i => matchesQuery(i, q));
    $('itemsCount').textContent = String(visible.length);
    $('noItems').hidden = state.items.length > 0;
    const list = $('itemsList');
    list.replaceChildren();
    for (const item of visible.slice(0, 200)) {
      const li = document.createElement('li');
      if (item.hasPhoto) {
        const img = document.createElement('img');
        img.alt = t('photoAlt') + ': ' + (item.name || item.code);
        li.appendChild(img);
        store.getPhoto(item.id).then(blob => {
          if (blob && li.isConnected) { const u = URL.createObjectURL(blob); state.listUrls.push(u); img.src = u; }
        }).catch(() => {});
      }
      const meta = document.createElement('div'); meta.className = 'meta';
      const nameEl = document.createElement('div'); nameEl.className = 'name';
      nameEl.textContent = item.name || item.code;
      const sub = document.createElement('div'); sub.className = 'sub';
      const diff = stockDiff(item);
      sub.textContent = [item.code, item.qty + (item.unit ? ' ' + item.unit : ''),
        item.bookQty != null ? t('bookQty').replace(/\s*\(.*\)/, '') + ': ' + item.bookQty : '',
        item.location, item.hasPhoto ? t('hasPhoto') : t('noPhoto')].filter(Boolean).join(' • ');
      meta.append(nameEl, sub);
      if (diff != null && diff !== 0) {
        const d = document.createElement('div');
        d.className = diff < 0 ? 'diff-neg' : 'diff-pos';
        d.textContent = t('diff') + ': ' + (diff > 0 ? '+' : '') + diff;
        meta.appendChild(d);
      }
      if (item.notes) { const n = document.createElement('div'); n.className = 'sub'; n.textContent = item.notes; meta.appendChild(n); }
      const actions = document.createElement('div'); actions.className = 'item-actions';
      const editBtn = document.createElement('button'); editBtn.type = 'button'; editBtn.textContent = t('edit');
      editBtn.addEventListener('click', () => startEdit(item));
      const delBtn = document.createElement('button'); delBtn.type = 'button'; delBtn.textContent = t('delete');
      delBtn.addEventListener('click', () => deleteWithUndo(item));
      actions.append(editBtn, delBtn);
      li.append(meta, actions);
      list.appendChild(li);
    }
  }
  $('searchInput').addEventListener('input', renderItems);

  async function deleteWithUndo(item) {
    const photo = item.hasPhoto ? await store.getPhoto(item.id).catch(() => null) : null;
    await store.deleteItem(item.id);
    state.items = state.items.filter(i => i.id !== item.id);
    renderItems(); checkReminder();
    state.undo = { item, photo };
    toast(t('deleted') + ': ' + (item.name || item.code), t('undo'), async () => {
      await store.saveItemWithPhoto(item, photo, true);
      state.items = await store.listItems(state.warehouseId);
      renderItems();
    });
  }

  /* ---------- form (nothing persists until Save) ---------- */
  function setPreview(blob) {
    if (state.previewUrl) { URL.revokeObjectURL(state.previewUrl); state.previewUrl = null; }
    const img = $('photoPreview');
    if (blob) { state.previewUrl = URL.createObjectURL(blob); img.src = state.previewUrl; img.hidden = false; }
    else { img.removeAttribute('src'); img.hidden = true; }
  }
  function resetForm() {
    state.editingId = null; state.pendingPhoto = null; state.photoTouched = false;
    $('itemForm').reset();
    $('formError').textContent = '';
    $('formTitle').textContent = t('tabScan');
    setPreview(null);
  }
  async function startEdit(item) {
    resetForm();
    state.editingId = item.id;
    $('formTitle').textContent = t('editing');
    $('fCode').value = item.code; $('fName').value = item.name || '';
    $('fQty').value = item.qty; $('fBookQty').value = item.bookQty != null ? item.bookQty : '';
    $('fUnit').value = item.unit || ''; $('fLocation').value = item.location || '';
    $('fNotes').value = item.notes || '';
    if (item.hasPhoto) setPreview(await store.getPhoto(item.id).catch(() => null));
    switchTab('scan');
  }
  $('cancelBtn').addEventListener('click', () => { resetForm(); $('scanStatus').textContent = ''; });

  $('itemForm').addEventListener('submit', async e => {
    e.preventDefault();
    if (state.saving) return;
    const result = validateItem({
      code: $('fCode').value, name: $('fName').value, qty: $('fQty').value,
      bookQty: $('fBookQty').value, unit: $('fUnit').value, location: $('fLocation').value, notes: $('fNotes').value,
    });
    if (!result.ok) { $('formError').textContent = result.errors.map(k => t(k)).join(' • '); return; }
    state.saving = true; $('saveBtn').disabled = true;
    try {
      const existing = state.editingId ? state.items.find(i => i.id === state.editingId) : null;
      const item = Object.assign({}, result.value, {
        id: state.editingId || 'item-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8),
        warehouseId: state.warehouseId,
        hasPhoto: state.photoTouched ? !!state.pendingPhoto : !!(existing && existing.hasPhoto),
        createdAt: existing ? existing.createdAt : Date.now(),
        updatedAt: Date.now(),
      });
      await store.saveItemWithPhoto(item, state.pendingPhoto, state.photoTouched);
      state.items = await store.listItems(state.warehouseId);
      renderItems(); checkReminder(); updateStorageInfo();
      toast(t('saved') + ': ' + (item.name || item.code));
      resetForm();
    } finally { state.saving = false; $('saveBtn').disabled = false; }
  });

  // Photo: downscale to max 900px before keeping it in memory (still unsaved until Save).
  $('fPhoto').addEventListener('change', async e => {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    try {
      const bitmap = await createImageBitmap(file);
      const scale = Math.min(1, 900 / Math.max(bitmap.width, bitmap.height));
      scanCanvas.width = Math.round(bitmap.width * scale);
      scanCanvas.height = Math.round(bitmap.height * scale);
      scanCanvas.getContext('2d').drawImage(bitmap, 0, 0, scanCanvas.width, scanCanvas.height);
      bitmap.close && bitmap.close();
      const blob = await new Promise(res => scanCanvas.toBlob(res, 'image/jpeg', 0.82));
      state.pendingPhoto = blob || file;
    } catch (err) { state.pendingPhoto = file; }
    state.photoTouched = true;
    setPreview(state.pendingPhoto);
  });

  /* ---------- catalog lookup ---------- */
  function lookup(codeRaw) {
    const { code, name } = parseCodeName(codeRaw);
    if (!code) return;
    $('fCode').value = code;
    const hit = findInCatalog(state.catalog, code);
    if (hit) {
      $('fCode').value = hit.code; // the scan may have been the material's barcode
      if (hit.name) $('fName').value = hit.name;
      if (hit.unit) $('fUnit').value = hit.unit;
      if (hit.location) $('fLocation').value = hit.location;
      if (hit.bookQty != null) $('fBookQty').value = hit.bookQty;
      $('scanStatus').textContent = t('foundInCatalog') + ': ' + (hit.name || hit.code);
    } else {
      if (name) $('fName').value = name;
      $('scanStatus').textContent = t('notInCatalog');
    }
    $('fQty').focus();
  }
  $('lookupBtn').addEventListener('click', () => lookup($('manualCode').value));
  $('manualCode').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); lookup(e.target.value); } });

  /* ---------- libraries, loaded on first use ---------- */
  const libs = {};
  function lib(name) {
    return libs[name] || (libs[name] = new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'vendor/' + name + '.min.js';
      s.onload = resolve;
      s.onerror = () => { delete libs[name]; s.remove(); reject(new Error('lib ' + name)); };
      document.head.appendChild(s);
    }));
  }

  /* ---------- barcode reading: built-in reader where it exists, else ZXing (iPhone) ---------- */
  async function getDecoder() {
    if (state.decoder) return state.decoder;
    let native = null;
    try {
      const formats = 'BarcodeDetector' in window ? await window.BarcodeDetector.getSupportedFormats() : [];
      if (formats.includes('code_128') && formats.includes('qr_code')) native = new window.BarcodeDetector({ formats: formats.filter(f => f !== 'unknown') });
    } catch (err) { /* use ZXing */ }
    let reader = null;
    if (!native) {
      await lib('zxing');
      const F = window.ZXing.BarcodeFormat, H = window.ZXing.DecodeHintType;
      reader = new window.ZXing.MultiFormatReader();
      reader.setHints(new Map([[H.TRY_HARDER, true], [H.POSSIBLE_FORMATS, [F.QR_CODE, F.CODE_128, F.CODE_39, F.CODE_93,
        F.EAN_13, F.EAN_8, F.UPC_A, F.UPC_E, F.ITF, F.CODABAR, F.DATA_MATRIX]]]));
    }
    const canvas = document.createElement('canvas');
    return state.decoder = async (source, w, h, max) => {
      const k = Math.min(1, max / Math.max(w, h));
      canvas.width = Math.max(1, Math.round(w * k)); canvas.height = Math.max(1, Math.round(h * k));
      canvas.getContext('2d', { willReadFrequently: true }).drawImage(source, 0, 0, canvas.width, canvas.height);
      if (native) { const found = await native.detect(canvas); return found.length ? found[0].rawValue : ''; }
      const Z = window.ZXing;
      try { return reader.decodeWithState(new Z.BinaryBitmap(new Z.HybridBinarizer(new Z.HTMLCanvasElementLuminanceSource(canvas)))).getText(); }
      catch (err) { return ''; } finally { reader.reset(); }
    };
  }
  async function startCamera() {
    const decode = await getDecoder().catch(() => null);
    if (!decode || !navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      $('scanStatus').textContent = t('cameraUnsupported'); return;
    }
    try {
      state.stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1080 } }, audio: false });
    } catch (err) { $('scanStatus').textContent = t('cameraDenied'); return; }
    const video = $('camera');
    video.srcObject = state.stream;
    video.hidden = false;
    await video.play().catch(() => {});
    $('startCameraBtn').hidden = true; $('stopCameraBtn').hidden = false;
    state.scanning = true; state.lastScan = { code: '', count: 0 };
    scanLoop(decode, video);
  }
  async function scanLoop(decode, video) {
    while (state.scanning && state.stream) {
      try {
        const value = video.videoWidth ? await decode(video, video.videoWidth, video.videoHeight, 1100) : '';
        if (value && state.scanning) {
          // Require two consecutive identical reads before accepting.
          if (value === state.lastScan.code) state.lastScan.count++;
          else state.lastScan = { code: value, count: 1 };
          if (state.lastScan.count >= 2) {
            $('scanStatus').textContent = t('scanned') + ': ' + value;
            if (navigator.vibrate) navigator.vibrate(80);
            lookup(value);
            state.lastScan = { code: '', count: 0 };
            await new Promise(r => setTimeout(r, 1200)); // avoid immediate re-scan of same item
          }
        }
      } catch (err) { /* transient detect errors are ignored */ }
      await new Promise(r => setTimeout(r, 160));
    }
  }
  function stopCamera() {
    state.scanning = false;
    if (state.stream) { state.stream.getTracks().forEach(tr => tr.stop()); state.stream = null; }
    const video = $('camera');
    video.srcObject = null; video.hidden = true;
    $('startCameraBtn').hidden = false; $('stopCameraBtn').hidden = true;
  }
  $('startCameraBtn').addEventListener('click', startCamera);
  $('stopCameraBtn').addEventListener('click', stopCamera);
  document.addEventListener('visibilitychange', () => { if (document.hidden) stopCamera(); });

  $('barcodeImageInput').addEventListener('change', async e => {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    const decode = await getDecoder().catch(() => null);
    if (!decode) { $('scanStatus').textContent = t('cameraUnsupported'); return; }
    try {
      const bitmap = await createImageBitmap(file);
      let value = '';
      for (const max of [1200, 2000, 700]) value = value || await decode(bitmap, bitmap.width, bitmap.height, max);
      bitmap.close && bitmap.close();
      if (value) lookup(value);
      else $('scanStatus').textContent = t('noCodeInImage');
    } catch (err) { $('scanStatus').textContent = t('invalidFile'); }
  });

  /* ---------- catalog import (size + row limits, duplicate warning) ---------- */
  // The sheet with the most rows, as text; keeps leading zeros that Excel only shows by format.
  async function readWorkbook(buffer) {
    await lib('xlsx');
    const X = window.XLSX, wb = X.read(buffer, { cellNF: true, cellText: true });
    let best = [];
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name];
      if (!sheet['!ref']) continue;
      const g = X.utils.decode_range(sheet['!ref']), rows = [];
      for (let r = g.s.r; r <= g.e.r; r++) {
        const row = [];
        for (let c = g.s.c; c <= Math.min(g.e.c, 80); c++) {
          const cell = sheet[X.utils.encode_cell({ r, c })];
          row.push(!cell || cell.v == null ? '' : typeof cell.v === 'number' && /^0\d+$/.test(cell.w || '') ? cell.w : String(cell.v));
        }
        if (row.some(v => v.trim() !== '')) rows.push(row);
      }
      if (rows.length > best.length) best = rows;
    }
    return best;
  }
  $('catalogFile').addEventListener('change', async e => {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    const status = $('importStatus');
    if (file.size > LIMITS.fileBytes) { status.textContent = t('fileTooBig'); return; }
    try {
      let rows;
      if (/\.xlsx?$/i.test(file.name)) rows = await readWorkbook(await file.arrayBuffer());
      else rows = parseCSV(await file.text());
      if (rows.length > LIMITS.rows) { status.textContent = t('tooManyRows') + ' (' + rows.length + ' > ' + LIMITS.rows + ')'; return; }
      const { entries, duplicates, skipped } = rowsToCatalog(rows.slice(findHeaderRow(rows)));
      await store.saveCatalog(state.warehouseId, entries);
      state.catalog = entries;
      $('catalogCount').textContent = String(entries.length);
      let msg = t('importDone') + ': ' + entries.length;
      if (skipped) msg += ' • ' + skipped + ' ' + t('skippedRows');
      if (duplicates.length) msg += ' • ⚠ ' + t('duplicatesWarn') + ' (' + duplicates.length + '): ' + duplicates.slice(0, 10).join(', ');
      status.textContent = msg;
    } catch (err) { status.textContent = t('invalidFile'); }
  });

  /* ---------- export ---------- */
  function exportRows(items) {
    const whName = (state.warehouses.find(w => w.id === state.warehouseId) || {}).name || '';
    const header = ['المستودع', 'الكود', 'اسم المادة', 'العدد المعدود', 'الكمية الدفترية', 'فرق الجرد', 'الوحدة', 'الموقع/الرف', 'ملاحظات', 'يوجد صورة'];
    const rows = items.map(i => [whName, i.code, i.name || '', i.qty,
        i.bookQty != null ? i.bookQty : '', stockDiff(i) != null ? stockDiff(i) : '',
        i.unit || '', i.location || '', i.notes || '', i.hasPhoto ? 'نعم' : 'لا']);
    return [header, ...rows];
  }
  // Excel: one row per item with its photo beside the quantity.
  async function buildWorkbook(items, progress) {
    await lib('exceljs');
    const whName = (state.warehouses.find(w => w.id === state.warehouseId) || {}).name || '';
    const wb = new window.ExcelJS.Workbook();
    const ws = wb.addWorksheet('الجرد', { views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }],
      pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:1' } });
    ws.columns = [['م / No.', 7], ['الكود / Code', 18], ['اسم المادة / Material', 40], ['العدد المعدود / Qty', 14],
      ['صورة المادة / Photo', 21], ['الكمية الدفترية / Book qty', 14], ['فرق الجرد / Difference', 13], ['الوحدة / Unit', 11],
      ['الموقع / Location', 16], ['ملاحظات / Notes', 26], ['المستودع / Warehouse', 20], ['التاريخ / Date', 18]].map(([header, width]) => ({ header, width }));
    const middle = { vertical: 'middle', horizontal: 'center', wrapText: true }, line = { style: 'thin', color: { argb: 'FFB9C2D4' } };
    let embedded = 0, lost = 0;
    for (const [n, i] of items.entries()) {
      const d = new Date(i.updatedAt), diff = stockDiff(i);
      const row = ws.addRow([n + 1, i.code, i.name || '', i.qty, '', i.bookQty, diff, i.unit || '', i.location || '', i.notes || '', whName,
        new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes()))]);
      row.height = i.hasPhoto ? 96 : 24;
      row.getCell(2).numFmt = '@'; row.getCell(12).numFmt = 'yyyy-mm-dd hh:mm';
      if (i.hasPhoto) try {
        const bitmap = await createImageBitmap(await store.getPhoto(i.id));
        const k = Math.min(1, 480 / Math.max(bitmap.width, bitmap.height));
        const c = document.createElement('canvas');
        c.width = Math.round(bitmap.width * k); c.height = Math.round(bitmap.height * k);
        const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
        x.drawImage(bitmap, 0, 0, c.width, c.height); bitmap.close && bitmap.close();
        const jpeg = await new Promise((ok, no) => c.toBlob(b => b ? ok(b) : no(new Error('jpeg')), 'image/jpeg', .8));
        const fit = Math.min(140 / c.width, 118 / c.height);
        ws.addImage(wb.addImage({ buffer: await jpeg.arrayBuffer(), extension: 'jpeg' }),
          { tl: { col: 4.04, row: n + 1.04 }, ext: { width: c.width * fit, height: c.height * fit }, editAs: 'oneCell' });
        embedded++;
      } catch (err) { console.error(err); lost++; row.getCell(5).value = t('photoLost'); }
      progress(n + 1);
    }
    ws.eachRow((r, n) => r.eachCell({ includeEmpty: true }, c => {
      c.alignment = middle; c.border = { top: line, bottom: line, left: line, right: line };
      if (n === 1) { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF14532D' } }; }
    }));
    ws.getRow(1).height = 34; ws.autoFilter = 'A1:L1';
    return { embedded, lost, bytes: await wb.xlsx.writeBuffer() };
  }
  // An item that was typed but not saved would be missing from the file.
  function unsavedOk() { return !$('fCode').value.trim() || !!state.editingId || window.confirm(t('unsavedItem')); }
  function download(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }
  async function markExported() { await store.setKV('lastExportAt', Date.now()); checkReminder(); }
  // Always export what is actually saved in the store right now, never a stale in-memory list.
  async function freshItemsForExport() {
    state.items = await store.listItems(state.warehouseId);
    renderItems();
    return state.items;
  }
  $('exportCsvBtn').addEventListener('click', async () => {
    if (!unsavedOk()) { switchTab('scan'); return; }
    const items = await freshItemsForExport();
    if (!items.length) { toast(t('emptyExport')); return; }
    download(new Blob(['\uFEFF' + toCSV(exportRows(items))], { type: 'text/csv;charset=utf-8' }), exportFilename('csv'));
    toast(t('exportedCount').replace('{n}', String(items.length)));
    await markExported();
  });
  $('exportXlsxBtn').addEventListener('click', async () => {
    if (!unsavedOk()) { switchTab('scan'); return; }
    const btn = $('exportXlsxBtn');
    btn.disabled = true;
    try {
      const items = await freshItemsForExport();
      if (!items.length) { toast(t('emptyExport')); return; }
      const { bytes, embedded, lost } = await buildWorkbook(items, n => { btn.textContent = n + ' / ' + items.length; });
      download(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), exportFilename('xlsx'));
      let msg = t('exportedCount').replace('{n}', String(items.length));
      if (embedded) msg += ' • ' + t('photosEmbedded').replace('{n}', String(embedded));
      if (lost) msg += ' • ' + t('photosSkipped').replace('{n}', String(lost));
      toast(msg);
      await markExported();
    } catch (err) { console.error(err); toast(t('exportFailed')); }
    finally { btn.disabled = false; btn.textContent = t('exportXlsx'); }
  });

  /* ---------- backup / restore (items + photos + catalogs) ---------- */
  function blobToBase64(blob) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(String(r.result).split(',')[1] || '');
      r.onerror = () => reject(r.error);
      r.readAsDataURL(blob);
    });
  }
  function base64ToBlob(b64, type) {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return new Blob([bytes], { type: type || 'image/jpeg' });
  }
  $('exportBackupBtn').addEventListener('click', async () => {
    const [items, photos, kv] = await Promise.all([store.listAllItems(), store.getAllPhotos(), store.dumpKV()]);
    const photoData = {};
    for (const [id, blob] of photos) photoData[id] = { type: blob.type, base64: await blobToBase64(blob) };
    const payload = { app: 'warehouse-stocktake-v2', version: 1, exportedAt: new Date().toISOString(), items, photos: photoData, kv };
    download(new Blob([JSON.stringify(payload)], { type: 'application/json' }), 'stocktake-backup.json');
    await markExported();
  });
  $('backupFile').addEventListener('change', async e => {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    const status = $('backupStatus');
    try {
      const data = JSON.parse(await file.text());
      if (!data || data.app !== 'warehouse-stocktake-v2' || !Array.isArray(data.items) || typeof data.kv !== 'object') {
        status.textContent = t('invalidBackup'); return;
      }
      if (!window.confirm(t('confirmRestore'))) return;
      const photos = new Map();
      for (const [id, p] of Object.entries(data.photos || {})) photos.set(id, base64ToBlob(p.base64, p.type));
      await store.replaceAll({ items: data.items, photos, kv: data.kv });
      state.warehouses = await store.loadWarehouses();
      if (!state.warehouses.some(w => w.id === state.warehouseId)) state.warehouseId = state.warehouses[0].id;
      renderWarehouses();
      await loadWarehouseData();
      status.textContent = t('restoreDone');
    } catch (err) { status.textContent = t('invalidBackup'); }
  });

  /* ---------- storage info / reminder ---------- */
  async function updateStorageInfo() {
    const info = $('storageInfo'), persist = $('persistInfo');
    if (navigator.storage && navigator.storage.estimate) {
      try {
        const est = await navigator.storage.estimate();
        const mb = n => (n / 1048576).toFixed(1) + ' MB';
        info.textContent = t('storageUsed') + ': ' + mb(est.usage || 0) + ' • ' + t('storageQuota') + ': ' + mb(est.quota || 0);
      } catch (err) { info.textContent = ''; }
    }
    if (navigator.storage && navigator.storage.persist) {
      try {
        const granted = (await navigator.storage.persisted()) || (await navigator.storage.persist());
        persist.textContent = granted ? t('persistYes') : t('persistNo');
      } catch (err) { persist.textContent = t('persistNo'); }
    }
  }
  async function checkReminder() {
    const last = await store.getKV('lastExportAt').catch(() => null);
    const stale = !last || (Date.now() - last > 24 * 3600 * 1000);
    const show = state.items.length >= 10 && stale;
    const banner = $('reminder');
    banner.hidden = !show;
    if (show) banner.textContent = '⚠ ' + t('exportReminder');
  }

  /* ---------- install shortcut + share link ---------- */
  let deferredInstallPrompt = null;
  function isInstalled() {
    return (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches)
      || window.navigator.standalone === true;
  }
  function updateInstallUI() {
    const installed = isInstalled();
    $('installBtn').hidden = installed || !deferredInstallPrompt;
    $('installHelpAndroid').hidden = installed;
    $('installHelpIos').hidden = installed;
    $('installedMsg').hidden = !installed;
  }
  window.addEventListener('beforeinstallprompt', e => {
    e.preventDefault();
    deferredInstallPrompt = e;
    updateInstallUI();
  });
  window.addEventListener('appinstalled', () => { deferredInstallPrompt = null; updateInstallUI(); });
  $('installBtn').addEventListener('click', async () => {
    if (!deferredInstallPrompt) { updateInstallUI(); return; }
    const promptEvent = deferredInstallPrompt;
    deferredInstallPrompt = null;
    promptEvent.prompt();
    try { await promptEvent.userChoice; } catch (err) { /* dismissed */ }
    updateInstallUI();
  });
  $('shareBtn').addEventListener('click', async () => {
    const url = window.location.href;
    const status = $('shareStatus');
    if (navigator.share) {
      try {
        await navigator.share({ title: t('appTitle'), text: t('shareText'), url });
        status.textContent = '';
        return;
      } catch (err) {
        if (err && err.name === 'AbortError') return; // keeper cancelled the share sheet
      }
    }
    try {
      await navigator.clipboard.writeText(url);
      status.textContent = t('linkCopied');
    } catch (err) {
      status.textContent = t('shareFailed') + ' ' + url;
    }
  });

  $('langArBtn').addEventListener('click', () => applyLang('ar'));
  $('langEnBtn').addEventListener('click', () => applyLang('en'));

  /* ---------- init ---------- */
  (async function init() {
    state.warehouses = await store.loadWarehouses();
    if (!state.warehouses.some(w => w.id === state.warehouseId)) state.warehouseId = state.warehouses[0].id;
    renderWarehouses();
    applyLang(state.lang);
    updateInstallUI();
    await loadWarehouseData();
    updateStorageInfo();
    if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
  })();
})();
