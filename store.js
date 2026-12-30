/* IndexedDB storage. Catalogs are keyed per warehouse: "catalog:<warehouseId>".
   Item + photo are written in ONE transaction across both stores. */
(function (root) {
  'use strict';
  const DB_NAME = 'warehouse-stocktake-v2', DB_VERSION = 1;
  let dbPromise = null;
  function open() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains('items')) db.createObjectStore('items', { keyPath: 'id' });
        if (!db.objectStoreNames.contains('photos')) db.createObjectStore('photos'); // key = item id, value = Blob
        if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv'); // catalogs, warehouses, meta
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    return dbPromise;
  }
  function tx(stores, mode, fn) {
    return open().then(db => new Promise((resolve, reject) => {
      const t = db.transaction(stores, mode);
      const result = fn(t);
      t.oncomplete = () => resolve(result && Object.prototype.hasOwnProperty.call(result, 'value') ? result.value : result);
      t.onerror = () => reject(t.error);
      t.onabort = () => reject(t.error || new Error('tx-aborted'));
    }));
  }
  function reqVal(request) { const box = {}; request.onsuccess = () => { box.value = request.result; }; return box; }

  async function getKV(key) {
    const box = await tx(['kv'], 'readonly', t => reqVal(t.objectStore('kv').get(key)));
    return box;
  }
  function setKV(key, value) { return tx(['kv'], 'readwrite', t => { t.objectStore('kv').put(value, key); }); }

  async function listItems(warehouseId) {
    const all = await tx(['items'], 'readonly', t => reqVal(t.objectStore('items').getAll()));
    return (all || []).filter(i => i.warehouseId === warehouseId).sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
  }
  async function listAllItems() {
    return (await tx(['items'], 'readonly', t => reqVal(t.objectStore('items').getAll()))) || [];
  }
  // Single transaction: item record + photo blob (or photo removal).
  function saveItemWithPhoto(item, photoBlobOrNull, photoTouched) {
    return tx(['items', 'photos'], 'readwrite', t => {
      t.objectStore('items').put(item);
      if (photoTouched) {
        if (photoBlobOrNull) t.objectStore('photos').put(photoBlobOrNull, item.id);
        else t.objectStore('photos').delete(item.id);
      }
    });
  }
  function deleteItem(id) {
    return tx(['items', 'photos'], 'readwrite', t => {
      t.objectStore('items').delete(id);
      t.objectStore('photos').delete(id);
    });
  }
  async function getPhoto(id) {
    return tx(['photos'], 'readonly', t => reqVal(t.objectStore('photos').get(id)));
  }
  async function getAllPhotos() { // -> Map id->Blob
    const db = await open();
    return new Promise((resolve, reject) => {
      const t = db.transaction(['photos'], 'readonly');
      const store = t.objectStore('photos');
      const keysReq = store.getAllKeys(), valsReq = store.getAll();
      t.oncomplete = () => { const m = new Map(); keysReq.result.forEach((k, i) => m.set(k, valsReq.result[i])); resolve(m); };
      t.onerror = () => reject(t.error);
    });
  }
  const catalogKey = warehouseId => 'catalog:' + warehouseId;
  async function loadCatalog(warehouseId) { return (await getKV(catalogKey(warehouseId))) || []; }
  function saveCatalog(warehouseId, entries) { return setKV(catalogKey(warehouseId), entries); }

  async function loadWarehouses() {
    let list = await getKV('warehouses');
    if (!Array.isArray(list) || !list.length) {
      list = [{ id: 'main', name: 'المستودع الرئيسي' }];
      await setKV('warehouses', list);
      // Safe one-time migration of a legacy single catalog, if present in localStorage.
      try {
        const legacy = localStorage.getItem('catalog');
        if (legacy && !(await getKV(catalogKey('main')))) {
          const parsed = JSON.parse(legacy);
          if (Array.isArray(parsed)) await saveCatalog('main', parsed);
        }
      } catch (e) { /* migration is best-effort */ }
    }
    return list;
  }
  function saveWarehouses(list) { return setKV('warehouses', list); }

  // Replace everything (restore). One transaction across all stores.
  function replaceAll({ items, photos, kv }) {
    return tx(['items', 'photos', 'kv'], 'readwrite', t => {
      const itemsStore = t.objectStore('items'), photosStore = t.objectStore('photos'), kvStore = t.objectStore('kv');
      itemsStore.clear(); photosStore.clear(); kvStore.clear();
      for (const item of items) itemsStore.put(item);
      for (const [id, blob] of photos) photosStore.put(blob, id);
      for (const [k, v] of Object.entries(kv)) kvStore.put(v, k);
    });
  }
  async function dumpKV() {
    const db = await open();
    return new Promise((resolve, reject) => {
      const t = db.transaction(['kv'], 'readonly');
      const store = t.objectStore('kv');
      const keysReq = store.getAllKeys(), valsReq = store.getAll();
      t.oncomplete = () => { const o = {}; keysReq.result.forEach((k, i) => { o[k] = valsReq.result[i]; }); resolve(o); };
      t.onerror = () => reject(t.error);
    });
  }
  root.WSStore = { getKV, setKV, listItems, listAllItems, saveItemWithPhoto, deleteItem, getPhoto,
    getAllPhotos, loadCatalog, saveCatalog, catalogKey, loadWarehouses, saveWarehouses, replaceAll, dumpKV };
})(typeof self !== 'undefined' ? self : this);
