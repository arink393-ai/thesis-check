/* 選擇性本機保存（IndexedDB）。只在使用者勾選「保存工作進度」時使用；清除時整個資料庫刪除。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const DB = 'thesis-check';
  const STORE = 'session';
  const FLAG = 'thesis-check:persist';

  function open() {
    return new Promise((resolve, reject) => {
      if (!root.indexedDB) { reject(new Error('此瀏覽器不支援 IndexedDB')); return; }
      const req = root.indexedDB.open(DB, 1);
      req.onupgradeneeded = () => { req.result.createObjectStore(STORE); };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function save(data) {
    const db = await open();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).put(data, 'current');
      tx.oncomplete = resolve;
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  }

  async function load() {
    const db = await open();
    const v = await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, 'readonly');
      const req = tx.objectStore(STORE).get('current');
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return v;
  }

  function wipe() {
    return new Promise(resolve => {
      try {
        if (!root.indexedDB) { resolve(); return; }
        const req = root.indexedDB.deleteDatabase(DB);
        req.onsuccess = req.onerror = req.onblocked = () => resolve();
      } catch (e) { resolve(); }
    });
  }

  function flag(v) {
    try {
      if (v === undefined) return root.localStorage.getItem(FLAG) === '1';
      if (v) root.localStorage.setItem(FLAG, '1'); else root.localStorage.removeItem(FLAG);
    } catch (e) { /* 私密瀏覽或停用儲存空間時略過 */ }
    return !!v;
  }

  function clearLocal() {
    try {
      const keys = [];
      for (let i = 0; i < root.localStorage.length; i++) { const k = root.localStorage.key(i); if (k && k.indexOf('thesis-check:') === 0) keys.push(k); }
      keys.forEach(k => root.localStorage.removeItem(k));
    } catch (e) { /* 略過 */ }
  }

  TCC.store = { save, load, wipe, flag, clearLocal };
})(typeof self !== 'undefined' ? self : globalThis);
