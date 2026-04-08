/**
 * db.js — SimplifyData IndexedDB Layer
 * Stores full dataset history + metadata per upload session.
 */

 const DB_NAME    = 'SimplifyDataDB';
 const DB_VERSION = 1;
 const STORE_NAME = 'datasets';
 
 let _db = null;
 
 /** Open (or upgrade) the database. Returns a Promise<IDBDatabase>. */
 function openDB() {
     if (_db) return Promise.resolve(_db);
 
     return new Promise((resolve, reject) => {
         const req = indexedDB.open(DB_NAME, DB_VERSION);
 
         req.onupgradeneeded = (e) => {
             const db = e.target.result;
             if (!db.objectStoreNames.contains(STORE_NAME)) {
                 const store = db.createObjectStore(STORE_NAME, {
                     keyPath: 'id',
                     autoIncrement: true
                 });
                 store.createIndex('uploadedAt', 'uploadedAt', { unique: false });
                 store.createIndex('fileName',   'fileName',   { unique: false });
             }
         };
 
         req.onsuccess = (e) => {
             _db = e.target.result;
             resolve(_db);
         };
 
         req.onerror = (e) => {
             console.error('[DB] open error:', e.target.error);
             reject(e.target.error);
         };
     });
 }
 
 /**
  * Save a dataset entry to the DB.
  * @param {Object} entry – { fileName, rows, columns, rowCount, colCount, headers, dataset, delimiter }
  * @returns Promise<number> – the new record id
  */
 async function dbSaveDataset(entry) {
     const db = await openDB();
     return new Promise((resolve, reject) => {
         const tx    = db.transaction(STORE_NAME, 'readwrite');
         const store = tx.objectStore(STORE_NAME);
         const record = {
             ...entry,
             uploadedAt: new Date().toISOString(),
         };
         const req = store.add(record);
         req.onsuccess = () => resolve(req.result);
         req.onerror   = () => reject(req.error);
     });
 }
 
 /**
  * Get all stored dataset metadata (without the full dataset payload).
  * @returns Promise<Array>
  */
 async function dbListDatasets() {
     const db = await openDB();
     return new Promise((resolve, reject) => {
         const tx    = db.transaction(STORE_NAME, 'readonly');
         const store = tx.objectStore(STORE_NAME);
         const req   = store.getAll();
         req.onsuccess = () => {
             // Return records sorted by newest first, strip heavy dataset for listing
             const records = req.result
                 .map(r => ({
                     id:         r.id,
                     fileName:   r.fileName,
                     rowCount:   r.rowCount,
                     colCount:   r.colCount,
                     headers:    r.headers,
                     delimiter:  r.delimiter,
                     uploadedAt: r.uploadedAt,
                 }))
                 .sort((a, b) => new Date(b.uploadedAt) - new Date(a.uploadedAt));
             resolve(records);
         };
         req.onerror = () => reject(req.error);
     });
 }
 
 /**
  * Load a full dataset by id (including the raw rows).
  * @param {number} id
  * @returns Promise<Object>
  */
 async function dbGetDataset(id) {
     const db = await openDB();
     return new Promise((resolve, reject) => {
         const tx    = db.transaction(STORE_NAME, 'readonly');
         const store = tx.objectStore(STORE_NAME);
         const req   = store.get(id);
         req.onsuccess = () => resolve(req.result || null);
         req.onerror   = () => reject(req.error);
     });
 }
 
 /**
  * Delete a dataset by id.
  * @param {number} id
  * @returns Promise<void>
  */
 async function dbDeleteDataset(id) {
     const db = await openDB();
     return new Promise((resolve, reject) => {
         const tx    = db.transaction(STORE_NAME, 'readwrite');
         const store = tx.objectStore(STORE_NAME);
         const req   = store.delete(id);
         req.onsuccess = () => resolve();
         req.onerror   = () => reject(req.error);
     });
 }
 
 /**
  * Clear ALL stored datasets.
  * @returns Promise<void>
  */
 async function dbClearAll() {
     const db = await openDB();
     return new Promise((resolve, reject) => {
         const tx    = db.transaction(STORE_NAME, 'readwrite');
         const store = tx.objectStore(STORE_NAME);
         const req   = store.clear();
         req.onsuccess = () => resolve();
         req.onerror   = () => reject(req.error);
     });
 }
 
 /** Total count of stored datasets. */
 async function dbCount() {
     const db = await openDB();
     return new Promise((resolve, reject) => {
         const tx    = db.transaction(STORE_NAME, 'readonly');
         const store = tx.objectStore(STORE_NAME);
         const req   = store.count();
         req.onsuccess = () => resolve(req.result);
         req.onerror   = () => reject(req.error);
     });
 }