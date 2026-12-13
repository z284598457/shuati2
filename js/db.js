// 简单的 IndexedDB 键值存储（容量远大于 localStorage，适合大题库）
const DB_NAME = 'shuatibao';
const STORE = 'kv';
let dbp = null;

function openDB() {
  if (!dbp) {
    dbp = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  return dbp;
}

async function run(mode, fn) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, mode);
    const req = fn(tx.objectStore(STORE));
    tx.oncomplete = () => resolve(req ? req.result : undefined);
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error);
  });
}

export const kv = {
  get: (k) => run('readonly', (s) => s.get(k)),
  set: (k, v) => run('readwrite', (s) => s.put(v, k)),
  del: (k) => run('readwrite', (s) => s.delete(k)),
  keys: () => run('readonly', (s) => s.getAllKeys()),
  clear: () => run('readwrite', (s) => s.clear()),
};
