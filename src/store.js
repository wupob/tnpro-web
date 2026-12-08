// Lưu ngân hàng câu hỏi trong IndexedDB của add-in (theo từng máy/trình duyệt)
const DB_NAME = 'tnpro-web';
const STORE = 'questions';
let dbp = null;

function open() {
  if (dbp) return dbp;
  dbp = new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE)) {
        const s = db.createObjectStore(STORE, { keyPath: 'id' });
        s.createIndex('topic', 'topic');
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
  return dbp;
}

function tx(mode, fn) {
  return open().then(
    (db) =>
      new Promise((resolve, reject) => {
        const t = db.transaction(STORE, mode);
        const s = t.objectStore(STORE);
        const out = fn(s);
        t.oncomplete = () => resolve(out && 'result' in out ? out.result : out);
        t.onerror = () => reject(t.error);
        t.onabort = () => reject(t.error);
      })
  );
}

export const store = {
  all: () => tx('readonly', (s) => s.getAll()),
  put: (q) => tx('readwrite', (s) => s.put(q)),
  putMany: async (qs) => {
    // chia lô để tránh giao dịch quá lớn
    for (let i = 0; i < qs.length; i += 300) await tx('readwrite', (s) => qs.slice(i, i + 300).forEach((q) => s.put(q)));
  },
  remove: (ids) => tx('readwrite', (s) => ids.forEach((id) => s.delete(id))),
  clear: () => tx('readwrite', (s) => s.clear()),
  async exportJson() {
    const questions = await store.all();
    return JSON.stringify({ format: 'tnpro-web-bank', version: 1, exportedAt: new Date().toISOString(), questions });
  },
  async importJson(text, { replaceIds = false } = {}) {
    const data = JSON.parse(text);
    const qs = Array.isArray(data) ? data : data.questions;
    if (!Array.isArray(qs)) throw new Error('File JSON không đúng định dạng ngân hàng câu hỏi');
    if (replaceIds) qs.forEach((q) => (q.id = crypto.randomUUID()));
    await store.putMany(qs);
    return qs.length;
  },
};

export const settings = {
  get(key, def) {
    try {
      const v = localStorage.getItem('tnpro.' + key);
      return v == null ? def : JSON.parse(v);
    } catch {
      return def;
    }
  },
  set(key, val) {
    localStorage.setItem('tnpro.' + key, JSON.stringify(val));
  },
};
