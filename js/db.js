// IndexedDB layer. Every change runs inside ONE transaction, so a rule check and
// the write it protects can never be separated - even with two tabs open.
const NAME = 'column-set-tracker', VERSION = 1;
export const STORES = ['projects', 'buildings', 'floors', 'slabs', 'pours', 'columns', 'sets', 'allocs', 'history', 'meta'];
export const DATA_STORES = STORES.filter(s => s !== 'meta');
let dbp;
export const uid = () => crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2, 12);
const req = r => new Promise((ok, no) => { r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });

export function open() {
  return dbp ||= new Promise((ok, no) => {
    const r = indexedDB.open(NAME, VERSION);
    r.onupgradeneeded = () => {
      const db = r.result;
      for (const s of STORES) {
        const st = db.createObjectStore(s, { keyPath: 'id' });
        // Unique indexes: the database itself refuses a second column for the same set.
        if (s === 'columns') st.createIndex('activeSet', 'activeSetId', { unique: true });
        if (s === 'sets') st.createIndex('activeCol', 'columnId', { unique: true });
      }
    };
    r.onsuccess = () => { r.result.onversionchange = () => { r.result.close(); location.reload(); }; ok(r.result); };
    r.onerror = () => { dbp = null; no(r.error); };
    r.onblocked = () => no(new Error('Close other tabs of this app and try again.'));
  });
}

export async function loadAll() {
  const t = (await open()).transaction(STORES, 'readonly');
  const all = await Promise.all(STORES.map(s => req(t.objectStore(s).getAll())));
  return Object.fromEntries(STORES.map((s, i) => [s, all[i]]));
}

// fn receives {get,all,put,del,clear}; throwing anywhere rolls everything back.
export async function commit(fn) {
  const t = (await open()).transaction(STORES, 'readwrite');
  const done = new Promise((ok, no) => {
    t.oncomplete = () => ok();
    t.onabort = () => no(t.error || new Error('The change was not saved.'));
    t.onerror = () => {};
  });
  done.catch(() => {});
  const os = s => t.objectStore(s);
  let out;
  try {
    out = await fn({
      get: (s, id) => id == null ? Promise.resolve(undefined) : req(os(s).get(id)),
      all: s => req(os(s).getAll()),
      put: (s, v) => req(os(s).put(v)),
      del: (s, id) => req(os(s).delete(id)),
      clear: s => req(os(s).clear()),
    });
  } catch (e) {
    try { t.abort(); } catch {}
    if (e?.name === 'ConstraintError') throw new Error('Blocked: this shuttering set is already allocated to another column.');
    if (e?.name === 'QuotaExceededError') throw new Error('Device storage is full. Free some space and try again.');
    throw e;
  }
  await done;
  return out;
}
