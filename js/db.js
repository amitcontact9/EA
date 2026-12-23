// Local storage on the device (IndexedDB). The app works fully from here when offline.
// Stores: records, files (documents), meta (sync cursor etc.), secrets (never exported or synced).
const NAME = 'chief-of-staff';
const VERSION = 1;

function req(r) { return new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); }

export async function openDb(idb = globalThis.indexedDB) {
  const open = idb.open(NAME, VERSION);
  open.onupgradeneeded = () => {
    const db = open.result;
    if (!db.objectStoreNames.contains('records')) {
      const s = db.createObjectStore('records', { keyPath: 'id' });
      s.createIndex('collection', 'collection');
    }
    if (!db.objectStoreNames.contains('files')) db.createObjectStore('files', { keyPath: 'path' });
    if (!db.objectStoreNames.contains('meta')) db.createObjectStore('meta');
    if (!db.objectStoreNames.contains('secrets')) db.createObjectStore('secrets');
  };
  const db = await req(open);
  return new Store(db);
}

export class Store {
  constructor(db) { this.db = db; this.listeners = new Set(); }
  tx(store, mode = 'readonly') { return this.db.transaction(store, mode).objectStore(store); }
  onChange(fn) { this.listeners.add(fn); return () => this.listeners.delete(fn); }
  emit() { for (const fn of this.listeners) fn(); }

  async allRecords() { return req(this.tx('records').getAll()); }
  async getRecord(id) { return req(this.tx('records').get(id)); }
  async live(collection) {
    const all = await req(this.tx('records').index('collection').getAll(collection));
    return all.filter((r) => !r.deleted);
  }
  async putRecords(recs, { dirty = true } = {}) {
    if (!recs.length) return;
    const t = this.db.transaction('records', 'readwrite');
    const s = t.objectStore('records');
    for (const r of recs) s.put({ ...r, _dirty: dirty });
    await new Promise((res, rej) => { t.oncomplete = res; t.onerror = () => rej(t.error); });
    this.emit();
  }
  async dirtyRecords() { return (await this.allRecords()).filter((r) => r._dirty); }
  /** Mark pushed records clean, unless they were edited again since they were pushed. */
  async markClean(pushed) {
    const current = new Map((await this.allRecords()).map((r) => [r.id, r]));
    const t = this.db.transaction('records', 'readwrite');
    const s = t.objectStore('records');
    for (const p of pushed) {
      const r = current.get(p.id);
      if (r && r.updated_at === p.updated_at) s.put({ ...r, _dirty: false });
    }
    await new Promise((res, rej) => { t.oncomplete = res; t.onerror = () => rej(t.error); });
  }
  async clearSecrets() { await req(this.tx('secrets', 'readwrite').clear()); }
  async clearAll() {
    for (const n of ['records', 'files', 'meta']) await req(this.tx(n, 'readwrite').clear());
    this.emit();
  }

  async putFile(path, bytes, mime, { uploaded = false, sha256 } = {}) {
    await req(this.tx('files', 'readwrite').put({ path, bytes, mime, uploaded, sha256 }));
    this.emit();
  }
  async getFile(path) { return req(this.tx('files').get(path)); }
  async allFiles() { return req(this.tx('files').getAll()); }

  async meta(key, value) {
    if (value === undefined) return req(this.tx('meta').get(key));
    return req(this.tx('meta', 'readwrite').put(value, key));
  }
  async secret(key, value) {
    if (value === undefined) return req(this.tx('secrets').get(key));
    if (value === null) return req(this.tx('secrets', 'readwrite').delete(key));
    return req(this.tx('secrets', 'readwrite').put(value, key));
  }
}

/** Plain records without local-only fields, for export and sync. */
export function clean(r) { const { _dirty, ...rest } = r; return rest; }
