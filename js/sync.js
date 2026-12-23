// Cloud sync with your own Supabase project (Postgres database + sign-in + file storage).
// Uses Supabase's plain web APIs with fetch, so there is no third-party code to load.
// Local-first: the device copy is always complete; sync pushes local changes and pulls others'.
import { mergeInto } from './records.js';
import { clean } from './db.js';

export class SupabaseCloud {
  constructor({ url, anonKey, fetchFn = globalThis.fetch.bind(globalThis), session = null }) {
    if (!url || !anonKey) throw new Error('Cloud is not configured');
    this.url = url.replace(/\/$/, ''); this.key = anonKey; this.fetch = fetchFn; this.session = session;
  }
  headers(extra = {}) {
    const h = { apikey: this.key, 'Content-Type': 'application/json', ...extra };
    if (this.session?.access_token) h.Authorization = 'Bearer ' + this.session.access_token;
    return h;
  }
  async call(path, opts = {}, retry = true) {
    const res = await this.fetch(this.url + path, { ...opts, headers: this.headers(opts.headers) });
    if (res.status === 401 && retry && this.session?.refresh_token) { await this.refresh(); return this.call(path, opts, false); }
    if (!res.ok) throw new Error(`Cloud error ${res.status}: ${(await res.text()).slice(0, 200)}`);
    const t = await res.text();
    return t ? JSON.parse(t) : null;
  }
  // Sign-in by a 6-digit code sent to your email. No password is stored anywhere.
  async sendCode(email) { await this.call('/auth/v1/otp', { method: 'POST', body: JSON.stringify({ email, create_user: false }) }); }
  async verifyCode(email, token) {
    this.session = await this.call('/auth/v1/verify', { method: 'POST', body: JSON.stringify({ type: 'email', email, token }) });
    return this.session;
  }
  async refresh() {
    this.session = await this.call('/auth/v1/token?grant_type=refresh_token',
      { method: 'POST', body: JSON.stringify({ refresh_token: this.session.refresh_token }) }, false);
    this.onSession?.(this.session);
  }
  get userId() { return this.session?.user?.id; }

  async pull(since) {
    // Pull by the server's own clock (synced_at), so a device with a wrong clock can't hide changes.
    const q = since ? `&synced_at=gte.${encodeURIComponent(since)}` : '';
    return this.call(`/rest/v1/records?select=id,collection,data,created_at,updated_at,deleted,device,synced_at&order=synced_at.asc&limit=1000${q}`);
  }
  async push(records) {
    if (!records.length) return;
    const rows = records.map((r) => ({ ...clean(r), owner: this.userId }));
    await this.call('/rest/v1/records?on_conflict=id', { method: 'POST', body: JSON.stringify(rows),
      headers: { Prefer: 'resolution=merge-duplicates,return=minimal' } });
  }
  async uploadFile(path, bytes, mime) {
    const res = await this.fetch(`${this.url}/storage/v1/object/files/${this.userId}/${encodeURI(path)}`, {
      method: 'POST', body: bytes, headers: { ...this.headers({ 'Content-Type': mime || 'application/octet-stream' }), 'x-upsert': 'true' } });
    if (!res.ok) throw new Error('File upload failed: ' + res.status);
  }
  async downloadFile(path) {
    const res = await this.fetch(`${this.url}/storage/v1/object/files/${this.userId}/${encodeURI(path)}`, { headers: this.headers() });
    if (!res.ok) throw new Error('File download failed: ' + res.status);
    return new Uint8Array(await res.arrayBuffer());
  }
  async listFiles() {
    const out = await this.call(`/storage/v1/object/list/files`, { method: 'POST',
      body: JSON.stringify({ prefix: this.userId + '/', limit: 1000 }) });
    return (out || []).map((o) => o.name);
  }
}

/** One full sync pass. Safe to run any time; does nothing harmful offline (it just throws). */
export async function syncOnce(store, cloud) {
  // 1. push local changes
  const dirty = await store.dirtyRecords();
  for (let i = 0; i < dirty.length; i += 500) await cloud.push(dirty.slice(i, i + 500));
  await store.markClean(dirty);
  // 2. pull everything newer than our cursor (may page)
  let cursor = (await store.meta('cursor')) || null;
  const local = new Map((await store.allRecords()).map((r) => [r.id, r]));
  let pulled = 0;
  for (;;) {
    const page = await cloud.pull(cursor);
    if (!page.length) break;
    const changed = mergeInto(local, page.map(({ synced_at, ...r }) => r));
    await store.putRecords(changed, { dirty: false });
    pulled += page.length;
    cursor = page[page.length - 1].synced_at;
    if (page.length < 1000) break;
  }
  await store.meta('cursor', cursor);
  // 3. files: upload new local ones, fetch ones this device lacks
  const files = await store.allFiles();
  for (const f of files) if (!f.uploaded) { await cloud.uploadFile(f.path, f.bytes, f.mime); await store.putFile(f.path, f.bytes, f.mime, { uploaded: true }); }
  const have = new Set(files.map((f) => f.path));
  const docs = [...local.values()].filter((r) => r.collection === 'documents' && !r.deleted && r.data.file_path);
  for (const d of docs) if (!have.has(d.data.file_path)) {
    try { await store.putFile(d.data.file_path, await cloud.downloadFile(d.data.file_path), d.data.mime, { uploaded: true }); } catch { /* retried next pass */ }
  }
  await store.meta('lastSync', new Date().toISOString());
  return { pushed: dirty.length, pulled };
}
