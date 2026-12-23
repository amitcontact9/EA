import { encryptBytes, decryptBytes, sha256Hex } from './crypto.js';
import { parseImport, buildSyncFile } from './archive.js';
import { mergeInto } from './records.js';
import { clean } from './db.js';

// Encrypted backups to your own Google Drive (a different company from the database).
// Only files this app creates are visible to it (Google's drive.file permission).
export const BACKUP_FOLDER = 'Chief of Staff backups';
const API = 'https://www.googleapis.com/drive/v3';
const UPLOAD = 'https://www.googleapis.com/upload/drive/v3';

export const SYNC_NAME = 'cos-sync.cosenc';
export const fileBlobName = (sha) => 'file-' + sha;

export function backupName(d = new Date()) { return `cos-backup-${d.toISOString().slice(0, 10)}.cosenc`; }

/** Which backups to delete: keep the newest `daily` files, plus the newest file of each of the last `monthly` months. */
export function chooseToPrune(files, { daily = 30, monthly = 12 } = {}) {
  const sorted = files.filter((f) => /^cos-backup-/.test(f.name)).sort((a, b) => (a.name < b.name ? 1 : -1));
  const keep = new Set(sorted.slice(0, daily).map((f) => f.id));
  const months = new Set();
  for (const f of sorted) {
    const m = (f.name.match(/(\d{4}-\d{2})-\d{2}/) || [])[1];
    if (!m || months.has(m)) continue;
    if (months.size >= monthly) break;
    months.add(m); keep.add(f.id);
  }
  return sorted.filter((f) => !keep.has(f.id));
}

export class GoogleDriveBackup {
  constructor({ getToken, fetchFn = globalThis.fetch.bind(globalThis) }) { this.getToken = getToken; this.fetch = fetchFn; }
  async call(url, opts = {}) {
    const token = await this.getToken();
    const res = await this.fetch(url, { ...opts, headers: { Authorization: 'Bearer ' + token, ...(opts.headers || {}) } });
    if (!res.ok) throw new Error(`Google Drive error ${res.status}`);
    return res;
  }
  async folderId() {
    if (this._folder) return this._folder;
    const q = encodeURIComponent(`name='${BACKUP_FOLDER}' and mimeType='application/vnd.google-apps.folder' and trashed=false`);
    const found = await (await this.call(`${API}/files?q=${q}&fields=files(id)`)).json();
    if (found.files?.length) return (this._folder = found.files[0].id);
    const made = await (await this.call(`${API}/files?fields=id`, { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name: BACKUP_FOLDER, mimeType: 'application/vnd.google-apps.folder' }) })).json();
    return (this._folder = made.id);
  }
  async list() {
    const parent = await this.folderId();
    const q = encodeURIComponent(`'${parent}' in parents and trashed=false`);
    const out = await (await this.call(`${API}/files?q=${q}&orderBy=name desc&pageSize=1000&fields=files(id,name,size,createdTime)`)).json();
    return out.files || [];
  }
  /** Uploads bytes; replaces today's file if it exists, so Drive also keeps its earlier versions. */
  async upload(name, bytes, known) {
    const parent = await this.folderId();
    const existing = (known || (await this.list())).find((f) => f.name === name);
    const meta = existing ? {} : { name, parents: [parent], mimeType: 'application/octet-stream' };
    const start = await this.call(existing ? `${UPLOAD}/files/${existing.id}?uploadType=resumable` : `${UPLOAD}/files?uploadType=resumable`,
      { method: existing ? 'PATCH' : 'POST', headers: { 'Content-Type': 'application/json; charset=UTF-8',
        'X-Upload-Content-Type': 'application/octet-stream', 'X-Upload-Content-Length': String(bytes.length) },
        body: JSON.stringify(meta) });
    const session = start.headers.get('Location');
    if (!session) throw new Error('Google Drive did not start the upload');
    const done = await this.fetch(session, { method: 'PUT', body: bytes });
    if (!done.ok) throw new Error('Google Drive upload failed: ' + done.status);
    return done.json();
  }
  async download(id) { return new Uint8Array(await (await this.call(`${API}/files/${id}?alt=media`)).arrayBuffer()); }
  async remove(id) { await this.call(`${API}/files/${id}`, { method: 'DELETE' }); }
  async prune(opts) { const del = chooseToPrune(await this.list(), opts); for (const f of del) await this.remove(f.id); return del.length; }
}

/** Browser helper: gets a Google access token with Google's own sign-in window. */
export function googleTokenGetter(clientId, scope = 'https://www.googleapis.com/auth/drive.file', prompt = '', { hint = '', saved = null, onToken = null } = {}) {
  let token = saved?.token || null, expires = saved?.expires || 0, client = null;
  const get = () => new Promise((resolve, reject) => {
    if (get.hasToken()) return resolve(token);
    const g = globalThis.google?.accounts?.oauth2;
    if (!g) return reject(new Error('Google sign-in is still loading. Try again in a moment.'));
    const timer = setTimeout(() => reject(new Error('Google sign-in window did not finish. Tap the button again to retry.')), 120000);
    client ||= g.initTokenClient({ client_id: clientId, scope, callback: () => {}, ...(hint ? { login_hint: hint } : {}) });
    client.callback = (r) => {
      clearTimeout(timer);
      if (r.error) return reject(new Error('Google sign-in was not completed'));
      token = r.access_token; expires = Date.now() + r.expires_in * 1000; onToken?.({ token, expires }); resolve(token);
    };
    client.error_callback = (e) => { clearTimeout(timer); reject(new Error(e?.type === 'popup_failed_to_open'
      ? 'Your browser blocked Google\'s sign-in window. Allow pop-ups for this site, then tap the button again.'
      : 'Google sign-in window was closed. Tap the button again to retry.')); };
    client.requestAccessToken({ prompt: token ? '' : prompt });
  });
  // Only a tap may open Google's window; automatic syncs use a token we already have.
  get.hasToken = () => !!token && Date.now() < expires - 60000;
  // Forget the current Google account, so the next call lets you pick another one.
  get.reset = () => { token = null; expires = 0; };
  return get;
}

/**
 * Keeps this device in step with your other devices through your own Google Drive, at no cost.
 * 1. read the shared sync file (if any) and merge it in: the later edit of each record wins, deletes included
 * 2. upload documents Drive doesn't have yet, download ones this device lacks
 * 3. write the merged result back as the new sync file (encrypted with your passphrase)
 * If two devices sync at the same moment, nothing is lost: each keeps its own copy and the next sync merges again.
 */
export async function driveSync(store, drive, passphrase) {
  const listing = await drive.list();
  const byName = new Map(listing.map((f) => [f.name, f]));
  const local = new Map((await store.allRecords()).map((r) => [r.id, r]));
  let pulled = 0, remoteFiles = [];
  const syncFile = byName.get(SYNC_NAME);
  if (syncFile) {
    const remote = await parseImport(await drive.download(syncFile.id), { passphrase, filesSeparate: true });
    const changed = mergeInto(local, remote.records.map((r) => ({ ...r, device: r.device === 'import' ? 'drive' : r.device })));
    await store.putRecords(changed, { dirty: false });
    pulled = changed.length; remoteFiles = remote.files;
  }
  // documents
  const localFiles = await store.allFiles();
  const have = new Set(localFiles.map((f) => f.path));
  for (const f of remoteFiles) {
    if (have.has(f.path)) continue;
    const blob = byName.get(fileBlobName(f.sha256));
    if (!blob) continue;
    const bytes = await decryptBytes(await drive.download(blob.id), passphrase);
    if ((await sha256Hex(bytes)) !== f.sha256) continue; // damaged copy: skip, retry next time
    await store.putFile(f.path, bytes, f.mime, { uploaded: true, sha256: f.sha256 });
  }
  const metas = [];
  for (const f of await store.allFiles()) {
    let sha = f.sha256;
    if (!sha) { sha = await sha256Hex(f.bytes); await store.putFile(f.path, f.bytes, f.mime, { uploaded: f.uploaded, sha256: sha }); }
    metas.push({ path: f.path, sha256: sha, size: f.bytes.length, mime: f.mime });
    if (!byName.has(fileBlobName(sha))) {
      const up = await drive.upload(fileBlobName(sha), await encryptBytes(f.bytes, passphrase), listing);
      byName.set(fileBlobName(sha), up); listing.push({ id: up.id, name: fileBlobName(sha) });
    }
  }
  const all = (await store.allRecords()).map(clean);
  await drive.upload(SYNC_NAME, await encryptBytes(buildSyncFile(all, metas), passphrase), listing);
  await store.meta('lastDriveSync', new Date().toISOString());
  return { pulled, records: all.length, files: metas.length };
}
