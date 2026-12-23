// Full export and import. Format "cos-records" v1, shared with the laptop archive made on 21 Dec 2026.
// A zip holds: records.json, MANIFEST.json (SHA-256 of every file), README.txt, and files/<path>.
import { writeZip, readZip } from './zip.js';
import { sha256Hex, encryptBytes, decryptBytes, isEncrypted } from './crypto.js';
import { COLLECTIONS, RESERVED, newId } from './records.js';

const enc = new TextEncoder();
const dec = new TextDecoder();

/** records: live records (deleted ones are left out). files: [{ path, bytes, mime }] */
export async function buildExport(records, files, meta = {}) {
  const now = meta.now || new Date().toISOString();
  const collections = Object.fromEntries(Object.keys(COLLECTIONS).map((c) => [c, []]));
  for (const r of records) {
    if (r.deleted) continue;
    (collections[r.collection] ||= []).push({ id: r.id, ...r.data, created_at: r.created_at, updated_at: r.updated_at });
  }
  const fileList = [];
  const entries = [];
  for (const f of files) {
    const path = 'files/' + f.path.replace(/^files\//, '');
    fileList.push({ path, sha256: await sha256Hex(f.bytes), size: f.bytes.length, mime: f.mime || 'application/octet-stream' });
    entries.push({ name: path, data: f.bytes });
  }
  const recordsJson = enc.encode(JSON.stringify({ format: 'cos-records', version: 1, exported_at: now,
    exported_by: meta.by || 'Chief of Staff app', collections, files: fileList }, null, 2));
  const readme = enc.encode(
    'Chief of Staff export, ' + now + '\n\n' +
    'records.json holds every record. files/ holds every document. MANIFEST.json holds a SHA-256 fingerprint of each file.\n' +
    'To restore: open the Chief of Staff app, Settings, Import, and choose this zip.\n' +
    'No passwords, sign-ins or API keys are included.\n');
  entries.unshift({ name: 'records.json', data: recordsJson }, { name: 'README.txt', data: readme });
  const manifest = { format: 'cos-manifest', created: now, files: [] };
  for (const e of entries) manifest.files.push({ path: e.name, sha256: await sha256Hex(e.data), size: e.data.length });
  entries.push({ name: 'MANIFEST.json', data: enc.encode(JSON.stringify(manifest, null, 2)) });
  return writeZip(entries);
}

export async function buildEncryptedBackup(records, files, passphrase, meta) {
  return encryptBytes(await buildExport(records, files, meta), passphrase);
}

/**
 * Reads an export zip (this app's, or the laptop archive), an encrypted backup, or a bare records.json.
 * Returns { records, files, report }. Nothing is written anywhere: the caller decides.
 */
export async function parseImport(bytes, { passphrase, device = 'import', filesSeparate = false } = {}) {
  if (isEncrypted(bytes)) {
    if (!passphrase) throw new Error('This backup is encrypted. Enter its passphrase.');
    bytes = await decryptBytes(bytes, passphrase);
  }
  let entries;
  if (bytes[0] === 0x7b /* { */) entries = [{ name: 'records.json', data: bytes }];
  else entries = await readZip(bytes);

  // Allow one top-level folder (the laptop archive is zipped inside "CoS_Archive_<date>/").
  const rj = entries.find((e) => e.name === 'records.json' || /^[^/]+\/records\.json$/.test(e.name));
  if (!rj) throw new Error('No records.json found in this file');
  const prefix = rj.name.slice(0, rj.name.length - 'records.json'.length);
  const byPath = new Map(entries.filter((e) => e.name.startsWith(prefix)).map((e) => [e.name.slice(prefix.length), e.data]));

  const doc = JSON.parse(dec.decode(rj.data));
  if (doc.format !== 'cos-records' || doc.version !== 1) throw new Error('Unknown records format');

  const report = { listed: 0, verified: 0, missing: [], changed: [], unknownCollections: [], records: 0 };
  const files = [];
  for (const f of doc.files || []) {
    report.listed++;
    if (filesSeparate) { files.push({ path: f.path, sha256: f.sha256, mime: f.mime, size: f.size }); continue; }
    const data = byPath.get(f.path);
    if (!data) { report.missing.push(f.path); continue; }
    if ((await sha256Hex(data)) !== f.sha256) { report.changed.push(f.path); continue; }
    report.verified++;
    files.push({ path: f.path, bytes: data, mime: f.mime });
  }
  const now = new Date().toISOString();
  const records = [];
  for (const [collection, items] of Object.entries(doc.collections || {})) {
    if (!COLLECTIONS[collection]) { report.unknownCollections.push(collection); continue; }
    for (const item of items) {
      const data = {};
      for (const [k, val] of Object.entries(item)) if (!RESERVED.has(k)) data[k] = val;
      records.push({ id: item.id || newId(), collection, data, created_at: item.created_at || now,
        updated_at: item.updated_at || doc.exported_at || now, deleted: item.deleted === true, device });
    }
  }
  report.records = records.length;
  report.ok = report.missing.length === 0 && report.changed.length === 0;
  if (filesSeparate) report.verified = report.listed;
  return { records, files, report, exported_at: doc.exported_at };
}

/**
 * The shared file that keeps devices in step through Google Drive: every record, deleted ones included
 * (so a delete on one device reaches the others), and the list of documents with their fingerprints.
 * The documents themselves are stored next to it on Drive, one file each.
 */
export function buildSyncFile(records, fileMetas, meta = {}) {
  const collections = Object.fromEntries(Object.keys(COLLECTIONS).map((c) => [c, []]));
  for (const r of records) {
    const item = r.deleted ? { id: r.id, deleted: true } : { id: r.id, ...r.data };
    (collections[r.collection] ||= []).push({ ...item, created_at: r.created_at, updated_at: r.updated_at });
  }
  return enc.encode(JSON.stringify({ format: 'cos-records', version: 1, exported_at: meta.now || new Date().toISOString(),
    exported_by: 'Chief of Staff app (Drive sync)', collections,
    files: fileMetas.map((f) => ({ path: f.path, sha256: f.sha256, size: f.size, mime: f.mime })) }));
}
