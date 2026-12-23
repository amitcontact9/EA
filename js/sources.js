// Connected accounts: each Google account you add can bring in its calendars, recent mail and recent files.
// Everything is read-only. Reading happens on this device, straight from Google; nothing passes through anyone else.
import { fetchGoogleCalendar } from './calendar.js';

export const SCOPES = {
  calendar: 'https://www.googleapis.com/auth/calendar.readonly',
  mail: 'https://www.googleapis.com/auth/gmail.readonly',
  files: 'https://www.googleapis.com/auth/drive.readonly',
};
export const scopeFor = (sources) => ['openid', 'email', ...Object.keys(SCOPES).filter((k) => sources[k]).map((k) => SCOPES[k])].join(' ');

function hashId(s) { let h = 2166136261; for (const c of s) h = Math.imul(h ^ c.codePointAt(0), 16777619); return (h >>> 0).toString(36); }

async function getJson(fetchFn, token, url, what) {
  const res = await fetchFn(url, { headers: { Authorization: 'Bearer ' + token } });
  if (res.status === 401) throw new Error('Google sign-in for this account has run out. Tap Refresh.');
  if (res.status === 403) throw new Error(`${what} is not switched on in your Google project yet, or this account is not on its test-user list.`);
  if (!res.ok) throw new Error(`${what}: Google error ${res.status}`);
  return res.json();
}

export async function whoAmI(token, fetchFn = globalThis.fetch.bind(globalThis)) {
  return (await getJson(fetchFn, token, 'https://openidconnect.googleapis.com/v1/userinfo', 'Google sign-in')).email || '';
}

/** Recent mail that matters: last `days` days, inbox only, no promotions or social. Headers and preview only. */
export async function fetchMail(token, { days = 7, max = 40, fetchFn = globalThis.fetch.bind(globalThis) } = {}) {
  const q = encodeURIComponent(`in:inbox newer_than:${days}d -category:promotions -category:social -category:forums`);
  const list = await getJson(fetchFn, token, `https://gmail.googleapis.com/gmail/v1/users/me/messages?maxResults=${max}&q=${q}`, 'Gmail');
  const out = [];
  for (const m of list.messages || []) {
    const g = await getJson(fetchFn, token,
      `https://gmail.googleapis.com/gmail/v1/users/me/messages/${m.id}?format=metadata&metadataHeaders=From&metadataHeaders=Subject&metadataHeaders=Date`, 'Gmail');
    const hd = Object.fromEntries((g.payload?.headers || []).map((x) => [x.name.toLowerCase(), x.value]));
    out.push({ id: g.id, threadId: g.threadId, from: hd.from || '', subject: hd.subject || '(no subject)',
      date: g.internalDate ? new Date(Number(g.internalDate)).toISOString() : '', snippet: decodeEntities(g.snippet || ''),
      unread: (g.labelIds || []).includes('UNREAD'), important: (g.labelIds || []).includes('IMPORTANT') || (g.labelIds || []).includes('STARRED') });
  }
  return out;
}
const decodeEntities = (s) => s.replace(/&#39;/g, "'").replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

export function mailToRecords(msgs, account, existing, device) {
  const now = new Date().toISOString(), out = [];
  for (const m of msgs) {
    const id = 'mail-' + hashId(account + '|' + m.id);
    const data = { subject: m.subject, from: m.from, date: m.date.slice(0, 16), account, preview: m.snippet,
      flag: m.important ? 'Important' : m.unread ? 'Unread' : '', link: `https://mail.google.com/mail/?authuser=${encodeURIComponent(account)}#all/${m.threadId}` };
    const old = existing.get(id);
    if (old && !old.deleted && JSON.stringify({ ...old.data, notes: undefined }) === JSON.stringify({ ...data, notes: undefined })) continue;
    if (old?.data?.notes) data.notes = old.data.notes;
    out.push({ id, collection: 'emails', data, created_at: old?.created_at || now, updated_at: now, deleted: false, device });
  }
  return out;
}

const READABLE = {
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
  'application/vnd.google-apps.spreadsheet': 'xlsx', 'application/vnd.google-apps.document': 'docx',
  'application/pdf': 'pdf', 'text/csv': 'csv', 'text/plain': 'txt',
};
const EXPORT = { 'application/vnd.google-apps.spreadsheet': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  'application/vnd.google-apps.document': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' };

/** Excel, Word, Google Sheets/Docs, PDF and CSV files you changed in the last `days` days (not this app's own backups). */
export async function listRecentFiles(token, { days = 14, max = 25, fetchFn = globalThis.fetch.bind(globalThis) } = {}) {
  const since = new Date(Date.now() - days * 864e5).toISOString();
  const types = Object.keys(READABLE).map((t) => `mimeType='${t}'`).join(' or ');
  const q = encodeURIComponent(`trashed=false and modifiedTime > '${since}' and (${types})`);
  const j = await getJson(fetchFn, token, `https://www.googleapis.com/drive/v3/files?pageSize=${max}&orderBy=modifiedTime desc&q=${q}&fields=files(id,name,mimeType,modifiedTime,size,webViewLink)`, 'Google Drive files');
  return (j.files || []).filter((f) => !/^cos-|^file-[0-9a-f]{16}/.test(f.name) && !(Number(f.size) > 15e6))
    .map((f) => ({ ...f, ext: READABLE[f.mimeType] }));
}

export async function downloadFile(token, f, fetchFn = globalThis.fetch.bind(globalThis)) {
  const url = EXPORT[f.mimeType]
    ? `https://www.googleapis.com/drive/v3/files/${f.id}/export?mimeType=${encodeURIComponent(EXPORT[f.mimeType])}`
    : `https://www.googleapis.com/drive/v3/files/${f.id}?alt=media`;
  const res = await fetchFn(url, { headers: { Authorization: 'Bearer ' + token } });
  if (!res.ok) throw new Error(`Could not download ${f.name} (${res.status})`);
  return new Uint8Array(await res.arrayBuffer());
}

export const fileRecordId = (account, f) => 'gdrive-' + hashId(account + '|' + f.id);

/** Read one account's chosen sources. `handlers` save what was found; returns a short summary per source. */
export async function refreshAccount(acct, token, handlers, fetchFn) {
  const now = Date.now(), done = {};
  if (acct.sources.calendar) {
    const r = await fetchGoogleCalendar(token, { from: new Date(now - 30 * 864e5), to: new Date(now + 90 * 864e5), fetchFn });
    done.calendar = await handlers.meetings(r.events, 'google', r.calendars);
  }
  if (acct.sources.mail) done.mail = await handlers.mail(await fetchMail(token, { fetchFn }), acct.email);
  if (acct.sources.files) done.files = await handlers.files(await listRecentFiles(token, { fetchFn }), acct.email, (f) => downloadFile(token, f, fetchFn));
  return done;
}
