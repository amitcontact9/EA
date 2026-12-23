import { openDb, clean } from './db.js';
import { COLLECTIONS, makeRecord, touch, tombstone, mergeInto } from './records.js';
import { scopeFor, whoAmI, refreshAccount, mailToRecords, fileRecordId } from './sources.js';
import { AppLock, validPin } from './lock.js';
import { buildExport, buildEncryptedBackup, parseImport } from './archive.js';
import { SupabaseCloud, syncOnce } from './sync.js';
import { GoogleDriveBackup, googleTokenGetter, backupName, driveSync } from './backup.js';
import { makeProvider, ask } from './ai.js';
import { parseICS, eventsToMeetings, fetchGoogleCalendar } from './calendar.js';
import { readXlsx, readDocx, sheetsToText, extractSales } from './office.js';

const CFG = window.COS_CONFIG || {};
const $ = (s) => document.querySelector(s);
const view = $('#view');
let lock, hiddenAt = 0, store, device, cloud = null, drive = null, driveToken = null, calendarToken = null, tab = 'today', currentCollection = 'tasks';

// ---------- tiny DOM helper (text is always set as text, never as HTML) ----------
function h(tag, attrs = {}, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (k === 'class') el.className = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (v === true) el.setAttribute(k, '');
    else if (v !== false && v != null) el.setAttribute(k, v);
  }
  for (const k of kids.flat()) if (k != null && k !== false) el.append(k instanceof Node ? k : document.createTextNode(String(k)));
  return el;
}
function toast(msg, ms = 3500) { const t = $('#toast'); t.textContent = msg; t.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => (t.hidden = true), ms); }
function setStatus(text, cls = '') { const s = $('#status'); s.textContent = text; s.className = 'status ' + cls; }
function download(bytes, name, type = 'application/zip') {
  const url = URL.createObjectURL(new Blob([bytes], { type }));
  const a = h('a', { href: url, download: name }); document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}
const today = () => new Date().toISOString().slice(0, 10);
const when = (iso) => (iso ? new Date(iso).toLocaleString([], { dateStyle: 'medium', timeStyle: 'short' }) : null);
const days = (iso) => (iso ? Math.floor((Date.now() - new Date(iso).getTime()) / 86400000) : Infinity);

async function readFileInput(accept) {
  return new Promise((resolve) => {
    const i = h('input', { type: 'file', accept: accept || '' });
    i.onchange = async () => resolve(i.files[0] ? { file: i.files[0], bytes: new Uint8Array(await i.files[0].arrayBuffer()) } : null);
    i.click();
  });
}
function confirmTyped(message, word) {
  const v = prompt(`${message}\n\nType ${word} to confirm.`);
  return v && v.trim().toUpperCase() === word;
}

// ---------- startup ----------
async function start() {
  store = await openDb();
  device = (await store.meta('device')) || crypto.randomUUID();
  await store.meta('device', device);
  lock = new AppLock((k, v) => (v === undefined ? store.secret(k) : store.secret(k, v)));
  if (await lock.enabled()) await showLock();
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
  document.querySelectorAll('#tabs button').forEach((b) => b.addEventListener('click', () => go(b.dataset.tab)));
  await connectCloud();
  if (CFG.googleClientId) {
    const s = h('script', { src: 'https://accounts.google.com/gsi/client', async: true }); document.head.append(s);
    driveToken = googleTokenGetter(CFG.googleClientId);
    drive = new GoogleDriveBackup({ getToken: driveToken });
    calendarToken = googleTokenGetter(CFG.googleClientId, 'https://www.googleapis.com/auth/calendar.readonly', 'select_account');
  }
  store.onChange(() => { updateApprovalCount(); if (!syncing) scheduleSync(); });
  window.addEventListener('online', () => scheduleSync(0));
  window.addEventListener('offline', () => setStatus('Offline: saved on this device', 'warn'));
  document.addEventListener('visibilitychange', async () => {
    if (document.hidden) { hiddenAt = Date.now(); return; }
    // away for more than 5 minutes: ask for the PIN or Face ID again
    if (hiddenAt && Date.now() - hiddenAt > 5 * 60000 && await lock.enabled()) await showLock();
    scheduleSync(0);
  });
  setInterval(() => scheduleSync(0), 120000);
  setTimeout(() => refreshAll(), 4000); setInterval(() => refreshAll(), 15 * 60000);
  updateApprovalCount();
  go('today');
  scheduleSync(0);
  maybeAutoBackup();
}

async function connectCloud() {
  if (!CFG.supabaseUrl || !CFG.supabaseAnonKey) { setStatus('This device only'); return; }
  const session = await store.secret('session');
  cloud = new SupabaseCloud({ url: CFG.supabaseUrl, anonKey: CFG.supabaseAnonKey, session });
  cloud.onSession = (s) => store.secret('session', s);
  setStatus(session ? 'Signed in' : 'Not signed in', session ? '' : 'warn');
}

let syncTimer = null, syncing = false;
// Two ways to keep devices in step: your own database (later, optional) or, free, your own Google Drive.
async function syncMode() {
  if (cloud?.session) return 'cloud';
  if (drive && (await store.secret('backupPass'))) return 'drive';
  return null;
}
function scheduleSync(delay = 15000) {
  clearTimeout(syncTimer);
  syncTimer = setTimeout(runSync, delay);
}
async function runSync({ fromTap = false } = {}) {
  const mode = await syncMode();
  if (!mode || syncing) return;
  if (!navigator.onLine) return setStatus('Offline: saved on this device', 'warn');
  if (mode === 'drive' && !fromTap && !driveToken.hasToken()) return setStatus('Tap Sync now in Settings', 'warn');
  syncing = true;
  try {
    setStatus('Syncing…');
    const r = mode === 'cloud' ? await syncOnce(store, cloud) : await driveSync(store, drive, await store.secret('backupPass'));
    setStatus(mode === 'cloud' ? 'Synced' : 'Synced via Drive', 'ok');
    if (r.pulled && tab !== 'settings') render();
    return r;
  } catch (e) {
    setStatus(/sign-in|loading/i.test(e.message) ? 'Tap Sync now in Settings' : 'Sync paused', 'warn');
    if (fromTap) throw e;
  } finally { syncing = false; }
}

// ---------- approvals (nothing consequential happens without your tap) ----------
async function approvals() { return (await store.meta('approvals')) || []; }
async function setApprovals(list) { await store.meta('approvals', list); updateApprovalCount(); }
async function updateApprovalCount() {
  const n = (await approvals()).length; const p = $('#approvalCount'); p.hidden = !n; p.textContent = n;
}

// ---------- views ----------
function go(t) { tab = t; document.querySelectorAll('#tabs button').forEach((b) => b.classList.toggle('on', b.dataset.tab === t)); render(); }
async function render() {
  view.replaceChildren();
  const fn = { today: viewToday, records: viewRecords, ask: viewAsk, approvals: viewApprovals, settings: viewSettings }[tab];
  try { await fn(); } catch (e) { view.append(h('div', { class: 'card bad' }, 'Something went wrong: ' + e.message)); }
}

async function viewToday() {
  const all = (await store.allRecords()).filter((r) => !r.deleted);
  const of = (c) => all.filter((r) => r.collection === c);
  const t = today();
  const dueTasks = of('tasks').filter((r) => r.data.status !== 'Done' && r.data.due && r.data.due <= t);
  const openActions = of('actions').filter((r) => r.data.status !== 'Done');
  const nextMeetings = of('meetings').filter((r) => r.data.date && r.data.date.slice(0, 10) >= t).sort((a, b) => (a.data.date > b.data.date ? 1 : -1));
  const pipe = of('pipeline').filter((r) => !['Won', 'Lost'].includes(r.data.stage));
  const qualified = pipe.filter((r) => ['Quoted', 'Qualified', 'Negotiation'].includes(r.data.stage));
  const sum = (rs) => rs.reduce((s, r) => s + (Number(r.data.potential_cr) || 0), 0);
  const lateReports = of('team').filter((r) => days(r.data.last_report) > 7);
  const lastBackup = await store.meta('lastBackup');
  const lastExport = await store.meta('lastExport');

  const snaps = of('sales').sort((a, b) => ((a.data.date || '') < (b.data.date || '') ? 1 : -1));
  view.append(h('div', { class: 'row', style: 'justify-content:space-between' }, h('h1', {}, 'Today'),
    h('div', { class: 'row' }, h('button', { class: 'btn alt', onclick: () => editRecord('meetings', null) }, '+ Meeting'),
      h('button', { class: 'btn alt', onclick: () => editRecord('tasks', null) }, '+ Task'),
      h('button', { class: 'btn', onclick: uploadFile }, 'Upload Excel, Word or PDF'))));
  if (snaps.length) {
    const d = snaps[0].data, u = d.unit ? ' ' + d.unit : '';
    const f = (v) => (v === '' || v == null ? '—' : Number(v).toLocaleString('en-IN') + u);
    view.append(h('h2', {}, `Business, ${d.date || 'latest'}`), h('div', { class: 'grid' },
      tile(f(d.sales_today), 'sales today'), tile(f(d.expected), 'expected sales'),
      tile(d.pending_orders === '' || d.pending_orders == null ? '—' : d.pending_orders, 'pending orders'), tile(f(d.pending_value), 'pending order value')),
      h('div', { class: 'muted', style: 'margin-top:6px' }, d.source ? 'From ' + d.source : ''));
  }
  view.append(
    h('div', { class: 'grid' },
      tile(dueTasks.length, 'tasks due or overdue'), tile(openActions.length, 'open actions'),
      tile(nextMeetings.length, 'meetings ahead'), tile('₹ ' + sum(qualified).toFixed(1) + ' Cr', 'qualified pipeline (open)')));
  const pend = (await approvals()).length;
  if (pend) view.append(h('div', { class: 'card' }, `${pend} suggestion(s) wait for your approval. `, h('button', { class: 'btn alt', onclick: () => go('approvals') }, 'Review')));
  if (days(lastBackup) > 2 || days(lastExport) > 30) view.append(h('div', { class: 'card' },
    h('b', {}, 'Backups: '), days(lastBackup) > 2 ? `the last cloud-drive backup was ${lastBackup ? days(lastBackup) + ' days ago' : 'never made'}. ` : '',
    days(lastExport) > 30 ? `The last laptop export was ${lastExport ? days(lastExport) + ' days ago' : 'never made'}.` : '',
    ' ', h('button', { class: 'btn alt', onclick: () => go('settings') }, 'Open backups')));
  const conns = of('connections');
  if (conns.length) {
    await primeTokens(conns);
    const stale = []; for (const c of conns) if (!tokenFor(c).hasToken()) stale.push(c.data.email);
    if (stale.length) view.append(h('div', { class: 'card' }, h('b', {}, 'Accounts: '), `${stale.join(', ')} ${stale.length > 1 ? 'need' : 'needs'} a tap to bring in new mail, meetings and files. `,
      h('button', { class: 'btn alt', onclick: () => go('settings') }, 'Open accounts')));
  }
  const since = new Date(Date.now() - 2 * 864e5).toISOString().slice(0, 16);
  const mail = of('emails').filter((r) => r.data.date >= since && r.data.flag).sort((a, b) => (a.data.date < b.data.date ? 1 : -1));
  section('New mail, last 2 days', mail.slice(0, 6), 'emails', (r) => [r.data.subject, [r.data.from.replace(/<.*>/, '').trim(), r.data.date.slice(5).replace('T', ' ')].join(' · ')]);
  section('Due now', dueTasks, 'tasks', (r) => [r.data.title, (r.data.due < t ? 'overdue · ' : '') + (r.data.due || '')]);
  section('Next meetings', nextMeetings.slice(0, 5), 'meetings', (r) => [r.data.title, (r.data.date || '').replace('T', ' ') + (r.data.with ? ' · ' + r.data.with : '')]);
  section('Open actions', openActions.slice(0, 8), 'actions', (r) => [r.data.title, [r.data.owner, r.data.due].filter(Boolean).join(' · ')]);
  section('Team reports older than 7 days', lateReports, 'team', (r) => [r.data.name, r.data.last_report ? 'last ' + r.data.last_report : 'none recorded']);
  if (!all.length) view.append(h('div', { class: 'card' }, 'No records yet. Add some under Records, or import your laptop archive in Settings.'));
}
function tile(big, small) { return h('div', { class: 'tile' }, h('div', { class: 'big' }, big), h('div', { class: 'muted' }, small)); }
function section(title, rows, collection, fmt) {
  if (!rows.length) return;
  view.append(h('h2', {}, title), h('div', { class: 'card' }, rows.map((r) => {
    const [a, b] = fmt(r);
    return h('div', { class: 'item', onclick: () => editRecord(collection, r) }, h('span', {}, a || '(untitled)'), h('span', { class: 'muted' }, b));
  })));
}

// ---------- upload: keep the file, read what's in it, offer the sales figures for your check ----------
async function uploadFile() {
  const got = await readFileInput('.xlsx,.docx,.pdf,.csv,.txt,.pptx,.jpg,.jpeg,.png'); if (!got) return;
  const { file, bytes } = got;
  const name = file.name, ext = name.split('.').pop().toLowerCase();
  const path = `documents/${Date.now()}-${name.replace(/[^\w.\- ]+/g, '_')}`;
  const mime = file.type || 'application/octet-stream';
  let text = '', sheets = null;
  try {
    if (ext === 'xlsx') { sheets = await readXlsx(bytes); text = sheetsToText(sheets); }
    else if (ext === 'docx') text = (await readDocx(bytes)).slice(0, 20000);
    else if (ext === 'csv' || ext === 'txt') text = new TextDecoder().decode(bytes).slice(0, 20000);
  } catch (e) { toast('Saved the file, but could not read inside it: ' + e.message, 6000); }
  await store.putFile(path, bytes, mime);
  await store.putRecords([makeRecord('documents', { title: name, kind: ext.toUpperCase(), file_path: path, mime, text,
    notes: text ? 'Readable text saved, so Ask and search can use it.' : (ext === 'pdf' ? 'PDF saved. Its text is not read yet; open it to view.' : '') }, device)]);
  if (sheets) return reviewSales(sheets, name);
  toast(text ? `Saved ${name} and read its contents` : `Saved ${name}`); go('records'); currentCollection = 'documents'; render();
}

async function reviewSales(sheets, fileName) {
  const { figures, where } = extractSales(sheets);
  tab = 'records'; currentCollection = 'sales';
  view.replaceChildren(h('h1', {}, 'Check the figures from ' + fileName));
  const keys = Object.keys(figures).filter((k) => k !== 'date');
  view.append(h('div', { class: 'card' }, keys.length
    ? [h('p', {}, 'I found these in the file. Check them, correct anything, and tap Save. Nothing is saved until you do.'),
       ...keys.map((k) => h('div', { class: 'muted' }, `${COLLECTIONS.sales.fields.find((f) => f[0] === k)[2]}: ${figures[k]} (from ${where[k]})`))]
    : h('p', {}, 'I could not find sales figures by name in this file. The file is saved under Documents. You can type the figures below, or use the template in SETUP so the app reads them by itself next time.')));
  const form = h('div', { class: 'card' }); const inputs = {};
  for (const [key, type, label] of COLLECTIONS.sales.fields) {
    const el = type === 'textarea' ? h('textarea', {}) : h('input', { type: type === 'number' ? 'number' : type, step: type === 'number' ? 'any' : null });
    el.value = key === 'date' ? (figures.date || today()) : key === 'source' ? fileName : (figures[key] ?? '');
    inputs[key] = el; form.append(h('label', {}, label), el);
  }
  view.append(form, h('div', { class: 'row' },
    h('button', { class: 'btn', onclick: async () => {
      const data = {}; for (const [k, el] of Object.entries(inputs)) data[k] = el.type === 'number' && el.value !== '' ? Number(el.value) : el.value;
      await store.putRecords([makeRecord('sales', data, device)]); toast('Saved to Business'); go('today');
    } }, 'Save'), h('button', { class: 'btn alt', onclick: () => go('today') }, 'Not now')));
}

async function viewRecords() {
  view.append(h('h1', {}, 'Records'),
    h('div', { class: 'chips' }, Object.entries(COLLECTIONS).filter(([, c]) => !c.hidden).map(([k, c]) =>
      h('button', { class: 'chip' + (k === currentCollection ? ' on' : ''), onclick: () => { currentCollection = k; render(); } }, c.label))));
  const c = COLLECTIONS[currentCollection];
  const search = h('input', { placeholder: 'Search ' + c.label.toLowerCase(), type: 'search' });
  const list = h('div', { class: 'card' });
  view.append(h('div', { class: 'row' }, h('div', { style: 'flex:1' }, search),
    h('button', { class: 'btn', onclick: () => editRecord(currentCollection, null) }, '+ New')), list);
  const rows = (await store.live(currentCollection)).sort((a, b) => (a.updated_at < b.updated_at ? 1 : -1));
  const draw = () => {
    const q = search.value.toLowerCase();
    const shown = rows.filter((r) => !q || JSON.stringify(r.data).toLowerCase().includes(q));
    list.replaceChildren(...(shown.length ? shown.map((r) => h('div', { class: 'item', onclick: () => editRecord(currentCollection, r) },
      h('span', {}, r.data[c.title] || '(untitled)'), h('span', { class: 'muted' }, r.updated_at.slice(0, 10)))) : [h('div', { class: 'muted' }, 'Nothing here yet.')]));
  };
  search.oninput = draw; draw();
}

async function editRecord(collection, rec) {
  tab = 'records'; currentCollection = collection;
  const c = COLLECTIONS[collection];
  view.replaceChildren(h('h1', {}, (rec ? 'Edit ' : 'New ') + c.label.replace(/s$/, '').toLowerCase()));
  const form = h('div', { class: 'card' });
  const inputs = {};
  for (const [key, type, label] of c.fields) {
    let el;
    if (type === 'textarea') el = h('textarea', {});
    else if (type.startsWith('select:')) el = h('select', {}, h('option', { value: '' }, '—'), type.slice(7).split(',').map((o) => h('option', { value: o }, o)));
    else el = h('input', { type: type === 'number' ? 'number' : type, step: type === 'number' ? 'any' : null });
    el.value = rec?.data[key] ?? '';
    inputs[key] = el; form.append(h('label', {}, label), el);
  }
  if (collection === 'emails' && rec?.data.link?.startsWith('https://mail.google.com/')) form.append(h('div', { class: 'row', style: 'margin-top:8px' },
    h('button', { class: 'btn alt', onclick: () => window.open(rec.data.link, '_blank', 'noopener') }, 'Open in Gmail')));
  let fileBytes = null, fileMeta = null;
  if (collection === 'documents') {
    const info = h('div', { class: 'muted' }, rec?.data.file_path ? 'File: ' + rec.data.file_path : 'No file attached');
    form.append(h('label', {}, 'File'), info, h('div', { class: 'row' },
      h('button', { class: 'btn alt', onclick: async () => {
        const got = await readFileInput(); if (!got) return;
        fileBytes = got.bytes; fileMeta = { name: got.file.name, mime: got.file.type || 'application/octet-stream' };
        info.textContent = 'New file: ' + got.file.name; if (!inputs.title.value) inputs.title.value = got.file.name;
      } }, 'Choose file'),
      rec?.data.file_path ? h('button', { class: 'btn alt', onclick: async () => {
        const f = await store.getFile(rec.data.file_path);
        if (!f) return toast('This file has not reached this device yet. It arrives with the next sync.');
        download(f.bytes, rec.data.file_path.split('/').pop(), f.mime);
      } }, 'Open file') : null));
  }
  const save = async () => {
    const data = {};
    for (const [k, el] of Object.entries(inputs)) data[k] = el.type === 'number' && el.value !== '' ? Number(el.value) : el.value;
    if (fileBytes) {
      const path = `documents/${Date.now()}-${fileMeta.name.replace(/[^\w.\- ]+/g, '_')}`;
      await store.putFile(path, fileBytes, fileMeta.mime);
      data.file_path = path; data.mime = fileMeta.mime;
    }
    const out = rec ? touch(rec, data, device) : makeRecord(collection, data, device);
    await store.putRecords([out]); toast('Saved'); go('records');
  };
  view.append(form, h('div', { class: 'row' },
    h('button', { class: 'btn', onclick: save }, 'Save'),
    h('button', { class: 'btn alt', onclick: () => go('records') }, 'Cancel'),
    rec ? h('button', { class: 'btn danger', onclick: async () => {
      if (!confirm('Delete this record? It stays in your backups and exports made before today.')) return;
      await store.putRecords([tombstone(rec, device)]); toast('Deleted'); go('records');
    } }, 'Delete') : null));
}

async function viewAsk() {
  const cfg = (await store.secret('ai')) || { kind: 'none' };
  const provider = makeProvider(cfg);
  view.append(h('h1', {}, 'Ask'));
  if (provider.id === 'none') view.append(h('div', { class: 'card muted' },
    'No AI provider is set up yet, so answers are off. Everything else in the app works. Add a provider in Settings.'));
  const q = h('textarea', { placeholder: 'For example: what do I owe people this week? Prepare me for my next meeting.' });
  const out = h('div', {});
  const btn = h('button', { class: 'btn', disabled: provider.id === 'none', onclick: async () => {
    if (!q.value.trim()) return;
    btn.disabled = true; out.replaceChildren(h('div', { class: 'card muted' }, 'Thinking…'));
    try {
      const { answer, proposals } = await ask(provider, await store.allRecords(), q.value.trim());
      out.replaceChildren(h('div', { class: 'card answer' }, answer || '(no answer)'));
      if (proposals.length) {
        await setApprovals([...(await approvals()), ...proposals.map((p) => ({ ...p, at: new Date().toISOString(), from: q.value.trim().slice(0, 80) }))]);
        out.append(h('div', { class: 'card' }, `${proposals.length} suggested change(s) are waiting in Approvals. Nothing changes until you approve.`));
      }
    } catch (e) { out.replaceChildren(h('div', { class: 'card bad' }, e.message + ' Your records are not affected.')); }
    btn.disabled = false;
  } }, 'Ask');
  view.append(h('div', { class: 'card' }, q, h('div', { class: 'row', style: 'margin-top:8px' }, btn)), out);
}

async function viewApprovals() {
  const list = await approvals();
  view.append(h('h1', {}, 'Approvals'), h('p', { class: 'muted' }, 'Changes suggested by the AI, or figures found in files from your accounts. Nothing is applied until you approve it.'));
  if (!list.length) return view.append(h('div', { class: 'card muted' }, 'Nothing waiting.'));
  for (const [i, p] of list.entries()) {
    const existing = p.action === 'update' ? await store.getRecord(p.id) : null;
    const what = (p.from ? p.from + ': ' : '') + (p.action === 'create' ? `New ${(COLLECTIONS[p.collection]?.label || p.collection).toLowerCase().replace(/s$/, '')}`
      : existing ? `Change “${existing.data[COLLECTIONS[existing.collection].title] || existing.id}”` : 'Change to a record that no longer exists');
    view.append(h('div', { class: 'card' }, h('b', {}, what),
      h('div', { class: 'muted answer' }, Object.entries(p.data).map(([k, v]) => `${k}: ${v}`).join('\n')),
      h('div', { class: 'row', style: 'margin-top:8px' },
        h('button', { class: 'btn', disabled: p.action === 'update' && !existing, onclick: async () => {
          const rec = p.action === 'create' ? makeRecord(p.collection, p.data, device) : touch(existing, p.data, device);
          await store.putRecords([rec]); list.splice(i, 1); await setApprovals(list); toast('Applied'); render();
        } }, 'Approve'),
        h('button', { class: 'btn alt', onclick: async () => { list.splice(i, 1); await setApprovals(list); render(); } }, 'Reject'))));
  }
}

// ---------- settings: account, backups, export/import, AI, restore test ----------
async function viewSettings() {
  view.append(h('h1', {}, 'Settings'));
  await lockCard(); await accountsCard(); await calendarCard(); await accountCard(); await backupCard(); await archiveCard(); await aiCard(); await restoreTestCard(); deviceCard();
}

async function importEvents(events, source) {
  const existing = new Map((await store.allRecords()).filter((r) => r.collection === 'meetings').map((r) => [r.id, r]));
  const recs = eventsToMeetings(events, existing, device, source);
  await store.putRecords(recs);
  await store.meta('lastCalendarImport', new Date().toISOString());
  return { found: events.length, saved: recs.length };
}


// ---------- connected accounts: calendars, mail and files from each Google account you add ----------
const tokens = new Map();
const mkGetter = (conn, saved) => googleTokenGetter(CFG.googleClientId, scopeFor(conn.data), '', { hint: conn.data.email, saved, onToken: (t) => store.secret('tok:' + conn.id, t) });
function tokenFor(conn) { if (!tokens.has(conn.id)) tokens.set(conn.id, mkGetter(conn)); return tokens.get(conn.id); }
// Google sign-ins last about an hour; one saved on this device is reused until then, so reopening the app needs no tap.
async function primeTokens(conns) {
  for (const c of conns) {
    if (tokens.get(c.id)?.hasToken()) continue;
    const t = await store.secret('tok:' + c.id);
    if (t && t.expires > Date.now() + 60000) tokens.set(c.id, mkGetter(c, t));
  }
}

const handlers = {
  async meetings(events, source, calendars) { const r = await importEvents(events, source); return `${r.found} meetings from ${calendars.length} calendar${calendars.length === 1 ? '' : 's'}`; },
  async mail(msgs, account) {
    const existing = new Map((await store.allRecords()).filter((r) => r.collection === 'emails').map((r) => [r.id, r]));
    const recs = mailToRecords(msgs, account, existing, device);
    // keep the list light: mail older than 30 days drops off (your own notes on it stay)
    const old = new Date(Date.now() - 30 * 864e5).toISOString().slice(0, 16);
    for (const r of existing.values()) if (!r.deleted && r.data.account === account && r.data.date < old && !r.data.notes) recs.push(tombstone(r, device));
    await store.putRecords(recs);
    return `${msgs.length} recent emails`;
  },
  async files(files, account, download) {
    const all = new Map((await store.allRecords()).map((r) => [r.id, r]));
    let added = 0, figures = 0;
    for (const f of files) {
      const id = fileRecordId(account, f), old = all.get(id);
      if (old && !old.deleted && old.data.modified === f.modifiedTime) continue;
      let bytes; try { bytes = await download(f); } catch { continue; }
      let text = '', sheets = null;
      try {
        if (f.ext === 'xlsx') { sheets = await readXlsx(bytes); text = sheetsToText(sheets); }
        else if (f.ext === 'docx') text = (await readDocx(bytes)).slice(0, 20000);
        else if (f.ext === 'csv' || f.ext === 'txt') text = new TextDecoder().decode(bytes).slice(0, 20000);
      } catch { /* kept, just not read */ }
      const name = f.name + (f.mimeType.startsWith('application/vnd.google-apps') ? '.' + f.ext : '');
      const path = `documents/${id}-${name.replace(/[^\w.\- ]+/g, '_')}`;
      const mime = { xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', pdf: 'application/pdf', csv: 'text/csv', txt: 'text/plain' }[f.ext];
      await store.putFile(path, bytes, mime);
      const data = { title: name, kind: f.ext.toUpperCase(), file_path: path, mime, text, source_url: f.webViewLink || '', account, modified: f.modifiedTime,
        notes: 'From Google Drive (' + account + ')' + (text ? '; readable text saved.' : '.') };
      const now = new Date().toISOString();
      await store.putRecords([{ id, collection: 'documents', data, created_at: old?.created_at || now, updated_at: now, deleted: false, device }]);
      added++;
      if (sheets) {
        const { figures: fig } = extractSales(sheets);
        if (Object.keys(fig).some((k) => k !== 'date')) {
          await setApprovals([...(await approvals()), { action: 'create', collection: 'sales', from: name, at: now,
            data: { ...fig, date: fig.date || today(), source: name } }]);
          figures++;
        }
      }
    }
    return `${files.length} recent files, ${added} new or changed` + (figures ? `, sales figures in ${figures} waiting in Approvals` : '');
  },
};

async function refreshOne(conn, { fromTap = false } = {}) {
  const g = tokenFor(conn);
  if (!fromTap && !g.hasToken()) return { needsTap: true };
  const token = await g();
  const result = await refreshAccount({ email: conn.data.email, sources: conn.data }, token, handlers);
  const at = new Date().toISOString();
  await store.meta('acct:' + conn.id, { at, result });
  return { result, at };
}
let refreshing = false;
async function refreshAll() {
  if (refreshing || !CFG.googleClientId || !navigator.onLine) return;
  refreshing = true;
  try {
    const conns = await store.live('connections'); await primeTokens(conns);
    for (const c of conns) { try { await refreshOne(c); } catch (e) { await store.meta('acct:' + c.id, { at: new Date().toISOString(), error: e.message }); } }
  } finally { refreshing = false; }
  if (tab === 'today') render();
}

async function accountsCard() {
  const c = h('div', { class: 'card' }, h('h2', {}, 'Connected accounts'),
    h('p', { class: 'muted' }, 'Add each Google account once. The app then brings in its meetings (all calendars), recent mail (last 7 days, no promotions) and recent Excel, Word, PDF and Google files (last 14 days) when you open it and every 15 minutes. Read-only: it never sends, changes or deletes anything in your accounts. Sales figures found in files wait in Approvals.'));
  const out = h('div', { class: 'muted answer' });
  const conns = await store.live('connections'); await primeTokens(conns);
  for (const conn of conns) {
    const st = (await store.meta('acct:' + conn.id)) || {};
    const what = ['calendar', 'mail', 'files'].filter((k) => conn.data[k]).map((k) => ({ calendar: 'meetings', mail: 'mail', files: 'files' }[k])).join(', ');
    const live = tokenFor(conn).hasToken();
    const line = st.error ? 'Last try: ' + st.error : st.at ? 'Updated ' + when(st.at) + ': ' + Object.values(st.result || {}).join('; ') : 'Not read yet on this device.';
    c.append(h('div', { class: 'item' },
      h('span', {}, h('b', {}, conn.data.email), h('div', { class: 'muted' }, what + (live ? ' · signed in' : ' · tap Refresh to sign in on this device')), h('div', { class: 'muted' }, line)),
      h('span', { class: 'row' },
        h('button', { class: 'btn', onclick: async () => {
          out.textContent = 'Reading ' + conn.data.email + '…';
          try { const r = await refreshOne(conn, { fromTap: true }); out.textContent = conn.data.email + ': ' + Object.values(r.result).join('; ') + '.'; }
          catch (e) { await store.meta('acct:' + conn.id, { at: new Date().toISOString(), error: e.message }); out.textContent = e.message; }
          render();
        } }, 'Refresh'),
        h('button', { class: 'btn alt', onclick: async () => {
          if (!confirm(`Remove ${conn.data.email}? What it already brought in stays; nothing new comes from it.`)) return;
          await store.putRecords([tombstone(conn, device)]); await store.secret('tok:' + conn.id, null); tokens.delete(conn.id); render();
        } }, 'Remove'))));
  }
  const boxes = { calendar: h('input', { type: 'checkbox', checked: true }), mail: h('input', { type: 'checkbox', checked: true }), files: h('input', { type: 'checkbox', checked: true }) };
  c.append(h('h3', {}, 'Add a Google account'),
    h('div', { class: 'row' }, ...Object.entries({ calendar: 'Meetings', mail: 'Mail', files: 'Files' }).map(([k, l]) => h('label', { class: 'row', style: 'gap:4px' }, boxes[k], l))),
    h('button', { class: 'btn', disabled: !CFG.googleClientId, onclick: async () => {
      const src = Object.fromEntries(Object.entries(boxes).map(([k, b]) => [k, b.checked]));
      if (!Object.values(src).some(Boolean)) return toast('Tick at least one of Meetings, Mail or Files');
      out.textContent = 'Opening Google… pick the account to add.';
      let saved = null;
      try {
        const g = googleTokenGetter(CFG.googleClientId, scopeFor(src), 'select_account consent', { onToken: (t) => (saved = t) });
        const token = await g(); const email = await whoAmI(token);
        const dup = conns.find((x) => x.data.email.toLowerCase() === email.toLowerCase());
        const rec = dup ? touch(dup, { ...src }, device) : makeRecord('connections', { email, kind: 'Google', ...src }, device);
        await store.putRecords([rec]); await store.secret('tok:' + rec.id, saved);
        tokens.set(rec.id, mkGetter(rec, saved));
        out.textContent = 'Added ' + email + '. Reading it now…';
        const r = await refreshOne(rec);
        out.textContent = email + ': ' + Object.values(r.result).join('; ') + '.';
      } catch (e) { out.textContent = e.message; }
      setTimeout(render, 2500);
    } }, 'Add account'),
    h('h3', {}, 'Outlook and work email'),
    h('p', { class: 'muted' }, 'Outlook.com calendar: in Outlook on the web, open Settings > Calendar > Shared calendars > Publish a calendar, and copy the ICS link. Then in Google Calendar, tap + next to Other calendars > From URL and paste it. It then comes in with that Google account. Work (company) calendar: export an .ics file and use Import a calendar file below, if your company allows it.'),
    out);
  view.append(c);
}


// ---------- app lock ----------
let lockShown = null;
function showLock() {
  if (lockShown) return lockShown;
  document.body.classList.add('locked');
  lockShown = new Promise(async (resolve) => {
    const st = await lock.settings();
    const msg = h('div', { class: 'msg' });
    const pin = h('input', { type: 'password', inputmode: 'numeric', autocomplete: 'off', maxlength: '8', placeholder: 'PIN' });
    const done = () => { box.remove(); document.body.classList.remove('locked'); lockShown = null; resolve(); };
    const tryPin = async () => {
      const r = await lock.checkPin(pin.value); pin.value = '';
      if (r.ok) return done();
      msg.textContent = r.wait ? `Too many wrong tries. Try again in ${r.wait} seconds.` : 'That PIN is not right.';
    };
    pin.addEventListener('keydown', (e) => { if (e.key === 'Enter') tryPin(); });
    const bio = async () => { try { if (await lock.verifyBio()) done(); } catch { msg.textContent = 'Face ID or Touch ID did not finish. Use your PIN, or try again.'; } };
    const box = h('div', { class: 'lock' }, h('h1', {}, 'Chief of Staff'), h('div', {}, 'Locked'),
      st?.bio ? h('button', { class: 'btn alt', onclick: bio }, 'Unlock with Face ID / Touch ID') : '',
      pin, h('button', { class: 'btn', onclick: tryPin }, 'Unlock'), msg,
      h('a', { href: '#', onclick: async (e) => {
        e.preventDefault();
        if (!confirmTyped('Forgot your PIN? This erases the copy on this device, including the saved passphrase and sign-ins. Your Google Drive copy and backups stay safe, and you get your records back by entering your passphrase and tapping Sync now.', 'RESET')) return;
        await store.clearAll(); await store.clearSecrets(); location.reload();
      } }, 'Forgot PIN?'));
    document.body.append(box);
    if (st?.bio) bio(); else pin.focus();
  });
  return lockShown;
}

async function lockCard() {
  const c = h('div', { class: 'card' }, h('h2', {}, 'App lock'));
  const out = h('div', { class: 'muted answer' });
  const st = await lock.settings(), bioOk = await AppLock.bioAvailable();
  const p1 = h('input', { type: 'password', inputmode: 'numeric', maxlength: '8', autocomplete: 'off', placeholder: st ? 'New PIN' : 'PIN, 4 to 8 digits' });
  const p2 = h('input', { type: 'password', inputmode: 'numeric', maxlength: '8', autocomplete: 'off', placeholder: 'Same PIN again' });
  const save = h('button', { class: 'btn', onclick: async () => {
    if (!validPin(p1.value)) return (out.textContent = 'Use 4 to 8 digits.');
    if (p1.value !== p2.value) return (out.textContent = 'The two PINs are different.');
    await lock.setPin(p1.value); toast(st ? 'PIN changed' : 'App lock is on'); render();
  } }, st ? 'Change PIN' : 'Turn on app lock');
  c.append(h('p', { class: 'muted' }, st
    ? `On for this device${st.bio ? ', with Face ID / Touch ID' : ''}. The app asks when it opens and after 5 minutes away. Set it on each device you use.`
    : 'Ask for a PIN, or Face ID / Touch ID, each time the app opens on this device. It keeps out someone who picks up your unlocked phone or laptop. Set it on each device.'),
    p1, p2, h('div', { class: 'row', style: 'margin-top:8px' }, save,
      st && bioOk ? h('button', { class: 'btn alt', onclick: async () => {
        try { if (st.bio) { await lock.removeBio(); toast('Face ID / Touch ID is off'); } else { await lock.enrollBio(); toast('Face ID / Touch ID is on'); } render(); }
        catch (e) { out.textContent = 'Face ID / Touch ID was not set up: ' + (e.message || 'cancelled'); }
      } }, st.bio ? 'Turn off Face ID / Touch ID' : 'Use Face ID / Touch ID') : '',
      st ? h('button', { class: 'btn alt', onclick: () => showLock() }, 'Lock now') : '',
      st ? h('button', { class: 'btn alt', onclick: async () => {
        const v = prompt('Enter your current PIN to turn the app lock off'); if (v == null) return;
        const r = await lock.checkPin(v); if (!r.ok) return (out.textContent = r.wait ? `Wait ${r.wait} seconds.` : 'That PIN is not right.');
        await lock.turnOff(); toast('App lock is off'); render();
      } }, 'Turn off') : ''),
    !bioOk ? h('p', { class: 'muted' }, 'Face ID / Touch ID is not offered by this browser, so the PIN is used.') : '', out);
  view.append(c);
}

async function calendarCard() {
  const c = h('div', { class: 'card' }, h('h2', {}, 'Calendar: bring in your meetings'));
  const out = h('div', { class: 'muted answer' });
  const last = await store.meta('lastCalendarImport');
  c.append(h('p', { class: 'muted' }, 'Google calendars come in through Connected accounts above. For any other calendar, import its .ics file here. Importing again updates meetings without duplicates. Last import: ', last ? when(last) : 'never'),
    h('div', { class: 'row' },
      h('button', { class: 'btn alt', onclick: async () => {
        const got = await readFileInput('.ics,text/calendar'); if (!got) return;
        try {
          const r = await importEvents(parseICS(new TextDecoder().decode(got.bytes)), 'file:' + got.file.name);
          out.textContent = `${r.found} meetings found in ${got.file.name}, ${r.saved} new or updated.`;
        } catch (e) { out.textContent = 'Could not read that calendar file: ' + e.message; }
      } }, 'Import a calendar file (.ics)')),
    h('p', { class: 'muted' }, 'Outlook: File > Save Calendar gives an .ics file. Google Calendar: Settings > Import & export > Export.'), out);
  view.append(c);
}

async function accountCard() {
  const c = h('div', { class: 'card' }, h('h2', {}, 'Account and sync'));
  view.append(c);
  if (!cloud) return c.append(h('p', { class: 'muted' }, drive
    ? 'Free version: your records live on each device and keep in step through your own Google Drive (see the card below). No database account is used.'
    : 'Records stay on this device only. Adding your free Google Drive (SETUP.md) keeps your iPhone and laptop in step.'));
  if (!cloud.session) {
    const email = h('input', { type: 'email', placeholder: 'Your email', autocomplete: 'email' });
    const code = h('input', { inputmode: 'numeric', placeholder: '6-digit code from the email', autocomplete: 'one-time-code' });
    c.append(h('label', {}, 'Sign in with a code sent to your email'), email,
      h('div', { class: 'row', style: 'margin-top:8px' }, h('button', { class: 'btn alt', onclick: async () => {
        try { await cloud.sendCode(email.value.trim()); toast('Code sent. Check your email.'); } catch (e) { toast(e.message); } } }, 'Send code')),
      h('label', {}, 'Code'), code,
      h('div', { class: 'row', style: 'margin-top:8px' }, h('button', { class: 'btn', onclick: async () => {
        try { await cloud.verifyCode(email.value.trim(), code.value.trim()); await store.secret('session', cloud.session); toast('Signed in'); scheduleSync(0); render(); }
        catch (e) { toast('That code did not work. ' + e.message); } } }, 'Sign in')));
    return;
  }
  c.append(h('p', {}, 'Signed in as ', h('b', {}, cloud.session.user?.email || 'you'), '. Last sync: ', when(await store.meta('lastSync')) || 'not yet'),
    h('div', { class: 'row' }, h('button', { class: 'btn', onclick: () => scheduleSync(0) }, 'Sync now'),
      h('button', { class: 'btn alt', onclick: async () => { await store.secret('session', null); cloud.session = null; setStatus('Not signed in', 'warn'); render(); } }, 'Sign out')));
}

async function backupCard() {
  const c = h('div', { class: 'card' }, h('h2', {}, 'Google Drive: sync and backup'));
  view.append(c);
  if (!drive) return c.append(h('p', { class: 'muted' }, 'Not set up yet. SETUP.md step 3 explains how to add your Google client ID.'));
  const hasPass = !!(await store.secret('backupPass'));
  const last = await store.meta('lastBackup');
  c.append(h('p', { class: 'muted' }, 'Everything is encrypted on this device with your passphrase before it reaches Drive, in a folder called “Chief of Staff backups”. Use the same passphrase on your iPhone and laptop, and they keep in step through that folder. The app also keeps 30 daily backups plus one a month for 12 months.'),
    h('p', {}, 'Last sync: ', when(await store.meta('lastDriveSync')) || 'never', ' · Last backup: ', last ? when(last) : 'never'));
  if (!hasPass) {
    const p1 = h('input', { type: 'password', autocomplete: 'new-password' }), p2 = h('input', { type: 'password', autocomplete: 'new-password' });
    c.append(h('label', {}, 'Choose a backup passphrase (at least 10 characters). Write it down: without it a backup cannot be opened.'), p1,
      h('label', {}, 'Type it again'), p2, h('div', { class: 'row', style: 'margin-top:8px' }, h('button', { class: 'btn', onclick: async () => {
        if (p1.value.length < 10) return toast('Use at least 10 characters.');
        if (p1.value !== p2.value) return toast('The two passphrases are different.');
        await store.secret('backupPass', p1.value); toast('Passphrase saved on this device only'); render(); } }, 'Save passphrase')));
    return;
  }
  const listBox = h('div', {});
  c.append(h('div', { class: 'row' },
    h('button', { class: 'btn', onclick: async () => {
      try {
        const r = await runSync({ fromTap: true });
        if (r) { toast(`In step: ${r.records} records, ${r.files} files`); if (days(await store.meta('lastBackup')) >= 1) await backupNow().catch(() => {}); }
        render();
      } catch (e) { toast(e.message, 8000); } } }, 'Sync now'),
    h('button', { class: 'btn alt', onclick: async () => { try { await backupNow(); toast('Backup saved to Google Drive'); render(); } catch (e) { toast(e.message); } } }, 'Back up now'),
    h('button', { class: 'btn alt', onclick: async () => {
      try {
        const files = await drive.list();
        listBox.replaceChildren(...files.slice(0, 40).map((f) => h('div', { class: 'item' }, h('span', {}, f.name),
          h('button', { class: 'btn alt', onclick: () => restoreFromDrive(f) }, 'Restore'))));
        if (!files.length) listBox.textContent = 'No backups yet.';
      } catch (e) { toast(e.message); } } }, 'Show backups'),
    h('button', { class: 'btn alt', onclick: async () => { await store.secret('backupPass', null); render(); } }, 'Change passphrase')), listBox);
}

async function snapshot() {
  const records = (await store.allRecords()).map(clean);
  const files = (await store.allFiles()).map((f) => ({ path: f.path, bytes: f.bytes, mime: f.mime }));
  return { records, files };
}

async function backupNow() {
  const pass = await store.secret('backupPass');
  if (!pass) throw new Error('Set a backup passphrase first');
  const { records, files } = await snapshot();
  const bytes = await buildEncryptedBackup(records, files, pass, { by: 'Chief of Staff app (Drive backup)' });
  await drive.upload(backupName(), bytes);
  await drive.prune();
  await store.meta('lastBackup', new Date().toISOString());
}

async function maybeAutoBackup() {
  if (!drive || !(await store.secret('backupPass'))) return;
  if (days(await store.meta('lastBackup')) < 1) return;
  setTimeout(() => driveToken.hasToken() && backupNow().then(() => toast('Daily backup saved to Google Drive')).catch(() => {}), 8000);
}

async function restoreFromDrive(f) {
  try {
    const bytes = await drive.download(f.id);
    const pass = (await store.secret('backupPass')) || prompt('Passphrase for this backup');
    await importBytes(bytes, pass, f.name);
  } catch (e) { toast(e.message, 6000); }
}

async function importBytes(bytes, passphrase, label) {
  const { records, files, report } = await parseImport(bytes, { passphrase, device });
  const msg = `${label}\n\n${report.records} records and ${report.verified} of ${report.listed} files checked against their fingerprints.` +
    (report.missing.length ? `\nMissing: ${report.missing.length}` : '') + (report.changed.length ? `\nChanged or damaged: ${report.changed.length}` : '');
  if (!report.ok && !confirm(msg + '\n\nSome files did not check out. Import only the parts that did?')) return;
  const mode = prompt(msg + '\n\nType MERGE to add these to what is on this device (newer versions win),\nor REPLACE to make this device match the backup exactly.');
  if (!mode) return;
  if (mode.trim().toUpperCase() === 'REPLACE') {
    if (!confirmTyped('Replacing removes every record on this device that is not in the backup. Export first if unsure.', 'REPLACE')) return;
    const current = await store.allRecords();
    const keep = new Set(records.map((r) => r.id));
    const removed = current.filter((r) => !keep.has(r.id) && !r.deleted).map((r) => tombstone(r, device));
    // Restored records get a fresh timestamp so they also win on your other devices.
    const now = new Date().toISOString();
    await store.putRecords([...removed, ...records.map((r) => ({ ...r, updated_at: now, device }))]);
  } else if (mode.trim().toUpperCase() === 'MERGE') {
    const local = new Map((await store.allRecords()).map((r) => [r.id, r]));
    await store.putRecords(mergeInto(local, records));
  } else return toast('Nothing changed.');
  for (const f of files) await store.putFile(f.path, f.bytes, f.mime);
  await linkArchiveFiles(files);
  toast(`Imported ${records.length} records and ${files.length} files`); render();
}

/** Files from the laptop archive that no document points to get a document record, so they show up. */
async function linkArchiveFiles(files) {
  const docs = await store.live('documents');
  const pointed = new Set(docs.map((d) => d.data.file_path).filter(Boolean));
  const add = files.filter((f) => !pointed.has(f.path)).map((f) =>
    makeRecord('documents', { title: f.path.split('/').pop(), kind: f.path.split('/').slice(1, -1).join('/') || 'file', file_path: f.path, mime: f.mime }, device));
  await store.putRecords(add);
}

async function archiveCard() {
  const c = h('div', { class: 'card' }, h('h2', {}, 'Laptop archive (full export and import)'));
  view.append(c);
  const last = await store.meta('lastExport');
  c.append(h('p', { class: 'muted' }, 'A zip of every record (records.json) and every document, with a fingerprint of each file. No passwords, sign-ins or API keys are included. Last export: ', last ? last.slice(0, 10) : 'never'),
    h('div', { class: 'row' },
      h('button', { class: 'btn', onclick: async () => {
        const { records, files } = await snapshot();
        download(await buildExport(records, files), `cos-export-${today()}.zip`);
        await store.meta('lastExport', new Date().toISOString()); toast('Export downloaded');
      } }, 'Download full export'),
      h('button', { class: 'btn alt', onclick: async () => {
        const pass = prompt('Passphrase to encrypt this copy (at least 10 characters)'); if (!pass) return;
        try { const { records, files } = await snapshot(); download(await buildEncryptedBackup(records, files, pass), `cos-export-${today()}.cosenc`, 'application/octet-stream');
          await store.meta('lastExport', new Date().toISOString()); } catch (e) { toast(e.message); }
      } }, 'Download encrypted copy'),
      h('button', { class: 'btn alt', onclick: async () => {
        const got = await readFileInput('.zip,.json,.cosenc'); if (!got) return;
        try {
          let pass;
          if (got.file.name.endsWith('.cosenc')) pass = prompt('Passphrase for this backup');
          await importBytes(got.bytes, pass, got.file.name);
        } catch (e) { toast(e.message, 6000); }
      } }, 'Import a file')));
}

async function aiCard() {
  const cfg = (await store.secret('ai')) || { kind: 'none' };
  const c = h('div', { class: 'card' }, h('h2', {}, 'AI provider'));
  const kind = h('select', {}, [['none', 'None (records only)'], ['openai', 'OpenAI or any OpenAI-compatible service'], ['anthropic', 'Anthropic']]
    .map(([v, l]) => h('option', { value: v, selected: v === cfg.kind }, l)));
  const baseUrl = h('input', { value: cfg.baseUrl || 'https://api.openai.com/v1' });
  const model = h('input', { value: cfg.model || '', placeholder: 'Model name, from your provider' });
  const key = h('input', { type: 'password', value: cfg.apiKey || '', placeholder: 'API key', autocomplete: 'off' });
  c.append(h('p', { class: 'muted' }, 'The AI only reads your records and suggests. It cannot send, delete or pay. Your key stays on this device and is never exported, synced or backed up, so enter it once on each device.'),
    h('label', {}, 'Provider'), kind, h('label', {}, 'Service address (OpenAI-compatible only)'), baseUrl, h('label', {}, 'Model'), model, h('label', {}, 'API key'), key,
    h('div', { class: 'row', style: 'margin-top:8px' },
      h('button', { class: 'btn', onclick: async () => { await store.secret('ai', { kind: kind.value, baseUrl: baseUrl.value.trim(), model: model.value.trim(), apiKey: key.value.trim() }); toast('Saved on this device'); } }, 'Save'),
      h('button', { class: 'btn alt', onclick: async () => {
        const p = makeProvider({ kind: kind.value, baseUrl: baseUrl.value.trim(), model: model.value.trim(), apiKey: key.value.trim() });
        try { const t = await p.complete({ system: 'Reply with the word OK.', messages: [{ role: 'user', content: 'Test' }] }); toast('Provider answered: ' + t.slice(0, 40)); }
        catch (e) { toast(e.message); } } }, 'Test')));
  view.append(c);
}

async function restoreTestCard() {
  const c = h('div', { class: 'card' }, h('h2', {}, 'Restore test'));
  const out = h('div', { class: 'answer muted' });
  c.append(h('p', { class: 'muted' }, 'Builds a full encrypted backup in memory, opens it again, and checks that every record and every file comes back identical. Nothing on this device changes.'),
    h('button', { class: 'btn alt', onclick: async () => {
      out.textContent = 'Running…';
      try {
        const { records, files } = await snapshot();
        const live = records.filter((r) => !r.deleted);
        const pass = crypto.randomUUID();
        const back = await parseImport(await buildEncryptedBackup(records, files, pass), { passphrase: pass });
        const byId = new Map(back.records.map((r) => [r.id, r]));
        const recOk = live.every((r) => JSON.stringify(byId.get(r.id)?.data) === JSON.stringify(r.data)) && back.records.length === live.length;
        const ok = recOk && back.report.ok && back.files.length === files.length;
        out.className = 'answer ' + (ok ? 'good' : 'bad');
        out.textContent = `${ok ? 'Passed' : 'Failed'}: ${back.records.length} of ${live.length} records and ${back.files.length} of ${files.length} files came back identical.`;
        await store.meta('lastRestoreTest', { at: new Date().toISOString(), ok });
      } catch (e) { out.className = 'answer bad'; out.textContent = 'Failed: ' + e.message; }
    } }, 'Run restore test'), out);
  view.append(c);
}

function deviceCard() {
  view.append(h('div', { class: 'card' }, h('h2', {}, 'This device'),
    h('p', { class: 'muted' }, 'Erasing this device copy is for testing a restore, or before you give the device away. Your cloud copy, Drive backups and exports are not touched.'),
    h('button', { class: 'btn danger', onclick: async () => {
      if (!confirmTyped('Erase every record and file stored on this device?', 'ERASE')) return;
      await store.clearAll(); toast('This device copy is erased'); render();
    } }, 'Erase this device copy')));
}

start();
