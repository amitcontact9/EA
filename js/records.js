// The record model. Every record: { id, collection, data, created_at, updated_at, deleted, device }.
// Conflicts between devices are settled per record: the later updated_at wins (ties: device id order).

export const COLLECTIONS = {
  sales: { label: 'Business', title: 'date', fields: [
    ['date', 'date', 'Date'], ['sales_today', 'number', 'Sales today'], ['sales_mtd', 'number', 'Sales this month'],
    ['expected', 'number', 'Expected sales'], ['pending_orders', 'number', 'Pending orders (count)'],
    ['pending_value', 'number', 'Pending orders (value)'], ['unit', 'text', 'Unit, e.g. ₹ Cr'],
    ['source', 'text', 'From file'], ['notes', 'textarea', 'Notes']] },
  tasks: { label: 'Tasks', title: 'title', fields: [
    ['title', 'text', 'Task'], ['due', 'date', 'Due'], ['priority', 'select:High,Medium,Low', 'Priority'],
    ['status', 'select:Open,Waiting,Done', 'Status'], ['notes', 'textarea', 'Notes']] },
  meetings: { label: 'Meetings', title: 'title', fields: [
    ['title', 'text', 'Meeting'], ['date', 'datetime-local', 'When'], ['with', 'text', 'With'],
    ['agenda', 'textarea', 'Agenda'], ['notes', 'textarea', 'Notes'], ['mom', 'textarea', 'Minutes (MoM)']] },
  actions: { label: 'Actions', title: 'title', fields: [
    ['title', 'text', 'Action'], ['owner', 'text', 'Owner'], ['due', 'date', 'Due'],
    ['status', 'select:Open,Done', 'Status'], ['meeting', 'text', 'From meeting']] },
  pipeline: { label: 'Pipeline', title: 'customer', fields: [
    ['customer', 'text', 'Customer'], ['country', 'text', 'Country'], ['molecule', 'text', 'Molecule'],
    ['stage', 'select:Lead,Contacted,Sample,Quoted,Qualified,Negotiation,Won,Lost', 'Stage'],
    ['potential_cr', 'number', 'Potential (₹ Cr)'], ['probability', 'number', 'Probability %'],
    ['next_action', 'text', 'Next action'], ['next_date', 'date', 'Next date']] },
  team: { label: 'Team', title: 'name', fields: [
    ['name', 'text', 'Name'], ['role', 'text', 'Role'], ['last_report', 'date', 'Last report received'],
    ['notes', 'textarea', 'Notes']] },
  decisions: { label: 'Decisions', title: 'title', fields: [
    ['title', 'text', 'Decision'], ['date', 'date', 'Date'], ['decision', 'textarea', 'What was decided'],
    ['reason', 'textarea', 'Why']] },
  notes: { label: 'Notes', title: 'title', fields: [
    ['title', 'text', 'Title'], ['body', 'textarea', 'Note'], ['tags', 'text', 'Tags']] },
  preferences: { label: 'Preferences', title: 'text', fields: [['text', 'textarea', 'How you want things done']] },
  emails: { label: 'Email', title: 'subject', fields: [
    ['subject', 'text', 'Subject'], ['from', 'text', 'From'], ['date', 'datetime-local', 'Received'],
    ['account', 'text', 'Account'], ['flag', 'text', 'Flag'], ['preview', 'textarea', 'Preview'],
    ['link', 'url', 'Open in Gmail'], ['notes', 'textarea', 'Your notes']] },
  connections: { label: 'Accounts', hidden: true, title: 'email', fields: [
    ['email', 'text', 'Account'], ['kind', 'text', 'Kind'], ['calendar', 'checkbox', 'Calendar'],
    ['mail', 'checkbox', 'Mail'], ['files', 'checkbox', 'Files']] },
  documents: { label: 'Documents', title: 'title', fields: [
    ['title', 'text', 'Title'], ['kind', 'text', 'Kind'], ['source_url', 'url', 'Original link'],
    ['notes', 'textarea', 'Notes']] },
};
export const RESERVED = new Set(['id', 'created_at', 'updated_at', 'deleted']);

export function newId() {
  return (globalThis.crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
}

export function makeRecord(collection, data, device, now = new Date().toISOString()) {
  if (!COLLECTIONS[collection]) throw new Error('Unknown collection ' + collection);
  return { id: newId(), collection, data: { ...data }, created_at: now, updated_at: now, deleted: false, device };
}

export function touch(rec, changes, device, now = new Date().toISOString()) {
  return { ...rec, data: { ...rec.data, ...changes }, updated_at: now, device };
}

export function tombstone(rec, device, now = new Date().toISOString()) {
  return { ...rec, deleted: true, updated_at: now, device };
}

/** Which of two versions of the same record wins. */
export function newer(a, b) {
  if (!a) return b;
  if (!b) return a;
  if (a.updated_at !== b.updated_at) return a.updated_at > b.updated_at ? a : b;
  return (a.device || '') >= (b.device || '') ? a : b;
}

/** Merge incoming records into a map of local ones. Returns the records that changed locally. */
export function mergeInto(localById, incoming) {
  const changed = [];
  for (const r of incoming) {
    const cur = localById.get(r.id);
    const win = newer(cur, r);
    if (win !== cur) { localById.set(r.id, win); changed.push(win); }
  }
  return changed;
}
