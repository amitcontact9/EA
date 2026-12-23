// Bring meetings in from a calendar. Two ways, both free:
//  1. a calendar file (.ics) exported from Outlook, Google Calendar or Apple Calendar
//  2. Google Calendar directly (needs the Google Calendar API turned on in your Google project)
// Each event becomes a Meeting record with a fixed id, so importing again updates instead of duplicating.
import { makeRecord, touch } from './records.js';

const pad = (n) => String(n).padStart(2, '0');
/** Date -> 'YYYY-MM-DDTHH:mm' in this device's time zone (the format of the app's date fields). */
export function localStamp(d) {
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

function unfold(text) { return text.replace(/\r\n/g, '\n').replace(/\n[ \t]/g, ''); }
function unescapeIcs(v) { return v.replace(/\\n/gi, '\n').replace(/\\,/g, ',').replace(/\\;/g, ';').replace(/\\\\/g, '\\'); }

/** ICS date value -> local stamp. Handles UTC (Z), floating/TZID local times, and all-day dates. */
export function icsDate(value, params = '') {
  const m = value.match(/^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})?(Z)?)?$/);
  if (!m) return '';
  const [, y, mo, d, hh, mi, , z] = m;
  if (!hh) return `${y}-${mo}-${d}T00:00`;
  if (z) return localStamp(new Date(Date.UTC(+y, +mo - 1, +d, +hh, +mi)));
  return `${y}-${mo}-${d}T${hh}:${mi}`; // time as written in the event's own zone
}

export function parseICS(text) {
  const events = [];
  let cur = null;
  for (const line of unfold(text).split('\n')) {
    if (line === 'BEGIN:VEVENT') { cur = { attendees: [] }; continue; }
    if (line === 'END:VEVENT') { if (cur && cur.start) events.push(cur); cur = null; continue; }
    if (!cur) continue;
    const i = line.indexOf(':'); if (i < 0) continue;
    const [name, ...params] = line.slice(0, i).split(';');
    const value = line.slice(i + 1);
    switch (name.toUpperCase()) {
      case 'UID': cur.uid = value; break;
      case 'SUMMARY': cur.summary = unescapeIcs(value); break;
      case 'DTSTART': cur.start = icsDate(value, params.join(';')); break;
      case 'DTEND': cur.end = icsDate(value, params.join(';')); break;
      case 'LOCATION': cur.location = unescapeIcs(value); break;
      case 'DESCRIPTION': cur.description = unescapeIcs(value); break;
      case 'RRULE': cur.recurring = true; break;
      case 'STATUS': cur.status = value; break;
      case 'ATTENDEE': {
        const cn = params.find((p) => /^CN=/i.test(p));
        cur.attendees.push(cn ? cn.slice(3).replace(/^"|"$/g, '') : value.replace(/^mailto:/i, ''));
        break;
      }
      default:
    }
  }
  return events.filter((e) => e.status !== 'CANCELLED');
}

function hashId(s) { let h = 0; for (const c of s) h = (h * 31 + c.charCodeAt(0)) | 0; return (h >>> 0).toString(36); }

/** Events -> meeting records to save (new ones, plus changed existing ones). */
export function eventsToMeetings(events, existingById, device, source) {
  const out = [];
  for (const e of events) {
    const id = 'cal-' + hashId((source || '') + '|' + (e.uid || e.summary) + '|' + e.start);
    const data = {
      title: e.summary || '(no title)', date: e.start, with: (e.attendees || []).join(', '),
      agenda: [e.location ? 'Where: ' + e.location : '', e.recurring ? 'Repeating meeting (first date shown)' : '',
        (e.description || '').trim().slice(0, 1500)].filter(Boolean).join('\n'),
      calendar: e.calendar || source || 'calendar',
    };
    const cur = existingById.get(id);
    if (!cur) { const r = makeRecord('meetings', data, device); r.id = id; out.push(r); continue; }
    const changed = ['title', 'date', 'with', 'agenda'].some((k) => (cur.data[k] || '') !== (data[k] || ''));
    if (changed || cur.deleted) out.push({ ...touch(cur, data, device), deleted: false });
  }
  return out;
}

/**
 * Google Calendar -> events, from every calendar shown in that Google account (yours, shared, subscribed),
 * between two dates, with repeating meetings expanded. Returns { account, calendars, events }.
 */
export async function fetchGoogleCalendar(token, { from, to, fetchFn = globalThis.fetch.bind(globalThis) }) {
  const get = async (url) => {
    const res = await fetchFn(url, { headers: { Authorization: 'Bearer ' + token } });
    if (res.status === 403) throw new Error('Google Calendar is not turned on for your Google project yet (Google Calendar API), or this account is not on its test-user list.');
    if (!res.ok) throw new Error('Google Calendar error ' + res.status);
    return res.json();
  };
  const list = await get('https://www.googleapis.com/calendar/v3/users/me/calendarList?minAccessRole=reader&maxResults=250');
  const cals = (list.items || []).filter((c) => c.selected !== false && !c.hidden && !/#holiday@|#contacts@|#weeknum@/.test(c.id));
  const account = (list.items || []).find((c) => c.primary)?.id || '';
  const events = [];
  for (const cal of cals) {
    let pageToken = '';
    do {
      const q = new URLSearchParams({ timeMin: from.toISOString(), timeMax: to.toISOString(), singleEvents: 'true',
        orderBy: 'startTime', maxResults: '250', ...(pageToken ? { pageToken } : {}) });
      const j = await get(`https://www.googleapis.com/calendar/v3/calendars/${encodeURIComponent(cal.id)}/events?` + q);
      for (const it of j.items || []) {
        if (it.status === 'cancelled') continue;
        const start = it.start?.dateTime ? localStamp(new Date(it.start.dateTime)) : (it.start?.date ? it.start.date + 'T00:00' : '');
        if (!start) continue;
        events.push({ uid: it.id, key: it.iCalUID || it.id, summary: it.summary, start, location: it.location, description: it.description,
          attendees: (it.attendees || []).filter((a) => !a.self).map((a) => a.displayName || a.email), calendar: cal.summary || cal.id });
      }
      pageToken = j.nextPageToken || '';
    } while (pageToken);
  }
  // the same meeting can sit in two calendars: keep one
  const seen = new Set();
  return { account, calendars: cals.map((c) => c.summary || c.id), events: events.filter((e) => (seen.has(e.key + e.start) ? false : seen.add(e.key + e.start))) };
}
