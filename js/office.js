// Reads Excel (.xlsx) and Word (.docx) files on the device, with no outside service and no extra code to download.
// Both formats are zip files of XML, so the app's own zip reader opens them.
import { readZip } from './zip.js';

const dec = new TextDecoder();
const ent = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16))).replace(/&amp;/g, '&');
const texts = (xml) => [...xml.matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)].map((m) => ent(m[1])).join('');
const colIndex = (ref) => { const l = ref.match(/^[A-Z]+/)[0]; let n = 0; for (const c of l) n = n * 26 + c.charCodeAt(0) - 64; return n - 1; };

/** .xlsx -> [{ name, rows: [[value, ...], ...] }]  Values are numbers or text. */
export async function readXlsx(bytes) {
  const files = new Map((await readZip(bytes)).map((e) => [e.name, e.data]));
  const get = (p) => (files.has(p) ? dec.decode(files.get(p)) : '');
  const shared = [...get('xl/sharedStrings.xml').matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => texts(m[1]));
  const rels = new Map([...get('xl/_rels/workbook.xml.rels').matchAll(/<Relationship\b[^>]*>/g)].map((m) => {
    const id = (m[0].match(/Id="([^"]+)"/) || [])[1], t = (m[0].match(/Target="([^"]+)"/) || [])[1] || '';
    return [id, t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '')];
  }));
  const sheets = [];
  for (const m of get('xl/workbook.xml').matchAll(/<sheet\b[^>]*>/g)) {
    const name = ent((m[0].match(/name="([^"]*)"/) || [])[1] || 'Sheet');
    const rid = (m[0].match(/r:id="([^"]+)"/) || [])[1];
    const xml = get(rels.get(rid) || '');
    const rows = [];
    for (const rm of xml.matchAll(/<row\b[^>]*?(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const r = Number((rm[0].match(/\br="(\d+)"/) || [])[1]) - 1;
      const row = [];
      for (const cm of (rm[1] || '').matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const attrs = cm[1], body = cm[2] || '';
        const ref = (attrs.match(/\br="([A-Z]+\d+)"/) || [])[1];
        const t = (attrs.match(/\bt="(\w+)"/) || [])[1];
        const v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        let val;
        if (t === 's') val = shared[Number(v)];
        else if (t === 'inlineStr') val = texts(body);
        else if (t === 'str' || t === 'e') val = v == null ? '' : ent(v);
        else if (t === 'b') val = v === '1';
        else if (v != null && v !== '') val = Number(v);
        if (val === undefined || val === '') continue;
        row[ref ? colIndex(ref) : row.length] = val;
      }
      if (row.length) rows[r >= 0 ? r : rows.length] = row;
    }
    sheets.push({ name, rows: Array.from(rows, (r) => r || []) });
  }
  return sheets;
}

/** .docx -> plain text, one paragraph per line. */
export async function readDocx(bytes) {
  const files = new Map((await readZip(bytes)).map((e) => [e.name, e.data]));
  const xml = files.has('word/document.xml') ? dec.decode(files.get('word/document.xml')) : '';
  return xml.split(/<\/w:p>/).map((p) => texts(p.replace(/<w:tab\/>/g, '<w:t>\t</w:t>'))).join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/** Sheets -> readable text (for search and for the AI), capped. */
export function sheetsToText(sheets, limit = 20000) {
  let out = '';
  for (const s of sheets) {
    out += `# ${s.name}\n`;
    for (const r of s.rows) { if (r.some((v) => v !== undefined && v !== '')) out += r.map((v) => (v ?? '')).join(' | ') + '\n'; if (out.length > limit) return out.slice(0, limit); }
  }
  return out;
}

const num = (v) => (typeof v === 'number' ? v : typeof v === 'string' && /^[\s₹$€£]*-?[\d,]+(\.\d+)?\s*(cr|crore|lakh|lacs?|mn|m|k)?\s*$/i.test(v) ? Number(v.replace(/[^\d.-]/g, '')) : null);
const LABELS = {
  sales_today: /(today'?s?\s+sales|sales\s+(for\s+)?today|day'?s?\s+sales|sales\s*\(\s*today\s*\)|daily\s+sales|invoiced?\s+today|billed\s+today)/i,
  sales_mtd: /(sales\s+(this\s+)?month|month\s*to\s*date|\bmtd\b)/i,
  expected: /(expected|forecast|projected|anticipated|outlook|estimate)/i,
  pending_orders: /(pending|open|outstanding|unexecuted|backlog).*(orders?).*(count|no\.?|number|#)|(no\.?|number|count)\s+of\s+(pending|open)\s+orders/i,
  pending_value: /(pending|open|outstanding|unexecuted|backlog|order\s*book)/i,
};
const excelDate = (n) => (n > 30000 && n < 80000 ? new Date(Math.round((n - 25569) * 864e5)).toISOString().slice(0, 10) : null);

/**
 * Finds sales figures in a workbook. Two layouts are understood:
 *  - a summary with labels ("Sales today", "Expected sales", "Pending orders") and a number beside or under each
 *  - an order list with a status column and a value column (pending rows are counted and added up)
 * Returns the figures and, for each, where it was found, so you can check before saving.
 */
export function extractSales(sheets, todayIso = new Date().toISOString().slice(0, 10)) {
  const found = {}, where = {};
  const set = (k, v, w) => { if (found[k] == null && v != null) { found[k] = v; where[k] = w; } };
  // Labels are read only above an order list, so a status like "Open" in the list isn't taken for a label.
  function labels(s, stopRow) {
    s.rows.forEach((row, ri) => ri < stopRow && row.forEach((cell, ci) => {
      if (typeof cell !== 'string' || cell.length > 60) return;
      const right = row.slice(ci + 1).map(num).find((x) => x != null);
      const below = num(s.rows[ri + 1]?.[ci]);
      const value = right ?? below;
      if (value == null) return;
      const at = `${s.name}, "${cell.trim()}"`;
      if (LABELS.sales_today.test(cell)) set('sales_today', value, at);
      else if (LABELS.sales_mtd.test(cell)) set('sales_mtd', value, at);
      else if (LABELS.pending_orders.test(cell)) set('pending_orders', value, at);
      else if (LABELS.expected.test(cell)) set('expected', value, at);
      else if (LABELS.pending_value.test(cell)) set('pending_value', value, at);
      if (/^\s*(date|as\s+on|as\s+of|report\s+date)\s*:?\s*$/i.test(cell)) {
        const d = row.slice(ci + 1).find((x) => x != null);
        set('date', typeof d === 'number' ? excelDate(d) : (String(d).match(/\d{4}-\d{2}-\d{2}/) || [])[0] || null, `${s.name}, "${cell.trim()}"`);
      }
    }));
  }
  for (const s of sheets) {
    let tableFrom = Infinity;
    // order list
    const hi = s.rows.findIndex((r) => r.filter((v) => typeof v === 'string').length >= 3);
    if (hi < 0) { labels(s, Infinity); continue; }
    const head = s.rows[hi].map((v) => (typeof v === 'string' ? v.toLowerCase() : ''));
    const statusC = head.findIndex((h) => /status|stage/.test(h));
    const valueC = head.findIndex((h) => /value|amount|total|net|\binr\b|\busd\b|₹|crore|lakh/.test(h));
    const dateC = head.findIndex((h) => /invoice\s*date|dispatch\s*date|billing\s*date|^date$/.test(h));
    if (statusC < 0 || valueC < 0) { labels(s, Infinity); continue; }
    let pc = 0, pv = 0, ev = 0, tv = 0, any = false;
    for (const r of s.rows.slice(hi + 1)) {
      const st = String(r[statusC] ?? '').toLowerCase(), v = num(r[valueC]) || 0;
      if (!st) continue; any = true;
      if (/pending|open|confirmed|in\s*process|in\s*progress|backlog|not\s+(yet\s+)?(dispatched|invoiced|billed|shipped)|to\s+be\s+(dispatched|invoiced)/.test(st)) { pc++; pv += v; }
      else if (/expected|forecast|tentative|pipeline|likely/.test(st)) ev += v;
      else if (/invoiced|dispatched|billed|shipped|delivered|sold/.test(st)) {
        const d = r[dateC]; const iso = typeof d === 'number' ? excelDate(d) : (String(d ?? '').match(/\d{4}-\d{2}-\d{2}/) || [])[0];
        if (iso === todayIso) tv += v;
      }
    }
    if (!any) { labels(s, Infinity); continue; }
    tableFrom = hi;
    const at = `${s.name}, order list ("${s.rows[hi][statusC]}" and "${s.rows[hi][valueC]}" columns)`;
    set('pending_orders', pc, at); set('pending_value', Math.round(pv * 100) / 100, at);
    if (ev) set('expected', Math.round(ev * 100) / 100, at);
    if (tv && dateC >= 0) set('sales_today', Math.round(tv * 100) / 100, at + ', rows dated today');
    labels(s, tableFrom);
  }
  return { figures: found, where };
}
