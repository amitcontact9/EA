// The AI layer sits behind one small interface, so the provider can be changed without touching records.
// Records never depend on the AI: with no provider (or an outage) every record and document still works.
//
// Provider interface:  { id, label, async complete({ system, messages }) -> string }
// The API key is kept only on this device (secrets store) and is never exported, synced or backed up.

export class NoProvider {
  id = 'none'; label = 'No AI (records only)';
  async complete() { throw new Error('No AI provider is set up. Your records still work; add a provider in Settings.'); }
}

/** Any provider with an OpenAI-style chat completions API (OpenAI, and many others). */
export class OpenAICompatible {
  constructor({ apiKey, model, baseUrl = 'https://api.openai.com/v1', fetchFn = globalThis.fetch.bind(globalThis) }) {
    Object.assign(this, { apiKey, model, baseUrl: baseUrl.replace(/\/$/, ''), fetch: fetchFn });
    this.id = 'openai'; this.label = 'OpenAI-compatible';
  }
  async complete({ system, messages }) {
    const res = await this.fetch(this.baseUrl + '/chat/completions', { method: 'POST',
      headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + this.apiKey },
      body: JSON.stringify({ model: this.model, messages: [{ role: 'system', content: system }, ...messages] }) });
    if (!res.ok) throw new Error(`AI provider error ${res.status}`);
    const j = await res.json();
    return j.choices?.[0]?.message?.content ?? '';
  }
}

/** Anthropic's Messages API. */
export class AnthropicMessages {
  constructor({ apiKey, model, fetchFn = globalThis.fetch.bind(globalThis) }) {
    Object.assign(this, { apiKey, model, fetch: fetchFn }); this.id = 'anthropic'; this.label = 'Anthropic';
  }
  async complete({ system, messages }) {
    const res = await this.fetch('https://api.anthropic.com/v1/messages', { method: 'POST',
      headers: { 'Content-Type': 'application/json', 'x-api-key': this.apiKey, 'anthropic-version': '2023-06-01',
        'anthropic-dangerous-direct-browser-access': 'true' },
      body: JSON.stringify({ model: this.model, max_tokens: 2000, system, messages }) });
    if (!res.ok) throw new Error(`AI provider error ${res.status}`);
    const j = await res.json();
    return (j.content || []).filter((b) => b.type === 'text').map((b) => b.text).join('\n');
  }
}

export function makeProvider(cfg, fetchFn) {
  if (!cfg || !cfg.kind || cfg.kind === 'none' || !cfg.apiKey) return new NoProvider();
  if (cfg.kind === 'anthropic') return new AnthropicMessages({ ...cfg, fetchFn });
  return new OpenAICompatible({ ...cfg, fetchFn });
}

export const SYSTEM_PROMPT = `You are the user's Chief of Staff inside their own app.
Answer from the records given to you; say plainly when something is not in them, and never invent figures.
Write in plain, short sentences.
If you suggest changes to their records, do not claim they are done. Put them at the end in one fenced block:
\`\`\`proposals
[{"action":"create","collection":"tasks","data":{"title":"...","due":"YYYY-MM-DD"}},
 {"action":"update","id":"<record id>","data":{"status":"Done"}}]
\`\`\`
Allowed actions: create, update. Collections: tasks, meetings, actions, pipeline, team, decisions, notes.
The user approves each proposal before anything changes. You cannot send messages, delete records or spend money.`;

/** Builds a compact context from records (newest first, capped). */
export function buildContext(records, limit = 60000) {
  const live = records.filter((r) => !r.deleted).sort((a, b) => (a.updated_at < b.updated_at ? 1 : -1));
  let out = '';
  for (const r of live) {
    const line = JSON.stringify({ id: r.id, c: r.collection, ...r.data }) + '\n';
    if (out.length + line.length > limit) break;
    out += line;
  }
  return out;
}

const ALLOWED = new Set(['tasks', 'meetings', 'actions', 'pipeline', 'team', 'decisions', 'notes']);
/** Pulls proposals out of a reply. Anything malformed or not allowed is dropped. */
export function parseProposals(text) {
  const m = text.match(/```proposals\s*([\s\S]*?)```/);
  const answer = text.replace(/```proposals[\s\S]*?```/, '').trim();
  if (!m) return { answer, proposals: [] };
  let list = [];
  try { list = JSON.parse(m[1]); } catch { return { answer, proposals: [] }; }
  const proposals = (Array.isArray(list) ? list : []).filter((p) =>
    p && typeof p.data === 'object' && p.data &&
    ((p.action === 'create' && ALLOWED.has(p.collection)) || (p.action === 'update' && typeof p.id === 'string')));
  return { answer, proposals };
}

export async function ask(provider, records, question, history = []) {
  const system = SYSTEM_PROMPT + '\n\nToday: ' + new Date().toISOString().slice(0, 10) + '\n\nRecords (JSON lines):\n' + buildContext(records);
  const text = await provider.complete({ system, messages: [...history, { role: 'user', content: question }] });
  return parseProposals(text);
}
