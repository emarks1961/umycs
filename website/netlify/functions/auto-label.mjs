// Every 15 minutes (just before the email logger, technical-cases and email-enquiries): Claude reads new incoming
// emails in MAILBOXES and sets the Outlook categories Technical, Enquiry and/or Private itself (Eric's choice:
// apply directly). Those categories then start the existing automations. Emails that already have a category
// (set by a person) and mail from our own domain are left alone. Each checked email gets a hidden marker, so it is
// checked once; up to AUTO_LABEL_BATCH (default 8) emails go to Claude in one call per run.
//
// Environment variables: MAILBOXES, MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET (Graph app with Mail.ReadWrite),
// ANTHROPIC_API_KEY; optional AUTO_LABEL=0 (off), AUTO_LABEL_LOOKBACK_HOURS (default 2), AUTO_LABEL_BATCH,
// OWN_DOMAINS (default umycs.com) and DRY_RUN=1 (log only).

import Anthropic from '@anthropic-ai/sdk';
import { LABEL_SCHEMA, LABEL_SYSTEM, labelPrompt, shouldCheck, parseLabels, MARKER_ID } from '../lib/auto-label.mjs';

export const config = { schedule: '2,17,32,47 * * * *' };

const env = (k, d) => process.env[k] ?? d;
const GRAPH = 'https://graph.microsoft.com/v1.0';

async function json(res, what) {
  const text = await res.text();
  if (!res.ok) throw new Error(`${what}: HTTP ${res.status} ${text.slice(0, 300)}`);
  return text ? JSON.parse(text) : {};
}

async function graphToken() {
  const body = new URLSearchParams({
    client_id: env('MS_CLIENT_ID'), client_secret: env('MS_CLIENT_SECRET'),
    scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials',
  });
  return (await json(await fetch(`https://login.microsoftonline.com/${env('MS_TENANT_ID')}/oauth2/v2.0/token`, { method: 'POST', body }), 'Graph token')).access_token;
}

async function classify(emails) {
  const client = new Anthropic({ timeout: 9_000, maxRetries: 0 });
  const res = await client.beta.messages.create({
    model: 'claude-opus-5-5',
    max_tokens: 1500,
    output_config: { effort: 'low', format: { type: 'json_schema', schema: LABEL_SCHEMA } },
    betas: ['server-side-fallback-2026-07-01'],
    fallbacks: 'default',
    system: LABEL_SYSTEM,
    messages: [{ role: 'user', content: labelPrompt(emails) }],
  });
  if (res.stop_reason === 'refusal' || res.stop_reason === 'max_tokens') throw new Error(`Claude stopped: ${res.stop_reason}`);
  return JSON.parse(res.content.filter((b) => b.type === 'text').map((b) => b.text).join(''));
}

export default async () => {
  const started = Date.now();
  if (env('AUTO_LABEL') === '0') return;
  const dry = env('DRY_RUN') === '1';
  const mailboxes = env('MAILBOXES', '').split(',').map((s) => s.trim()).filter(Boolean);
  if (!mailboxes.length || !env('ANTHROPIC_API_KEY')) { console.log('auto-label: MAILBOXES or ANTHROPIC_API_KEY not set'); return; }
  const own = env('OWN_DOMAINS', 'umycs.com').split(',').map((s) => s.trim().toLowerCase()).filter(Boolean);
  const batch = Number(env('AUTO_LABEL_BATCH', 8));
  const since = new Date(Date.now() - Number(env('AUTO_LABEL_LOOKBACK_HOURS', 2)) * 36e5).toISOString().replace(/\.\d+Z$/, 'Z');
  const token = await graphToken();
  const auth = { Authorization: `Bearer ${token}`, Prefer: 'outlook.body-content-type="text"' };
  const sel = 'id,subject,from,receivedDateTime,categories,body,isDraft';
  const expand = `singleValueExtendedProperties($filter=id eq '${MARKER_ID}')`;

  const lists = await Promise.all(mailboxes.map(async (mb) => {
    try {
      const url = `${GRAPH}/users/${encodeURIComponent(mb)}/mailFolders/inbox/messages?$filter=receivedDateTime ge ${since}&$orderby=receivedDateTime asc&$select=${sel}&$expand=${encodeURIComponent(expand)}&$top=50`;
      const j = await json(await fetch(url, { headers: auth }), `inbox ${mb}`);
      return (j.value || []).filter((m) => shouldCheck(m, own)).map((m) => ({
        id: m.id, mailbox: mb, categories: m.categories || [], subject: m.subject, received: m.receivedDateTime,
        from: m.from?.emailAddress?.address || '', fromName: m.from?.emailAddress?.name || '', text: m.body?.content || '',
      }));
    } catch (e) { console.error(e.message); return []; }
  }));
  const todo = lists.flat().sort((a, b) => String(a.received).localeCompare(String(b.received))).slice(0, batch);
  const stats = { checked: todo.length, labelled: 0, errors: 0 };
  if (!todo.length) { console.log('auto-label:', JSON.stringify(stats)); return; }

  let result;
  try { result = parseLabels(await classify(todo), todo.length); }
  catch (e) { console.error('auto-label Claude:', e.message); return; } // nothing marked: retried next run

  await Promise.all(todo.map(async (m, i) => {
    const r = result.get(i) || { labels: [], reason: 'no answer' };
    if (r.labels.length) { stats.labelled++; console.log(`${m.mailbox} "${String(m.subject).slice(0, 60)}" -> ${r.labels.join(', ')} (${r.reason})`); }
    if (dry) return;
    if (!result.has(i)) return; // Claude skipped it: try again next run
    const body = { singleValueExtendedProperties: [{ id: MARKER_ID, value: r.labels.join(',') || 'none' }] };
    if (r.labels.length) body.categories = [...new Set([...m.categories, ...r.labels])];
    try {
      await json(await fetch(`${GRAPH}/users/${encodeURIComponent(m.mailbox)}/messages/${encodeURIComponent(m.id)}`, {
        method: 'PATCH', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: JSON.stringify(body),
      }), 'set categories');
    } catch (e) { stats.errors++; console.error(e.message); }
  }));
  console.log('auto-label:', JSON.stringify(stats), `${Date.now() - started} ms${dry ? ' (dry run)' : ''}`);
};
