// Every 15 minutes: an email with the Outlook category "Enquiry" (ENQUIRY_CATEGORY) in one of the MAILBOXES is handled
// as if the request came in through the website contact form (see lib/handle-request.mjs):
// Claude reads who is asking, the country, the products and what they want (information, samples, quotation,
// technical support); then the CRM is updated, an Offers row or a reply draft ("Re: <subject>") is made,
// technical questions open a Technical Service case (EU), and a card is posted in the team's Teams channel.
// Handled emails get the extra category "Enquiry handled"; the CRM Interaction keeps the Message-ID, so an email
// is never handled twice (the email logger then skips it as well).
// One enquiry per run, so the run stays within the scheduler's time limit; more follow in the next runs.
//
// Environment variables: as submission-created and email-to-crm (MAILBOXES, MS_*, SEATABLE_TOKEN_EU/USA,
// TEAMS_WEBHOOK_EU/USA, ANTHROPIC_API_KEY, SEATABLE_TOKEN_TS), plus optional ENQUIRY_CATEGORY (default "Enquiry"),
// ENQUIRY_LOOKBACK_DAYS (default 7) and DRY_RUN=1.

import Anthropic from '@anthropic-ai/sdk';
import { products as catalog } from '../../src/lib/products.js';
import { cleanBody } from '../lib/email-crm-match.mjs';
import { ENQUIRY_SCHEMA, ENQUIRY_SYSTEM, enquiryPrompt, enquiryFields } from '../lib/enquiry.mjs';
import { handleRequest, seatable } from '../lib/handle-request.mjs';
import { BASES, sqlText } from '../lib/form-to-crm.mjs';

export const config = { schedule: '7,22,37,52 * * * *' };

const env = (k, d) => process.env[k] ?? d;
const GRAPH = 'https://graph.microsoft.com/v1.0';
const HANDLED = 'Enquiry handled';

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

const midOf = (m) => String(m.internetMessageId || '').replace(/^<|>$/g, '');

async function alreadyHandled(dbs, mid) {
  for (const db of dbs) {
    const hit = await db.sql(`select _id from Interactions where Notes like '%Enquiry handled%' and Notes like '%${sqlText(mid)}%' limit 1`);
    if (hit.length) return true;
  }
  return false;
}

async function extract(m, productNames) {
  const client = new Anthropic({ timeout: 10_000, maxRetries: 0 });
  const res = await client.beta.messages.create({
    model: 'claude-opus-5-5',
    max_tokens: 2000,
    output_config: { effort: 'low', format: { type: 'json_schema', schema: ENQUIRY_SCHEMA } },
    betas: ['server-side-fallback-2026-07-01'],
    fallbacks: 'default',
    system: ENQUIRY_SYSTEM,
    messages: [{ role: 'user', content: enquiryPrompt({
      from: m.from?.emailAddress?.address, fromName: m.from?.emailAddress?.name, subject: m.subject,
      text: cleanBody(m.body?.content, 8000), products: productNames,
    }) }],
  });
  if (res.stop_reason === 'refusal' || res.stop_reason === 'max_tokens') throw new Error(`Claude stopped: ${res.stop_reason}`);
  return JSON.parse(res.content.filter((b) => b.type === 'text').map((b) => b.text).join(''));
}

export default async () => {
  const started = Date.now();
  const dry = env('DRY_RUN') === '1';
  const category = env('ENQUIRY_CATEGORY', 'Enquiry');
  const mailboxes = env('MAILBOXES', '').split(',').map((s) => s.trim()).filter(Boolean);
  if (!mailboxes.length || !env('ANTHROPIC_API_KEY')) { console.log('email-enquiries: MAILBOXES or ANTHROPIC_API_KEY not set'); return; }
  const since = new Date(Date.now() - Number(env('ENQUIRY_LOOKBACK_DAYS', 7)) * 864e5).toISOString().replace(/\.\d+Z$/, 'Z');
  const token = await graphToken();
  const auth = { Authorization: `Bearer ${token}`, Prefer: 'outlook.body-content-type="text"' };
  const cat = category.replace(/'/g, "''");
  const sel = 'id,internetMessageId,subject,from,receivedDateTime,categories,body,isDraft';

  const found = [];
  for (const mb of mailboxes) {
    try {
      const url = `${GRAPH}/users/${encodeURIComponent(mb)}/messages?$filter=categories/any(c:c eq '${cat}') and lastModifiedDateTime ge ${since}&$select=${sel}&$top=25`;
      const j = await json(await fetch(url, { headers: auth }), `enquiries ${mb}`);
      for (const m of j.value || []) {
        if (m.isDraft || (m.categories || []).includes(HANDLED) || !midOf(m)) continue;
        found.push({ ...m, mailbox: mb });
      }
    } catch (e) { console.error(e.message); }
  }
  const stats = { tagged: found.length, handled: 0, skipped: 0, errors: 0 };
  if (!found.length) { console.log('email-enquiries:', JSON.stringify(stats)); return; }

  const dbs = await Promise.all(Object.values(BASES).filter((b) => env(b.tokenVar)).map((b) => seatable(env(b.tokenVar))));
  const productNames = [...new Set(catalog.map((p) => p.name))];
  const markHandled = async (m) => {
    if (dry) return;
    const r = await fetch(`${GRAPH}/users/${encodeURIComponent(m.mailbox)}/messages/${encodeURIComponent(m.id)}`, {
      method: 'PATCH', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ categories: [...new Set([...(m.categories || []), HANDLED])] }),
    });
    if (!r.ok) console.error(`Category ${HANDLED}: HTTP ${r.status} (needs Mail.ReadWrite)`);
  };

  const seen = new Set();
  for (const m of found.sort((a, b) => String(a.receivedDateTime).localeCompare(String(b.receivedDateTime)))) {
    const mid = midOf(m);
    if (seen.has(mid)) continue;
    seen.add(mid);
    if (await alreadyHandled(dbs, mid)) { stats.skipped++; await markHandled(m).catch(() => {}); continue; }
    if (stats.handled >= 1 || Date.now() - started > 3000) break; // one per run (Claude + reply draft take time)
    try {
      const from = m.from?.emailAddress?.address || '';
      const f = enquiryFields(await extract(m, productNames), {
        from, fromName: m.from?.emailAddress?.name, subject: m.subject, mailbox: m.mailbox, productNames,
      });
      if (dry) { console.log('[dry run] enquiry', JSON.stringify({ ...f, message: f.message.slice(0, 80) })); stats.handled++; continue; }
      const r = await handleRequest(f, { createdAt: m.receivedDateTime, id: mid });
      await markHandled(m).catch((e) => console.error(e.message));
      stats.handled++;
      console.log(`enquiry ${m.subject} (${f.country || 'country unknown'}) -> ${r.base.label}: ${r.outcome}`);
    } catch (e) { stats.errors++; console.error(`enquiry ${m.subject}:`, e.stack || e.message); }
  }
  console.log('email-enquiries:', JSON.stringify(stats), `${Date.now() - started} ms`);
};
