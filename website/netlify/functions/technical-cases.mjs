// Every 15 minutes: turn Outlook emails into technical service cases in the SeaTable base "Technical Service".
//
// 1. An email with the Outlook category "Technical" (TECH_CATEGORY) in one of the MAILBOXES opens a case, unless its
//    thread already has one. The earlier emails of that thread in the same mailbox are logged too.
// 2. Every later email in the same thread (same conversation, or same subject without Re:/Fw:) is added to the
//    Case log, also without the category, and moves the case status on (see nextStatus in lib/technical-cases.mjs).
// 3. New cases and answers or questions from the supplier are posted to Teams (TEAMS_WEBHOOK_TS or TEAMS_WEBHOOK_EU).
// 4. Claude (ANTHROPIC_API_KEY) summarises each logged email in English, refines the step and fills EMPTY case fields
//    (question, process conditions, target, recommendation, application, products). Nothing a person typed is overwritten.
//    At most ENRICH_MAX emails per run, so the run ends before the scheduler retries (about 15 s); the rest follow next run.
// 5. Writes the link of the open-cases overview (Teams tab) into the table "Links".
// Emails with the category "Private" are skipped; duplicates are skipped via the Message-ID in the Case log.
//
// Environment variables:
//   MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET, MAILBOXES   as email-to-crm (Graph Mail.Read, application)
//   SEATABLE_TOKEN_TS        API token (read-write) of base "Technical Service"
//   TEAMS_WEBHOOK_TS         optional Teams Workflows webhook; falls back to TEAMS_WEBHOOK_EU (Umycs Clients > General)
//   TECH_CATEGORY            optional, default "Technical"
//   ANTHROPIC_API_KEY        optional: summaries and case fields by Claude
//   DASHBOARD_SECRET         optional: needed for the overview link (same secret as the client dashboards)
//   INTERNAL_DOMAINS, SEATABLE_SERVER_URL, DRY_RUN   as email-to-crm
//   LOOKBACK_MINUTES         optional, default 60 (window for replies in known threads)
//   TAG_LOOKBACK_HOURS       optional, default 48 (window for newly tagged emails, by last-modified time)
//   ENRICH_MAX               optional, default 2 Claude calls per run
//   TIME_BUDGET_MS           optional, default 7000

import Anthropic from '@anthropic-ai/sdk';
import { localStamp, cleanBody } from '../lib/email-crm-match.mjs';
import {
  normalizeSubject, caseTitle, buildParties, classify, guessStep, nextStatus,
  CASE_SCHEMA, CASE_SYSTEM, casePrompt, sanitizeExtraction, caseFill, teamsCaseCard, overviewUrl, isSupplier,
} from '../lib/technical-cases.mjs';

export const config = { schedule: '*/15 * * * *' };

const env = (k, d) => process.env[k] ?? d;
const GRAPH = 'https://graph.microsoft.com/v1.0';
const CLIENTS = 'CRM clients (EU)';
const CONTACTS = 'CRM contacts (EU)';
const PRODUCTS = 'Umycs product portfolio';
const OVERVIEW_NAME = 'Technical cases overview (Teams tab)';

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
  const r = await fetch(`https://login.microsoftonline.com/${env('MS_TENANT_ID')}/oauth2/v2.0/token`, { method: 'POST', body });
  return (await json(r, 'Graph token')).access_token;
}

const SKIP_FOLDERS = ['drafts', 'deleteditems', 'junkemail', 'outbox'];
const SELECT = 'id,internetMessageId,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,categories,body,parentFolderId,isDraft';

function graph(token) {
  const get = async (url, what) => json(await fetch(url.startsWith('http') ? url : GRAPH + url, {
    headers: { Authorization: `Bearer ${token}`, Prefer: 'outlook.body-content-type="text"' },
  }), what);
  const list = async (url, what, max = 100) => {
    const out = [];
    let next = url;
    while (next && out.length < max) { const j = await get(next, what); out.push(...(j.value || [])); next = j['@odata.nextLink']; }
    return out;
  };
  return { get, list };
}

async function readMailbox(g, mailbox, { category, tagSince, since }) {
  const mb = `/users/${encodeURIComponent(mailbox)}`;
  const skip = new Set((await Promise.all(SKIP_FOLDERS.map((f) => g.get(`${mb}/mailFolders/${f}?$select=id`, f).then((j) => j.id).catch(() => null)))).filter(Boolean));
  const cat = category.replace(/'/g, "''");
  let tagged;
  try {
    tagged = await g.list(`${mb}/messages?$filter=categories/any(c:c eq '${cat}') and lastModifiedDateTime ge ${tagSince}&$select=${SELECT}&$top=25`, `tagged ${mailbox}`, 50);
  } catch (e) {
    // Some mailboxes refuse the combined filter; the category alone is enough (duplicates are skipped later).
    console.error(e.message);
    tagged = await g.list(`${mb}/messages?$filter=categories/any(c:c eq '${cat}')&$select=${SELECT}&$top=25`, `tagged ${mailbox}`, 25);
  }
  const recent = await g.list(`${mb}/messages?$filter=receivedDateTime ge ${since}&$select=${SELECT}&$top=50`, `recent ${mailbox}`, 200);
  const keep = (m) => !m.isDraft && !skip.has(m.parentFolderId) && !(m.categories || []).some((c) => c.toLowerCase() === 'private');
  const tag = (m, tagged) => ({ ...m, mailbox, tagged });
  return {
    tagged: tagged.filter(keep).map((m) => tag(m, true)),
    recent: recent.filter(keep).map((m) => tag(m, (m.categories || []).some((c) => c.toLowerCase() === category.toLowerCase()))),
    thread: async (conversationId) => (await g.list(`${mb}/messages?$filter=conversationId eq '${conversationId.replace(/'/g, "''")}'&$select=${SELECT}&$top=50`, `thread ${mailbox}`, 100))
      .filter(keep).map((m) => tag(m, false)),
  };
}

class TsBase {
  async init(apiToken) {
    const server = env('SEATABLE_SERVER_URL', 'https://cloud.seatable.io').replace(/\/$/, '');
    const t = await json(await fetch(`${server}/api/v2.1/dtable/app-access-token/`, { headers: { Authorization: `Token ${apiToken}` } }), 'SeaTable token');
    this.api = `${server}/api-gateway/api/v2/dtables/${t.dtable_uuid}`;
    this.headers = { Authorization: `Bearer ${t.access_token}`, 'Content-Type': 'application/json' };
    const md = await json(await fetch(`${this.api}/metadata/`, { headers: this.headers }), 'metadata');
    this.tables = new Map(md.metadata.tables.map((tb) => [tb.name, tb]));
    return this;
  }
  call(method, path, body, what) { return fetch(`${this.api}${path}`, { method, headers: this.headers, body: JSON.stringify(body) }).then((r) => json(r, what)); }
  async sql(sql) { return (await this.call('POST', '/sql/', { sql, convert_keys: true }, 'SQL')).results || []; }
  async insert(table, row) {
    const id = (await this.call('POST', '/rows/', { table_name: table, rows: [row] }, `insert ${table}`)).row_ids?.[0]?._id;
    if (!id) throw new Error(`insert ${table}: no row id`);
    return id;
  }
  update(table, id, row) { return this.call('PUT', '/rows/', { table_name: table, updates: [{ row_id: id, row }] }, `update ${table}`); }
  async link(table, column, rowId, otherIds) {
    if (!otherIds.length) return;
    const tb = this.tables.get(table);
    const col = tb?.columns.find((c) => c.name === column);
    if (!col) throw new Error(`no link column ${table}.${column}`);
    const other = col.data.table_id === tb._id ? col.data.other_table_id : col.data.table_id;
    await this.call('POST', '/links/', { table_id: tb._id, other_table_id: other, link_id: col.data.link_id, other_rows_ids_map: { [rowId]: otherIds } }, `link ${column}`);
  }
}

const addr = (r) => r?.emailAddress?.address || '';
const person = (r) => { const n = r?.emailAddress?.name; const a = addr(r); return n && n.toLowerCase() !== a.toLowerCase() ? `${n} <${a}>` : a; };
const midOf = (m) => String(m.internetMessageId || '').replace(/^<|>$/g, '');
const linked = (v) => (Array.isArray(v) ? v.map((x) => x?.row_id ?? x).filter(Boolean) : []);
const logCount = (c) => c._logCount || linked(c['Case log']).length;
const fullText = (s, n = 10000) => String(s ?? '').replace(/\r/g, '').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim().slice(0, n);

async function postTeams(card, dry) {
  const hook = env('TEAMS_WEBHOOK_TS') || env('TEAMS_WEBHOOK_EU');
  if (!hook || dry) return;
  try {
    const r = await fetch(hook, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(card) });
    if (!r.ok) console.error(`Teams: HTTP ${r.status}`);
  } catch (e) { console.error('Teams:', e.message); }
}

async function extract(entry, caseRow, products) {
  const client = new Anthropic({ timeout: 9000, maxRetries: 0 });
  const caseSoFar = caseRow.isNew ? '' : [
    `Title: ${caseRow.Case}`, `Status: ${caseRow.Status || ''}`,
    caseRow.Question && `Question: ${String(caseRow.Question).slice(0, 1200)}`,
    caseRow.Recommendation && `Recommendation so far: ${String(caseRow.Recommendation).slice(0, 800)}`,
  ].filter(Boolean).join('\n');
  const res = await client.beta.messages.create({
    model: 'claude-opus-5-5',
    max_tokens: 3000,
    output_config: { effort: 'low', format: { type: 'json_schema', schema: CASE_SCHEMA } },
    betas: ['server-side-fallback-2026-07-01'],
    fallbacks: 'default',
    system: CASE_SYSTEM,
    messages: [{ role: 'user', content: casePrompt({
      from: entry.From, to: entry.To, subject: entry.subject, date: entry.Date, roles: { from: entry.fromRole },
      text: String(entry.Details || '').slice(0, 12000), products, caseSoFar,
    }) }],
  });
  if (res.stop_reason === 'refusal' || res.stop_reason === 'max_tokens') throw new Error(`Claude stopped: ${res.stop_reason}`);
  return sanitizeExtraction(JSON.parse(res.content.filter((b) => b.type === 'text').map((b) => b.text).join('')), products);
}

export default async () => {
  const started = Date.now();
  const dry = env('DRY_RUN') === '1';
  const budget = Number(env('TIME_BUDGET_MS', 7000));
  const stats = { emails: 0, newCases: 0, logged: 0, statusChanges: 0, summaries: 0, teams: 0, skipped: 0, errors: 0 };
  if (!env('SEATABLE_TOKEN_TS')) { console.log('technical-cases: SEATABLE_TOKEN_TS not set, nothing to do'); return; }
  const internal = env('INTERNAL_DOMAINS', 'umycs.com,umycsbio.onmicrosoft.com').split(',').map((s) => s.trim().toLowerCase()).filter(Boolean);
  const mailboxes = env('MAILBOXES', '').split(',').map((s) => s.trim()).filter(Boolean);
  const iso = (msAgo) => new Date(Date.now() - msAgo).toISOString().replace(/\.\d+Z$/, 'Z');
  const opts = {
    category: env('TECH_CATEGORY', 'Technical'),
    tagSince: iso(Number(env('TAG_LOOKBACK_HOURS', 48)) * 3600e3),
    since: iso(Number(env('LOOKBACK_MINUTES', 60)) * 60e3),
  };

  const db = await new TsBase().init(env('SEATABLE_TOKEN_TS'));
  const [cases, logIds, clients, contacts, portfolio] = await Promise.all([
    db.sql('select * from Cases limit 10000'),
    db.sql('select `Message-ID` from `Case log` where `Message-ID` is not null limit 10000'),
    db.sql(`select _id, Name, Type, \`Company website\` from \`${CLIENTS}\` limit 10000`),
    db.sql(`select _id, Name, email, Customer from \`${CONTACTS}\` limit 10000`),
    db.sql(`select _id, \`Product name\`, Active from \`${PRODUCTS}\` limit 10000`),
  ]);
  const seen = new Set(logIds.map((r) => r['Message-ID']).filter(Boolean));
  const parties = buildParties(clients, contacts);
  const products = portfolio.filter((p) => p.Active !== false && p['Product name']);
  const productNames = [...new Set(products.map((p) => p['Product name']))];

  const byConversation = new Map();
  const bySubject = new Map();
  const remember = (c) => {
    for (const id of String(c['Conversation IDs'] || '').split(/\s+/).filter(Boolean)) byConversation.set(id, c);
    const s = normalizeSubject(c['Email subject']);
    if (s.length >= 8) bySubject.set(s, c);
  };
  cases.forEach(remember);
  const caseFor = (m) => byConversation.get(m.conversationId) || bySubject.get(normalizeSubject(m.subject));

  // ---- 1+2: read the mailboxes ----
  let token = null;
  if (mailboxes.length && env('MS_CLIENT_SECRET')) {
    token = await graphToken();
    const g = graph(token);
    const reads = await Promise.all(mailboxes.map((mb) => readMailbox(g, mb, opts).catch((e) => { stats.errors++; console.error(e.message); return null; })));
    const all = new Map();
    for (const r of reads.filter(Boolean)) for (const m of [...r.tagged, ...r.recent]) {
      const mid = midOf(m);
      if (!mid || seen.has(mid)) continue;
      if (!m.tagged && !caseFor(m)) continue;
      const prev = all.get(mid);
      if (!prev || (m.tagged && !prev.tagged)) all.set(mid, { m, reader: r });
    }
    const queue = [...all.values()].sort((a, b) => String(a.m.receivedDateTime).localeCompare(String(b.m.receivedDateTime)));

    for (let i = 0; i < queue.length; i++) {
      if (Date.now() - started > budget) { stats.stoppedEarly = true; break; }
      const { m, reader } = queue[i];
      const mid = midOf(m);
      if (seen.has(mid)) continue;
      stats.emails++;
      let c = caseFor(m);
      try {
        if (!c) {
          if (!m.tagged) { stats.skipped++; continue; }
          const row = {
            Case: caseTitle(m.subject), Status: 'New', Priority: 'Normal', Opened: localStamp(m.receivedDateTime).slice(0, 10),
            'Email subject': String(m.subject || '').slice(0, 250), 'Conversation IDs': m.conversationId || '',
          };
          if (dry) { console.log('[dry run] new case', row.Case); c = { _id: `dry-${i}`, ...row }; } else c = { _id: await db.insert('Cases', row), ...row };
          c.isNew = true;
          cases.push(c);
          remember(c);
          stats.newCases++;
          // Earlier emails of this thread in the same mailbox come first.
          if (m.conversationId) {
            const earlier = (await reader.thread(m.conversationId).catch(() => []))
              .filter((x) => midOf(x) && !seen.has(midOf(x)) && midOf(x) !== mid && !queue.some((q) => midOf(q.m) === midOf(x)));
            if (earlier.length) queue.splice(i + 1, 0, ...earlier.sort((a, b) => String(a.receivedDateTime).localeCompare(String(b.receivedDateTime))).map((x) => ({ m: x, reader })), { m, reader, again: true });
            if (earlier.length) { stats.emails--; continue; } // log the earlier ones first, then this one
          }
        }

        const from = classify(addr(m.from), parties, internal);
        const to = [...(m.toRecipients || []), ...(m.ccRecipients || [])].map((r) => classify(addr(r), parties, internal)).filter(Boolean);
        const firstEntry = !logCount(c);
        const step = guessStep(from, to, firstEntry);
        const when = m.sentDateTime && from?.role === 'internal' ? m.sentDateTime : m.receivedDateTime;
        const entry = {
          Summary: `${m.from?.emailAddress?.name || addr(m.from)}: ${String(m.subject || '').slice(0, 180)}`,
          Date: localStamp(when), Step: step, From: person(m.from),
          To: [...(m.toRecipients || []), ...(m.ccRecipients || [])].map(person).join(', ').slice(0, 500),
          Details: fullText(m.body?.content), 'Message-ID': mid, Mailbox: reader ? m.mailbox : '',
          'AI status': env('ANTHROPIC_API_KEY') ? 'pending' : '',
        };
        if (dry) { console.log('[dry run] log', c.Case, step, entry.Summary); seen.add(mid); stats.logged++; continue; }
        const logId = await db.insert('Case log', entry);
        await db.link('Case log', 'Case', logId, [c._id]);
        seen.add(mid);
        stats.logged++;
        c._logCount = (c._logCount || 0) + 1;

        // Parties and thread on the case
        const ext = [from, ...to].filter((p) => p && p.role !== 'internal');
        const add = async (column, want) => {
          const have = new Set(linked(c[column]));
          const extra = [...new Set(want)].filter((id) => id && !have.has(id));
          if (!extra.length) return;
          await db.link('Cases', column, c._id, extra);
          c[column] = [...linked(c[column]), ...extra].map((row_id) => ({ row_id }));
        };
        await add('Supplier', ext.filter((p) => p.role === 'supplier').flatMap((p) => p.clients.filter(isSupplier).map((x) => x._id)));
        await add('Supplier contact', ext.filter((p) => p.role === 'supplier' && p.contact).map((p) => p.contact._id));
        await add('Client', ext.filter((p) => p.role === 'client').flatMap((p) => p.clients.map((x) => x._id)));
        await add('Client contact', ext.filter((p) => p.role === 'client' && p.contact).map((p) => p.contact._id));
        const patch = {};
        const convs = String(c['Conversation IDs'] || '').split(/\s+/).filter(Boolean);
        if (m.conversationId && !convs.includes(m.conversationId)) patch['Conversation IDs'] = [...convs, m.conversationId].join('\n');
        if (!c['Email subject']) patch['Email subject'] = String(m.subject || '').slice(0, 250);
        const status = nextStatus(c.Status || 'New', step, linked(c.Supplier).length > 0);
        if (status) { patch.Status = status; stats.statusChanges++; }
        if (Object.keys(patch).length) { await db.update('Cases', c._id, patch); Object.assign(c, patch); remember(c); }

        if (c.isNew && firstEntry) { await postTeams(teamsCaseCard({ kind: 'new', caseRow: c, entry: { ...entry, Details: cleanBody(entry.Details, 900) } }), dry); stats.teams++; }
        else if (!c.isNew && ['supplier', 'client'].includes(from?.role)) {
          // Cases opened in this run only get the "new case" card, not one per earlier email.
          const label = from.role === 'supplier' ? 'Reply from supplier' : 'Reply from client';
          await postTeams(teamsCaseCard({ kind: 'step', step: label, caseRow: c, entry: { ...entry, Details: cleanBody(entry.Details, 900) } }), dry); stats.teams++;
        }
      } catch (e) { stats.errors++; console.error(`${m.subject}:`, e.message); }
    }
  }

  // ---- 4: Claude summaries ----
  if (env('ANTHROPIC_API_KEY') && !dry) {
    const max = Number(env('ENRICH_MAX', 2));
    const pending = await db.sql("select * from `Case log` where `AI status` = 'pending' or `AI status` like 'working%' order by Date limit 20");
    const tooRecent = (s) => /^working (.+)$/.test(s || '') && Date.now() - Date.parse(s.slice(8)) < 10 * 60e3;
    let done = 0;
    for (const e of pending.filter((x) => !tooRecent(x['AI status']))) {
      if (done >= max || Date.now() - started > 4000) break;
      done++;
      const c = cases.find((x) => linked(e.Case).includes(x._id)) || (linked(e.Case)[0] ? (await db.sql(`select * from Cases where _id = '${String(linked(e.Case)[0]).replace(/[^\w-]/g, '')}'`))[0] : null);
      if (!c) { await db.update('Case log', e._id, { 'AI status': 'no case' }); continue; }
      try {
        await db.update('Case log', e._id, { 'AI status': `working ${new Date().toISOString()}` });
        const fromRole = classify(String(e.From || '').match(/<([^>]+)>$/)?.[1] || e.From, parties, internal)?.role || 'unknown';
        const x = await extract({ ...e, subject: String(e.Summary || '').replace(/^[^:]*:\s*/, ''), fromRole }, c, productNames);
        const logPatch = { 'AI status': 'done' };
        if (x.summary) logPatch.Summary = x.summary.slice(0, 1000);
        if (x.step && x.step !== e.Step) logPatch.Step = x.step;
        await db.update('Case log', e._id, logPatch);
        const patch = caseFill(c, x);
        if (x.title && c.Case === caseTitle(c['Email subject'])) patch.Case = x.title;
        if (logPatch.Step) { const s = nextStatus(c.Status || 'New', x.step, linked(c.Supplier).length > 0); if (s) patch.Status = s; }
        if (Object.keys(patch).length) { await db.update('Cases', c._id, patch); Object.assign(c, patch); }
        const want = x.products.flatMap((n) => products.filter((p) => p['Product name'] === n).map((p) => p._id));
        const have = new Set(linked(c.Products));
        const extra = [...new Set(want)].filter((id) => !have.has(id));
        if (extra.length) { await db.link('Cases', 'Products', c._id, extra); c.Products = [...linked(c.Products), ...extra].map((row_id) => ({ row_id })); }
        stats.summaries++;
      } catch (err) {
        stats.errors++;
        console.error('Claude:', err.message);
        await db.update('Case log', e._id, { 'AI status': `error: ${err.message}`.slice(0, 200) }).catch(() => {});
      }
    }
  }

  // ---- 5: overview link ----
  const site = env('URL');
  if (env('DASHBOARD_SECRET') && site && !dry) {
    try {
      const url = overviewUrl(site, env('DASHBOARD_SECRET'));
      const [row] = await db.sql(`select _id, URL from Links where Name = '${OVERVIEW_NAME}' limit 1`);
      const notes = 'Add this link as an "Umycs dashboard" tab in Teams to see all open technical cases. Keep it inside the team.';
      if (!row) await db.insert('Links', { Name: OVERVIEW_NAME, URL: url, Notes: notes });
      else if (row.URL !== url) await db.update('Links', row._id, { URL: url });
    } catch (e) { stats.errors++; console.error('overview link:', e.message); }
  }

  console.log('technical-cases:', JSON.stringify(stats), `${Date.now() - started} ms`);
};
