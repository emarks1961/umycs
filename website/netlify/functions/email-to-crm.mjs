// Hourly: copy client emails (in and out) from the Umycs mailboxes into the CRM "Interactions" tables.
//
// Reads Inbox and Sent Items of each mailbox in MAILBOXES through Microsoft Graph (app-only, Mail.Read),
// keeps only emails to/from a known Contact (exact address) or Customer (domain = Company website),
// and writes one "Email in" / "Email out" Interaction per email and base, linked to Customer and Contact.
// Emails with the Outlook category "Private" (or sensitivity Private/Confidential) are skipped. Duplicates are skipped via the Message-ID in Notes
// (stored without angle brackets, because SeaTable long text reads <...> as a link).
//
// Environment variables (set in Netlify > Project configuration > Environment variables):
//   MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET   Entra app with Microsoft Graph Mail.Read (application)
//   MAILBOXES               comma-separated, e.g. eric.marks@umycs.com,bill.vanreusel@umycs.com,...
//   SEATABLE_TOKEN_EU       API token (read-write) of base "CRM & Sales"
//   SEATABLE_TOKEN_USA      API token (read-write) of base "CRM USA"
//   SEATABLE_SERVER_URL     optional, default https://cloud.seatable.io
//   INTERNAL_DOMAINS        optional, default umycs.com,umycsbio.onmicrosoft.com
//   LOOKBACK_MINUTES        optional, default 90 (runs hourly; overlap is removed by the Message-ID check)
//   DRY_RUN                 optional, "1" = log what would be written, write nothing

import { buildIndex, matchAddresses, cleanBody, isInternal, localStamp } from '../lib/email-crm-match.mjs';

export const config = { schedule: '5 * * * *' };

const env = (k, d) => process.env[k] ?? d;
const GRAPH = 'https://graph.microsoft.com/v1.0';

async function json(res, what) {
  const text = await res.text();
  if (!res.ok) throw new Error(`${what}: HTTP ${res.status} ${text.slice(0, 300)}`);
  return text ? JSON.parse(text) : {};
}

async function graphToken() {
  const body = new URLSearchParams({
    client_id: env('MS_CLIENT_ID'),
    client_secret: env('MS_CLIENT_SECRET'),
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials',
  });
  const r = await fetch(`https://login.microsoftonline.com/${env('MS_TENANT_ID')}/oauth2/v2.0/token`, { method: 'POST', body });
  return (await json(r, 'Graph token')).access_token;
}

async function listMail(token, mailbox, folder, sinceIso) {
  const dateField = folder === 'sentitems' ? 'sentDateTime' : 'receivedDateTime';
  const sel = 'internetMessageId,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,categories,sensitivity,body';
  let url = `${GRAPH}/users/${encodeURIComponent(mailbox)}/mailFolders/${folder}/messages` +
    `?$filter=${dateField} ge ${sinceIso}&$select=${sel}&$orderby=${dateField} desc&$top=50`;
  const out = [];
  while (url && out.length < 200) {
    const r = await fetch(url, { headers: { Authorization: `Bearer ${token}`, Prefer: 'outlook.body-content-type="text"' } });
    const j = await json(r, `Graph ${mailbox}/${folder}`);
    out.push(...(j.value || []));
    url = j['@odata.nextLink'];
  }
  return out.map((m) => ({ ...m, mailbox, direction: folder === 'sentitems' ? 'out' : 'in' }));
}

class Base {
  constructor(label, apiToken) { this.label = label; this.apiToken = apiToken; }
  async init() {
    const server = env('SEATABLE_SERVER_URL', 'https://cloud.seatable.io').replace(/\/$/, '');
    const r = await fetch(`${server}/api/v2.1/dtable/app-access-token/`, { headers: { Authorization: `Token ${this.apiToken}` } });
    const j = await json(r, `SeaTable token ${this.label}`);
    this.api = `${server}/api-gateway/api/v2/dtables/${j.dtable_uuid}`;
    this.auth = { Authorization: `Bearer ${j.access_token}`, 'Content-Type': 'application/json' };
    return this;
  }
  async sql(sql) {
    const r = await fetch(`${this.api}/sql/`, { method: 'POST', headers: this.auth, body: JSON.stringify({ sql, convert_keys: true }) });
    return (await json(r, `SQL ${this.label}`)).results || [];
  }
  async load() {
    const [customers, contacts, recent] = await Promise.all([
      this.sql('select _id, Name, `Company website` from Customers limit 10000'),
      this.sql('select _id, email, Customer from Contacts limit 10000'),
      this.sql("select Notes from Interactions where Notes like '%Message-ID:%' and `Type` in ('Email in','Email out') limit 10000"),
    ]);
    this.index = buildIndex(customers, contacts);
    this.seen = new Set();
    for (const r of recent) for (const m of String(r.Notes || '').matchAll(/Message-ID:\s*<?([^>\s]+)>?/g)) this.seen.add(m[1]);
    return this;
  }
  async addInteraction(row, customerIds, contactIds) {
    const r = await fetch(`${this.api}/rows/`, { method: 'POST', headers: this.auth, body: JSON.stringify({ table_name: 'Interactions', rows: [row] }) });
    const j = await json(r, `Insert ${this.label}`);
    const id = (j.row_ids || [])[0]?._id;
    if (!id) throw new Error(`Insert ${this.label}: no row id`);
    const link = async (other, linkId, ids) => {
      if (!ids.length) return;
      const lr = await fetch(`${this.api}/links/`, {
        method: 'POST', headers: this.auth,
        body: JSON.stringify({ table_id: '0000', other_table_id: other, link_id: linkId, other_rows_ids_map: { [id]: ids } }),
      });
      await json(lr, `Link ${this.label}`);
    };
    await link('deGa', 'J26r', customerIds); // Interactions.Customer
    await link('lYb8', 'nG6T', contactIds);  // Interactions.Contact
    return id;
  }
}

const addr = (r) => r?.emailAddress?.address || '';

export default async () => {
  const started = Date.now();
  const dry = env('DRY_RUN') === '1';
  const internal = env('INTERNAL_DOMAINS', 'umycs.com,umycsbio.onmicrosoft.com').split(',').map((s) => s.trim().toLowerCase()).filter(Boolean);
  const mailboxes = env('MAILBOXES', '').split(',').map((s) => s.trim()).filter(Boolean);
  const since = new Date(Date.now() - Number(env('LOOKBACK_MINUTES', 90)) * 60000).toISOString().replace(/\.\d+Z$/, 'Z');

  const baseDefs = [['CRM & Sales', env('SEATABLE_TOKEN_EU')], ['CRM USA', env('SEATABLE_TOKEN_USA')]].filter(([, t]) => t);
  const token = await graphToken();
  const [bases, mailLists] = await Promise.all([
    Promise.all(baseDefs.map(([l, t]) => new Base(l, t).init().then((b) => b.load()))),
    Promise.all(mailboxes.flatMap((mb) => ['inbox', 'sentitems'].map((f) =>
      listMail(token, mb, f, since).catch((e) => { console.error(e.message); return []; })))),
  ]);

  const stats = { emails: 0, private: 0, internalOnly: 0, noMatch: 0, duplicate: 0, written: 0, errors: 0 };
  const handled = new Set();
  for (const m of mailLists.flat()) {
    stats.emails++;
    const mid = (m.internetMessageId || '').replace(/^<|>$/g, '');
    if (!mid || handled.has(mid)) { stats.duplicate++; continue; }
    handled.add(mid);
    if (m.sensitivity === 'private' || m.sensitivity === 'confidential' || (m.categories || []).some((c) => c.toLowerCase() === 'private')) { stats.private++; continue; }

    const from = addr(m.from);
    const recipients = [...(m.toRecipients || []), ...(m.ccRecipients || [])].map(addr);
    // Inbound mail from a colleague is internal; the sender's Sent Items covers any client in copy.
    const direction = isInternal(from, internal) ? 'out' : 'in';
    if (m.direction === 'in' && direction === 'out') { stats.internalOnly++; continue; }
    const external = (direction === 'in' ? [from, ...recipients] : recipients).filter((a) => a && !isInternal(a, internal));
    if (!external.length) { stats.internalOnly++; continue; }

    let matched = false;
    for (const b of bases) {
      const hit = matchAddresses(external, b.index);
      if (!hit) continue;
      matched = true;
      if (b.seen.has(mid)) { stats.duplicate++; continue; }
      const when = direction === 'in' ? m.receivedDateTime : m.sentDateTime || m.receivedDateTime;
      const row = {
        Type: direction === 'in' ? 'Email in' : 'Email out',
        'Date and time': localStamp(when),
        Subject: (m.subject || '(no subject)').slice(0, 250),
        Summary: cleanBody(m.body?.content),
        Notes: `Logged automatically from ${m.mailbox}.\nFrom: ${from}\nTo: ${recipients.join(', ')}\nMessage-ID: ${mid}`,
      };
      if (dry) { console.log(`[dry run] ${b.label}:`, JSON.stringify({ ...row, Summary: row.Summary.slice(0, 80) }), hit); stats.written++; continue; }
      try {
        await b.addInteraction(row, hit.customerIds, hit.contactIds);
        b.seen.add(mid);
        stats.written++;
      } catch (e) { stats.errors++; console.error(e.message); }
    }
    if (!matched) stats.noMatch++;
  }
  console.log(`email-to-crm since ${since}:`, JSON.stringify(stats), `${Date.now() - started} ms`);
};
