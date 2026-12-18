// Hourly: copy client emails (in and out) from the Umycs mailboxes into the CRM "Interactions" tables.
//
// Reads received mail (all folders, see listMail) and Sent Items of each mailbox in MAILBOXES through Microsoft Graph (app-only, Mail.Read),
// keeps only emails to/from a known Contact (exact address) or Customer (domain = Company website),
// and writes one "Email in" / "Email out" Interaction per email and base, linked to Customer and Contact.
// Emails with the Outlook category "Private" are skipped. Duplicates are skipped via the Message-ID in Notes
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
//   BACKFILL_MAILBOXES      optional one-off catch-up: these mailboxes are read from BACKFILL_SINCE (ISO date)
//   BACKFILL_SINCE          instead of the last 90 minutes, until BACKFILL_UNTIL (ISO date) has passed.
//   BACKFILL_UNTIL          After that the normal window applies again; remove the three variables later.
//   ANTHROPIC_API_KEY       optional: read the signature of incoming client emails and fill empty Contact /
//                           Customer fields (never overwrites; differences are listed in the Interaction's Notes).
//                           A new sender at a known customer domain becomes a new Contact.
//   SIGNATURE_UPDATES       optional, "0" = switch the signature reading off
//   TIME_BUDGET_MS          optional, default 8000: stop processing after this and continue next run

import Anthropic from '@anthropic-ai/sdk';
import { buildIndex, matchAddresses, cleanBody, isInternal, localStamp, domainOf, FREEMAIL } from '../lib/email-crm-match.mjs';
import { SIGNATURE_SCHEMA, SIGNATURE_SYSTEM, signaturePrompt, sanitizeSignature, planUpdates, updateNote } from '../lib/signature.mjs';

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

// Received mail is read from every folder of the mailbox (Inbox, its subfolders, Archive, folders the
// user files mail into), except Sent Items, Drafts, Deleted Items, Junk and Outbox.
// Sent mail comes from Sent Items.
const SKIP_FOLDERS = ['sentitems', 'drafts', 'deleteditems', 'junkemail', 'outbox'];

async function skippedFolderIds(token, mailbox) {
  const ids = await Promise.all(SKIP_FOLDERS.map((f) =>
    fetch(`${GRAPH}/users/${encodeURIComponent(mailbox)}/mailFolders/${f}?$select=id`, { headers: { Authorization: `Bearer ${token}` } })
      .then((r) => (r.ok ? r.json() : {})).then((j) => j.id).catch(() => undefined)));
  return new Set(ids.filter(Boolean));
}

async function listMail(token, mailbox, folder, sinceIso, max = 200) {
  const sent = folder === 'sentitems';
  const dateField = sent ? 'sentDateTime' : 'receivedDateTime';
  const sel = 'internetMessageId,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,categories,body,parentFolderId';
  const path = sent ? 'mailFolders/sentitems/messages' : 'messages';
  let url = `${GRAPH}/users/${encodeURIComponent(mailbox)}/${path}` +
    `?$filter=${dateField} ge ${sinceIso}${sent ? '' : ' and isDraft eq false'}&$select=${sel}&$orderby=${dateField} desc&$top=50`;
  const skip = sent ? new Set() : await skippedFolderIds(token, mailbox);
  const out = [];
  while (url && out.length < max) {
    const r = await fetch(url, { headers: { Authorization: `Bearer ${token}`, Prefer: 'outlook.body-content-type="text"' } });
    const j = await json(r, `Graph ${mailbox}/${folder}`);
    out.push(...(j.value || []).filter((m) => !skip.has(m.parentFolderId)));
    url = j['@odata.nextLink'];
  }
  return out.map((m) => ({ ...m, mailbox, direction: sent ? 'out' : 'in' }));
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
      this.sql('select _id, Name, `Company website`, Country, Address from Clients limit 10000'),
      this.sql('select _id, Name, Title, email, phone, Customer from Contacts limit 10000'),
      this.sql("select Notes from Interactions where Notes like '%Message-ID:%' and `Type` in ('Email in','Email out') limit 10000"),
    ]);
    this.index = buildIndex(customers, contacts);
    this.customers = new Map(customers.map((c) => [c._id, c]));
    this.contacts = new Map(contacts.map((c) => [c._id, c]));
    this.seen = new Set();
    for (const r of recent) for (const m of String(r.Notes || '').matchAll(/Message-ID:\s*<?([^>\s]+)>?/g)) this.seen.add(m[1]);
    return this;
  }
  async update(table, id, row) {
    const r = await fetch(`${this.api}/rows/`, { method: 'PUT', headers: this.auth, body: JSON.stringify({ table_name: table, updates: [{ row_id: id, row }] }) });
    await json(r, `Update ${table} ${this.label}`);
  }
  async addContact(row, customerId) {
    const r = await fetch(`${this.api}/rows/`, { method: 'POST', headers: this.auth, body: JSON.stringify({ table_name: 'Contacts', rows: [row] }) });
    const id = (await json(r, `Insert contact ${this.label}`)).row_ids?.[0]?._id;
    if (!id) throw new Error(`Insert contact ${this.label}: no row id`);
    const lr = await fetch(`${this.api}/links/`, {
      method: 'POST', headers: this.auth,
      body: JSON.stringify({ table_id: 'lYb8', other_table_id: 'deGa', link_id: '70cC', other_rows_ids_map: { [id]: [customerId] } }),
    });
    await json(lr, `Link contact ${this.label}`); // Contacts.Customer
    const contact = { _id: id, ...row, Customer: [{ row_id: customerId }] };
    this.contacts.set(id, contact);
    this.index.byEmail.set(row.email.toLowerCase(), { contactId: id, customerIds: [customerId] });
    return id;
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

// One Claude call per sender and run; null when switched off, no signature or an error.
const sigCache = new Map();
async function readSignature(m, from) {
  if (!env('ANTHROPIC_API_KEY') || env('SIGNATURE_UPDATES') === '0') return null;
  const key = from.toLowerCase();
  if (sigCache.has(key)) return sigCache.get(key);
  let sig = null;
  try {
    const client = new Anthropic({ timeout: 30_000, maxRetries: 1 });
    const res = await client.beta.messages.create({
      model: 'claude-opus-5-5',
      max_tokens: 1500,
      output_config: { effort: 'low', format: { type: 'json_schema', schema: SIGNATURE_SCHEMA } },
      betas: ['server-side-fallback-2026-07-01'],
      fallbacks: 'default',
      system: SIGNATURE_SYSTEM,
      messages: [{ role: 'user', content: signaturePrompt({
        fromName: m.from?.emailAddress?.name, fromEmail: from, subject: m.subject, text: cleanBody(m.body?.content, 5000),
      }) }],
    });
    if (res.stop_reason !== 'refusal' && res.stop_reason !== 'max_tokens') {
      const text = res.content.filter((b) => b.type === 'text').map((b) => b.text).join('');
      sig = sanitizeSignature(JSON.parse(text));
    }
  } catch (e) { console.error(`Signature ${from}:`, e.message); }
  sigCache.set(key, sig);
  return sig;
}

const looksLikePerson = (email) => !/^(no-?reply|do-?not-?reply|mailer-daemon|postmaster|notifications?|newsletter|bounce)/i.test(email.split('@')[0]);

// Fill empty Contact/Customer fields from the sender's signature; may create a new Contact.
// Returns text for the Interaction's Notes (or '').
async function applySignature(b, m, from, hit, dry, stats) {
  const fromKey = from.toLowerCase();
  let entry = b.index.byEmail.get(fromKey);
  const senderCustomers = entry ? entry.customerIds : (matchAddresses([from], b.index)?.customerIds || []);
  const domain = domainOf(from);
  // New contacts only for a non-free-mail sender at exactly one known customer.
  const canCreate = !entry && senderCustomers.length === 1 && !FREEMAIL.has(domain) && looksLikePerson(from);
  if (!entry && !canCreate) return '';
  const sig = await readSignature(m, from);
  const contact = entry ? b.contacts.get(entry.contactId) : null;
  const customer = b.customers.get(senderCustomers[0]) || null;
  const displayName = (m.from?.emailAddress?.name || '').trim();
  const plan = planUpdates(contact, customer, sig, from);
  if (!entry && !plan.contact.Name && displayName && !displayName.includes('@')) plan.contact.Name = displayName;
  if (!entry && !plan.contact.Name) return '';
  const note = updateNote(plan, !entry);
  if (!note) return '';
  if (dry) { console.log(`[dry run] ${b.label} signature ${from}:`, note); return note; }
  try {
    if (!entry) {
      const id = await b.addContact({ ...plan.contact, email: from,
        Notes: `Created automatically from an email on ${localStamp(new Date().toISOString()).slice(0, 10)}.` }, customer._id);
      hit.contactIds.push(id);
      stats.newContacts++;
    } else if (Object.keys(plan.contact).length) {
      await b.update('Contacts', contact._id, plan.contact);
      Object.assign(contact, plan.contact);
      stats.contactsFilled++;
    }
    if (customer && Object.keys(plan.customer).length) {
      await b.update('Clients', customer._id, plan.customer);
      Object.assign(customer, plan.customer);
      stats.customersFilled++;
    }
  } catch (e) { stats.errors++; console.error(e.message); return ''; }
  return note;
}

export default async () => {
  const started = Date.now();
  const dry = env('DRY_RUN') === '1';
  const internal = env('INTERNAL_DOMAINS', 'umycs.com,umycsbio.onmicrosoft.com').split(',').map((s) => s.trim().toLowerCase()).filter(Boolean);
  const mailboxes = env('MAILBOXES', '').split(',').map((s) => s.trim()).filter(Boolean);
  const since = new Date(Date.now() - Number(env('LOOKBACK_MINUTES', 90)) * 60000).toISOString().replace(/\.\d+Z$/, 'Z');
  // One-off catch-up for some mailboxes (see BACKFILL_* above); the Message-ID check prevents double entries.
  const backfillActive = env('BACKFILL_SINCE') && Date.now() < Date.parse(env('BACKFILL_UNTIL', '1970-01-01'));
  const backfill = new Set(backfillActive ? env('BACKFILL_MAILBOXES', '').split(',').map((s) => s.trim().toLowerCase()).filter(Boolean) : []);
  const backfillSince = backfillActive ? new Date(env('BACKFILL_SINCE')).toISOString().replace(/\.\d+Z$/, 'Z') : since;
  if (backfill.size) console.log(`Backfill since ${backfillSince} for ${[...backfill].join(', ')}`);

  const baseDefs = [['CRM & Sales', env('SEATABLE_TOKEN_EU')], ['CRM USA', env('SEATABLE_TOKEN_USA')]].filter(([, t]) => t);
  const token = await graphToken();
  const [bases, mailLists] = await Promise.all([
    Promise.all(baseDefs.map(([l, t]) => new Base(l, t).init().then((b) => b.load()))),
    Promise.all(mailboxes.flatMap((mb) => ['received', 'sentitems'].map((f) => {
      const bf = backfill.has(mb.toLowerCase());
      return listMail(token, mb, f, bf ? backfillSince : since, bf ? 500 : 200).catch((e) => { console.error(e.message); return []; });
    }))),
  ]);

  const stats = { emails: 0, private: 0, internalOnly: 0, noMatch: 0, duplicate: 0, written: 0, newContacts: 0, contactsFilled: 0, customersFilled: 0, errors: 0 };
  const handled = new Set();
  // The scheduler gives up (and retries) after about 15 s. A retry overlapping a still-running run writes
  // duplicates, so stop well before that; the rest is picked up next hour (the Message-ID check skips what is done).
  const budget = Number(env('TIME_BUDGET_MS', 8000));
  for (const m of mailLists.flat()) {
    if (Date.now() - started > budget) { stats.stoppedEarly = true; break; }
    stats.emails++;
    const mid = (m.internetMessageId || '').replace(/^<|>$/g, '');
    if (!mid || handled.has(mid)) { stats.duplicate++; continue; }
    handled.add(mid);
    if ((m.categories || []).some((c) => c.toLowerCase() === 'private')) { stats.private++; continue; }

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
      const sigNote = direction === 'in' ? await applySignature(b, m, from, hit, dry, stats) : '';
      const when = direction === 'in' ? m.receivedDateTime : m.sentDateTime || m.receivedDateTime;
      const row = {
        Type: direction === 'in' ? 'Email in' : 'Email out',
        'Date and time': localStamp(when),
        Subject: (m.subject || '(no subject)').slice(0, 250),
        Summary: cleanBody(m.body?.content),
        Notes: `Logged automatically from ${m.mailbox}.\nFrom: ${from}\nTo: ${recipients.join(', ')}\nMessage-ID: ${mid}` + (sigNote ? `\n\n${sigNote}` : ''),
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
