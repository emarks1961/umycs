// Runs automatically for every verified (non-spam) Netlify form submission.
// Contact form: requests from the United States or Canada go to the "CRM USA" base and the Umycs USA team,
// all other countries to "CRM & Sales" and the Umycs Clients team.
// In the chosen base it finds or creates the Customer (as Prospect) and the Contact, logs an Interaction
// "Web request" with a follow-up date 2 days later, and posts a card in the team's Teams channel.
//
// Environment variables (Netlify > Project configuration > Environment variables):
//   SEATABLE_TOKEN_EU, SEATABLE_TOKEN_USA   API tokens (read-write) of "CRM & Sales" and "CRM USA" (same as the email logger)
//   TEAMS_WEBHOOK_EU, TEAMS_WEBHOOK_USA     Teams Workflows webhook URLs ("Send webhook alerts to a channel")
//   SEATABLE_SERVER_URL                     optional, default https://cloud.seatable.io
//   plus the variables of netlify/lib/reply-draft-run.mjs for the proposed reply (draft in PJ's mailbox or info@)

import { BASES, regionFor, companyDomain, sqlText, fields, interactionRow, teamsMessage, draftNote, offerRowFromRequest } from '../lib/form-to-crm.mjs';
import { wants } from '../lib/reply-draft.mjs';
import { createReplyDraft } from '../lib/reply-draft-run.mjs';

const env = (k, d) => process.env[k] ?? d;

async function json(res, what) {
  const text = await res.text();
  if (!res.ok) throw new Error(`${what}: HTTP ${res.status} ${text.slice(0, 300)}`);
  return text ? JSON.parse(text) : {};
}

async function seatable(apiToken) {
  const server = env('SEATABLE_SERVER_URL', 'https://cloud.seatable.io').replace(/\/$/, '');
  const t = await json(await fetch(`${server}/api/v2.1/dtable/app-access-token/`, { headers: { Authorization: `Token ${apiToken}` } }), 'SeaTable token');
  const api = `${server}/api-gateway/api/v2/dtables/${t.dtable_uuid}`;
  const headers = { Authorization: `Bearer ${t.access_token}`, 'Content-Type': 'application/json' };
  const post = async (path, body, what) => json(await fetch(`${api}/${path}/`, { method: 'POST', headers, body: JSON.stringify(body) }), what);
  return {
    sql: async (sql) => (await post('sql', { sql, convert_keys: true }, 'SQL')).results || [],
    insert: async (table, row) => {
      const id = (await post('rows', { table_name: table, rows: [row] }, `Insert ${table}`)).row_ids?.[0]?._id;
      if (!id) throw new Error(`Insert ${table}: no row id`);
      return id;
    },
    link: (tableId, otherTableId, linkId, rowId, otherIds) =>
      post('links', { table_id: tableId, other_table_id: otherTableId, link_id: linkId, other_rows_ids_map: { [rowId]: otherIds } }, 'Link'),
  };
}

async function writeToCrm(db, f, payload) {
  const domain = companyDomain(f.email);
  const today = new Date().toISOString().slice(0, 10);

  const cust = await db.sql(
    `select _id from Customers where Name = '${sqlText(f.company)}'` +
    (domain ? ` or \`Company website\` like '%${sqlText(domain)}%'` : '') + ' order by _ctime limit 1');
  let customerId = cust[0]?._id;
  const newCustomer = !customerId;
  if (newCustomer) {
    customerId = await db.insert('Customers', {
      Name: f.company || f.name, Type: 'Prospect', Status: 'Prospect', Country: f.country,
      'Company website': domain, Notes: `Created from the website contact form on ${today}`,
    });
  }

  const cont = await db.sql(`select _id from Contacts where email ilike '${sqlText(f.email)}' order by _ctime limit 1`);
  let contactId = cont[0]?._id;
  const newContact = !contactId;
  if (newContact) {
    contactId = await db.insert('Contacts', { Name: f.name, email: f.email, Notes: `Created from the website contact form on ${today}. Country: ${f.country}` });
    await db.link('lYb8', 'deGa', '70cC', contactId, [customerId]); // Contacts.Customer
  }

  const interactionId = await db.insert('Interactions', interactionRow(f, payload.created_at, payload.id));
  await db.link('0000', 'deGa', 'J26r', interactionId, [customerId]); // Interactions.Customer
  await db.link('0000', 'lYb8', 'nG6T', interactionId, [contactId]);  // Interactions.Contact
  return { newCustomer, newContact, contactId };
}

/** Creates an Offers row for a quotation request; returns its offer number. */
async function createOffer(db, base, f, contactId) {
  const rowId = await db.insert('Offers', offerRowFromRequest(f));
  if (contactId) await db.link(base.offers.table, 'lYb8', base.offers.contactLink, rowId, [contactId]); // Offers.Contact
  const [row] = await db.sql(`select Offer from Offers where _id = '${sqlText(rowId)}'`);
  return row?.Offer || '';
}

export default async (req) => {
  const { payload = {} } = await req.json();
  if (payload.form_name !== 'contact') return;

  const f = fields(payload.data);
  const region = regionFor(f.country);
  const base = BASES[region];

  let outcome, db, crm;
  try {
    const token = env(base.tokenVar);
    if (!token) throw new Error(`${base.tokenVar} is not set`);
    db = await seatable(token);
    const r = crm = await writeToCrm(db, f, payload);
    outcome = `Logged in ${base.label} as a Web request with a follow-up in 2 days` +
      `${r.newCustomer ? '; new Prospect created' : ''}${r.newContact ? '; new contact created' : ''}.`;
  } catch (e) {
    console.error(`CRM write failed (${base.label}):`, e.message);
    outcome = `Could not log this in ${base.label} automatically (${e.message.slice(0, 120)}). Please add it by hand.`;
  }

  // A quotation needs delivery terms and freight cost first: it becomes an Offers row in the CRM, and
  // "Prepare offer" there makes the complete draft. Other requests get a proposed reply right away,
  // saved as a draft (PJ's mailbox for Umycs Clients, info@ for Umycs USA) to review and send.
  let draft = null;
  if (wants(f.request).quote && crm) {
    try {
      const offer = await createOffer(db, base, f, crm.contactId);
      draft = {
        note: `Quotation requested: open offer ${offer} in ${base.label} > Offers, fill in Delivery terms and ` +
          `Cost of freight, then click Prepare offer. The draft with everything requested is made then.`,
        offerUrl: `${base.url}?tid=${base.offers.table}`,
      };
    } catch (e) {
      console.error('Offer row failed:', e.message);
      draft = { note: `Quotation requested, but the offer could not be added to ${base.label} > Offers (${e.message.slice(0, 120)}). Please add it by hand.` };
    }
  } else try {
    const d = await createReplyDraft(f, region);
    draft = draftNote(d);
  } catch (e) {
    console.error('Reply draft failed:', e.message);
    draft = draftNote({ error: e.message });
  }

  const hook = env(base.teamsVar);
  if (hook) {
    try {
      const r = await fetch(hook, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(teamsMessage(f, base, outcome, draft)) });
      if (!r.ok) console.error(`Teams post failed: HTTP ${r.status} ${(await r.text()).slice(0, 200)}`);
    } catch (e) { console.error('Teams post failed:', e.message); }
  } else {
    console.error(`${base.teamsVar} is not set; no Teams notification sent`);
  }
  console.log(`submission ${payload.id} (${f.country}) -> ${base.label}: ${outcome}`);
};
