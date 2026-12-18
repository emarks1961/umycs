// "Prepare offer" button in the CRM (table Offers in "CRM & Sales" and "CRM USA").
// The button opens https://<site>/api/prepare-offer?b=EU|USA&id=<Offer>. This function reads that Offers row
// (contact, products, what to send, notes), creates a draft email with datasheets, sample list and/or a Word
// quotation in the team's mailbox (PJ's for EU, info@ for USA), logs an "Email out" interaction with a
// follow-up date in a week, posts a card in the team's Teams channel and marks the offer "Draft created".
// Nothing is sent to the client: a person reviews and sends the draft.
//
// No secret in the URL: a row can only be processed once (Status "Draft created" is refused), and the only
// effect is a draft in our own mailbox. Same environment variables as submission-created.mjs.

import { BASES, teamsMessage, draftNote, offerInteractionRow, sqlText } from '../lib/form-to-crm.mjs';
import { createReplyDraft, mailboxFor } from '../lib/reply-draft-run.mjs';

export const config = { path: '/api/prepare-offer' };

const env = (k, d) => process.env[k] ?? d;
const OFFERS = 'Offers';
const PORTFOLIO = 'Umycs product portfolio';
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const display = (v) => (Array.isArray(v) ? v.map((x) => x?.display_value ?? x).join(', ') : v ?? '');
const ids = (v) => (Array.isArray(v) ? v.map((x) => x?.row_id).filter(Boolean) : []);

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
  const call = async (method, path, body, what) => json(await fetch(`${api}/${path}/`, { method, headers, body: JSON.stringify(body) }), what);
  return {
    sql: async (sql) => (await call('POST', 'sql', { sql, convert_keys: true }, 'SQL')).results || [],
    insert: async (table, row) => {
      const id = (await call('POST', 'rows', { table_name: table, rows: [row] }, `Insert ${table}`)).row_ids?.[0]?._id;
      if (!id) throw new Error(`Insert ${table}: no row id`);
      return id;
    },
    update: (table, rowId, row) => call('PUT', 'rows', { table_name: table, updates: [{ row_id: rowId, row }] }, `Update ${table}`),
    link: (tableId, otherTableId, linkId, rowId, otherIds) =>
      call('POST', 'links', { table_id: tableId, other_table_id: otherTableId, link_id: linkId, other_rows_ids_map: { [rowId]: otherIds } }, 'Link'),
  };
}

const inList = (list) => list.map((x) => `'${sqlText(x)}'`).join(', ');

/** Reads the offer and everything it links to; returns { row, f, customerId, contactId }. */
export async function loadOffer(db, offerId) {
  const [row] = await db.sql(`select * from \`${OFFERS}\` where \`Offer\` = '${sqlText(offerId)}' limit 1`);
  if (!row) throw new Error(`Offer ${offerId} was not found in the table ${OFFERS}.`);
  const contactId = ids(row.Contact)[0];
  if (!contactId) throw new Error(`Offer ${offerId} has no contact. Pick a contact and click the button again.`);
  const [contact] = await db.sql(`select _id, Name, email, Customer from Contacts where _id = '${sqlText(contactId)}'`);
  if (!contact?.email) throw new Error(`The contact ${display(row.Contact)} has no email address.`);
  const customerId = ids(contact.Customer)[0];
  const [customer] = customerId ? await db.sql(`select _id, Name, Country from Customers where _id = '${sqlText(customerId)}'`) : [];
  // Products is a multiple-select of product names; a link to the portfolio table also works.
  const picked = Array.isArray(row.Products) ? row.Products : String(row.Products || '').split(',').map((s) => s.trim()).filter(Boolean);
  const productIds = ids(picked);
  const products = productIds.length
    ? (await db.sql(`select _id, \`Product name\` from \`${PORTFOLIO}\` where _id in (${inList(productIds)})`)).map((p) => display(p['Product name'])).filter(Boolean)
    : picked.filter((p) => typeof p === 'string');
  const send = Array.isArray(row.Send) ? row.Send : String(row.Send || '').split(',').map((s) => s.trim()).filter(Boolean);
  if (!send.length) throw new Error(`Offer ${offerId}: tick at least one option under Send (information, samples or quotation).`);
  // An offer made from a website request replies to the customer's message; our own Notes only guide the text.
  const fromWebsite = display(row.Source) === 'Website request';
  const notes = String(row.Notes || '').trim();
  const f = {
    origin: fromWebsite ? 'web' : 'offer',
    name: contact.Name || '',
    email: String(contact.email).toLowerCase(),
    company: customer?.Name || '',
    country: display(customer?.Country),
    product: products.join(', '),
    request: send.join(', '),
    message: fromWebsite ? String(row['Customer message'] || '').trim() : notes,
    guidance: fromWebsite ? notes : '',
  };
  const quote = { terms: display(row['Delivery terms']), freight: row['Cost of freight'] };
  return { row, f, quote, customerId, contactId: contact._id };
}

function page(title, body, ok = true) {
  return new Response(`<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${esc(title)}</title><style>body{font-family:system-ui,Arial,sans-serif;max-width:640px;margin:48px auto;padding:0 20px;color:#333}
h1{font-size:22px;color:${ok ? '#2e7d32' : '#c62828'}}a.btn{display:inline-block;margin-top:12px;padding:10px 16px;background:#444;color:#fff;border-radius:6px;text-decoration:none}</style></head>
<body><h1>${esc(title)}</h1>${body}</body></html>`, { status: ok ? 200 : 400, headers: { 'Content-Type': 'text/html; charset=utf-8' } });
}

export default async (req) => {
  const url = new URL(req.url);
  const region = url.searchParams.get('b') === 'USA' ? 'USA' : 'EU';
  const offerId = String(url.searchParams.get('id') || '').trim();
  const base = BASES[region];
  if (!/^[\w-]{1,40}$/.test(offerId)) return page('No offer selected', '<p>Use the "Prepare offer" button on a row of the Offers table.</p>', false);

  let db, offer;
  try {
    const token = env(base.tokenVar);
    if (!token) throw new Error(`${base.tokenVar} is not set in Netlify.`);
    db = await seatable(token);
    offer = await loadOffer(db, offerId);
  } catch (e) {
    console.error(`prepare-offer ${offerId}:`, e.message);
    return page('The offer could not be prepared', `<p>${esc(e.message)}</p>`, false);
  }
  const status = display(offer.row.Status);
  if (status === 'Draft created') {
    return page('This offer was already prepared',
      `<p>${esc(offer.row.Result || '')}</p><p>To prepare it again, set Status back to "New" and click the button again.</p>`, false);
  }

  const { f } = offer;
  const mailbox = mailboxFor(region);
  let d;
  try {
    d = await createReplyDraft(f, region, offer.quote);
    if (!d) throw new Error('Nothing to prepare: tick at least one option under Send.');
  } catch (e) {
    console.error(`prepare-offer ${offerId} draft:`, e.message);
    await db.update(OFFERS, offer.row._id, { Status: 'Failed', Result: e.message.slice(0, 500) }).catch(() => {});
    return page('The draft could not be created', `<p>${esc(e.message)}</p>`, false);
  }
  const note = draftNote(d);

  let logged = 'Logged in the CRM as "Email out" with a follow-up in a week.';
  try {
    const iid = await db.insert('Interactions', offerInteractionRow(f, offerId, mailbox));
    if (offer.customerId) await db.link('0000', 'deGa', 'J26r', iid, [offer.customerId]); // Interactions.Customer
    await db.link('0000', 'lYb8', 'nG6T', iid, [offer.contactId]);                          // Interactions.Contact
  } catch (e) {
    console.error(`prepare-offer ${offerId} interaction:`, e.message);
    logged = `Could not log this in ${base.label} (${e.message.slice(0, 120)}).`;
  }
  await db.update(OFFERS, offer.row._id, { Status: 'Draft created', Result: note.note.slice(0, 500) })
    .catch((e) => console.error(`prepare-offer ${offerId} status:`, e.message));

  const hook = env(base.teamsVar);
  if (hook) {
    await fetch(hook, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(teamsMessage({ ...f, origin: 'offer' }, base, logged, note)) })
      .then(async (r) => { if (!r.ok) console.error(`Teams post failed: HTTP ${r.status} ${(await r.text()).slice(0, 200)}`); })
      .catch((e) => console.error('Teams post failed:', e.message));
  }
  console.log(`offer ${offerId} (${base.label}) -> draft in ${mailbox}`);
  return page('Draft created', `<p>${esc(note.note)}</p><p>${esc(logged)}</p>
<a class="btn" href="${esc(note.webLink)}">Open ${esc(mailbox)} &gt; Drafts</a>`);
};
