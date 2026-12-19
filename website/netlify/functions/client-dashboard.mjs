// One-page client dashboard, shown as a Website tab in each client's Teams channel.
// GET /api/client-dashboard?b=EU|USA&id=<Clients row id>&k=<key>
// The key is an HMAC of base + row id with DASHBOARD_SECRET, so every client has its own unguessable link.
// The client-folders function writes that link into the CRM column "Dashboard" (Clients table).
// Changing DASHBOARD_SECRET invalidates all links; the next client-folders run writes the new ones.
//
// Environment variables: DASHBOARD_SECRET, SEATABLE_TOKEN_EU, SEATABLE_TOKEN_USA (as the other functions).
// SEATABLE_TOKEN_TS (optional): EU dashboards also list the client's technical service cases.

import { BASES, sqlText } from '../lib/form-to-crm.mjs';
import { keyMatches, collect, renderDashboard, esc } from '../lib/client-dashboard.mjs';
import { casesForClient } from '../lib/technical-cases.mjs';

export const config = { path: '/api/client-dashboard' };

const env = (k, d) => process.env[k] ?? d;

async function json(res, what) {
  const text = await res.text();
  if (!res.ok) throw new Error(`${what}: HTTP ${res.status} ${text.slice(0, 300)}`);
  return text ? JSON.parse(text) : {};
}

async function sqlClient(apiToken) {
  const server = env('SEATABLE_SERVER_URL', 'https://cloud.seatable.io').replace(/\/$/, '');
  const t = await json(await fetch(`${server}/api/v2.1/dtable/app-access-token/`, { headers: { Authorization: `Token ${apiToken}` } }), 'SeaTable token');
  const url = `${server}/api-gateway/api/v2/dtables/${t.dtable_uuid}/sql/`;
  const headers = { Authorization: `Bearer ${t.access_token}`, 'Content-Type': 'application/json' };
  return async (sql) => (await json(await fetch(url, { method: 'POST', headers, body: JSON.stringify({ sql, convert_keys: true }) }), 'SQL')).results || [];
}

const page = (status, body, extra = {}) => new Response(body, {
  status,
  headers: {
    'Content-Type': 'text/html; charset=utf-8',
    'Cache-Control': 'no-store',
    'X-Robots-Tag': 'noindex, nofollow',
    'Referrer-Policy': 'no-referrer',
    // Allowed inside Teams (Umycs dashboard app tab); frame-ancestors overrides the site-wide X-Frame-Options.
    'Content-Security-Policy': "default-src 'none'; style-src 'unsafe-inline'; img-src 'self' data:; frame-ancestors 'self' https://teams.microsoft.com https://*.teams.microsoft.com https://teams.cloud.microsoft https://*.teams.cloud.microsoft https://*.office.com https://*.microsoft.com https://*.microsoft365.com",
    ...extra,
  },
});
const message = (status, text) => page(status, `<!DOCTYPE html><html lang="en"><meta charset="utf-8"><meta name="robots" content="noindex"><title>Client dashboard</title><body style="font-family:sans-serif;padding:24px;color:#2b2b2b">${esc(text)}</body></html>`);

export default async (req) => {
  const q = new URL(req.url).searchParams;
  const b = (q.get('b') || '').toUpperCase();
  const id = q.get('id') || '';
  const base = BASES[b];
  if (!base || !/^[\w-]{10,40}$/.test(id) || !keyMatches(env('DASHBOARD_SECRET'), b, id, q.get('k'))) {
    return message(404, 'This dashboard link is not valid. Open the Dashboard link from the CRM again.');
  }
  try {
    const sql = await sqlClient(env(base.tokenVar));
    const [client] = await sql(`select * from Clients where _id = '${sqlText(id)}' limit 1`);
    if (!client) return message(404, 'This client no longer exists in the CRM.');
    const [contacts, opportunities, interactions, offers] = await Promise.all([
      sql('select _id, Name, Title, email, phone, VIP, Language, Customer from Contacts limit 10000'),
      sql('select Name, Status, Prio, `Estimated value`, `Proposal deadline`, Customer from Opportunities limit 10000'),
      sql('select Type, Subject, Summary, `Date and time`, `Follow-up date`, Contact, Customer from Interactions limit 10000'),
      sql('select Offer, Contact, Products, Status, `Delivery terms` from Offers limit 10000'),
    ]);
    const view = collect(id, { contacts, opportunities, interactions, offers });
    // Technical Service base: its synced client table keeps the CRM row ids, so the links match this id.
    if (b === 'EU' && env('SEATABLE_TOKEN_TS')) {
      try {
        const ts = await sqlClient(env('SEATABLE_TOKEN_TS'));
        view.cases = casesForClient(id, await ts('select _id, `Case no`, `Case`, Status, Opened, `Due date`, Client, Supplier, Products, Recommendation from Cases limit 10000'));
      } catch (e) { console.error('client-dashboard cases:', e.message); }
    }
    const html = renderDashboard({ client, view, crmUrl: base.url, currency: b === 'USA' ? 'USD' : 'EUR' });
    return page(200, html);
  } catch (e) {
    console.error('client-dashboard:', e.message);
    return message(502, 'The CRM could not be reached. Please reload in a minute.');
  }
};
