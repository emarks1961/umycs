// Overview of all open technical service cases, for an "Umycs dashboard" tab in Teams.
// GET /api/technical-cases?k=<key>   (key = HMAC of "TS:overview" with DASHBOARD_SECRET)
// The technical-cases function writes the full link into the table "Links" of the Technical Service base.
//
// Environment variables: DASHBOARD_SECRET, SEATABLE_TOKEN_TS.

import { esc, keyMatches } from '../lib/client-dashboard.mjs';
import { overviewData, renderOverview } from '../lib/technical-cases.mjs';

export const config = { path: '/api/technical-cases' };

const env = (k, d) => process.env[k] ?? d;

async function json(res, what) {
  const text = await res.text();
  if (!res.ok) throw new Error(`${what}: HTTP ${res.status} ${text.slice(0, 300)}`);
  return text ? JSON.parse(text) : {};
}

async function tsSql(apiToken) {
  const server = env('SEATABLE_SERVER_URL', 'https://cloud.seatable.io').replace(/\/$/, '');
  const t = await json(await fetch(`${server}/api/v2.1/dtable/app-access-token/`, { headers: { Authorization: `Token ${apiToken}` } }), 'SeaTable token');
  const url = `${server}/api-gateway/api/v2/dtables/${t.dtable_uuid}/sql/`;
  const headers = { Authorization: `Bearer ${t.access_token}`, 'Content-Type': 'application/json' };
  return async (sql) => (await json(await fetch(url, { method: 'POST', headers, body: JSON.stringify({ sql, convert_keys: true }) }), 'SQL')).results || [];
}

const page = (status, body) => new Response(body, {
  status,
  headers: {
    'Content-Type': 'text/html; charset=utf-8',
    'Cache-Control': 'no-store',
    'X-Robots-Tag': 'noindex, nofollow',
    'Referrer-Policy': 'no-referrer',
    'Content-Security-Policy': "default-src 'none'; style-src 'unsafe-inline'; img-src 'self' data:; frame-ancestors 'self' https://teams.microsoft.com https://*.teams.microsoft.com https://teams.cloud.microsoft https://*.teams.cloud.microsoft https://*.office.com https://*.microsoft.com https://*.microsoft365.com",
  },
});
const message = (status, text) => page(status, `<!DOCTYPE html><html lang="en"><meta charset="utf-8"><meta name="robots" content="noindex"><title>Technical cases</title><body style="font-family:sans-serif;padding:24px;color:#2b2b2b">${esc(text)}</body></html>`);

export default async (req) => {
  const k = new URL(req.url).searchParams.get('k');
  if (!keyMatches(env('DASHBOARD_SECRET'), 'TS', 'overview', k)) return message(404, 'This link is not valid. Copy it again from the table "Links" in the Technical Service base.');
  if (!env('SEATABLE_TOKEN_TS')) return message(503, 'The Technical Service base is not connected yet (SEATABLE_TOKEN_TS).');
  try {
    const sql = await tsSql(env('SEATABLE_TOKEN_TS'));
    const [cases, log] = await Promise.all([
      sql('select _id, `Case no`, `Case`, Status, Priority, Opened, `Due date`, Client, `End customer`, Supplier, Products, Outcome, _mtime from Cases limit 10000'),
      sql('select `Case`, Date, Step, Summary from `Case log` limit 10000'),
    ]);
    return page(200, renderOverview(overviewData(cases, log)));
  } catch (e) {
    console.error('technical-overview:', e.message);
    return message(502, 'SeaTable could not be reached. Please reload in a minute.');
  }
};
