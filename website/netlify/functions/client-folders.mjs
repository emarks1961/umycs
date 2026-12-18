// Hourly: give every CRM customer with Type "Client" its own folder in Teams, and link it in the CRM.
//
// For each base (CRM & Sales -> team Umycs Clients, CRM USA -> team Umycs USA) it looks for Customers with
// Type = Client and an empty "SharePoint folder". It creates <General channel folder>/<customer name> with the
// standard subfolders, or reuses the folder when it already exists, and writes the folder's link into the CRM.
// The folder then shows under the team's General channel > Files.
//
// Environment variables:
//   MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET   Entra app with Microsoft Graph Sites.ReadWrite.All (application)
//   SEATABLE_TOKEN_EU, SEATABLE_TOKEN_USA          the same read-write tokens as the email logger
//   SEATABLE_SERVER_URL      optional, default https://cloud.seatable.io
//   CLIENT_SITE_EU           optional, default umycsbio.sharepoint.com:/sites/UmycsClients
//   CLIENT_SITE_USA          optional, default umycsbio.sharepoint.com:/sites/UmycsUSA
//   CLIENT_PARENT_FOLDER     optional, default General (the General channel's folder)
//   DRY_RUN                  optional, "1" = log only

import { folderName, SUBFOLDERS } from '../lib/client-folders.mjs';

export const config = { schedule: '20 * * * *' };

const env = (k, d) => process.env[k] ?? d;
const GRAPH = 'https://graph.microsoft.com/v1.0';

async function json(res, what) {
  const text = await res.text();
  if (!res.ok) { const e = new Error(`${what}: HTTP ${res.status} ${text.slice(0, 300)}`); e.status = res.status; throw e; }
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

async function seatable(apiToken, label) {
  const server = env('SEATABLE_SERVER_URL', 'https://cloud.seatable.io').replace(/\/$/, '');
  const j = await json(await fetch(`${server}/api/v2.1/dtable/app-access-token/`, { headers: { Authorization: `Token ${apiToken}` } }), `SeaTable ${label}`);
  const api = `${server}/api-gateway/api/v2/dtables/${j.dtable_uuid}`;
  const headers = { Authorization: `Bearer ${j.access_token}`, 'Content-Type': 'application/json' };
  return {
    sql: async (sql) => (await json(await fetch(`${api}/sql/`, { method: 'POST', headers, body: JSON.stringify({ sql, convert_keys: true }) }), `SQL ${label}`)).results || [],
    update: async (id, row) => json(await fetch(`${api}/rows/`, { method: 'PUT', headers, body: JSON.stringify({ table_name: 'Customers', updates: [{ row_id: id, row }] }) }), `Update ${label}`),
  };
}

function graph(token) {
  const h = { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' };
  return {
    get: async (path) => json(await fetch(GRAPH + path, { headers: h }), `GET ${path}`),
    // Create a folder; when it exists already, return the existing one.
    folder: async (driveId, parentId, name) => {
      const r = await fetch(`${GRAPH}/drives/${driveId}/items/${parentId}/children`, {
        method: 'POST', headers: h, body: JSON.stringify({ name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }),
      });
      if (r.status === 409) return json(await fetch(`${GRAPH}/drives/${driveId}/items/${parentId}:/${encodeURIComponent(name)}`, { headers: h }), `GET ${name}`);
      return json(r, `Create folder ${name}`);
    },
  };
}

export default async () => {
  const dry = env('DRY_RUN') === '1';
  const parentPath = env('CLIENT_PARENT_FOLDER', 'General');
  const bases = [
    ['CRM & Sales', env('SEATABLE_TOKEN_EU'), env('CLIENT_SITE_EU', 'umycsbio.sharepoint.com:/sites/UmycsClients')],
    ['CRM USA', env('SEATABLE_TOKEN_USA'), env('CLIENT_SITE_USA', 'umycsbio.sharepoint.com:/sites/UmycsUSA')],
  ].filter(([, t]) => t);
  const stats = { clients: 0, created: 0, errors: 0 };
  let g;
  for (const [label, token, site] of bases) {
    try {
      const db = await seatable(token, label);
      const todo = await db.sql("select _id, Name, `SharePoint folder` from Customers where `Type` = 'Client' limit 1000");
      const missing = todo.filter((c) => !c['SharePoint folder'] && folderName(c.Name));
      stats.clients += missing.length;
      if (!missing.length) continue;
      g ??= graph(await graphToken());
      const drive = await g.get(`/sites/${site}/drive?$select=id`);
      const parent = await g.get(`/drives/${drive.id}/root:/${encodeURIComponent(parentPath)}?$select=id`);
      for (const c of missing) {
        const name = folderName(c.Name);
        if (dry) { console.log(`[dry run] ${label}: would create ${parentPath}/${name}`); continue; }
        try {
          const f = await g.folder(drive.id, parent.id, name);
          for (const sub of SUBFOLDERS) await g.folder(drive.id, f.id, sub);
          await db.update(c._id, { 'SharePoint folder': f.webUrl });
          stats.created++;
          console.log(`${label}: ${c.Name} -> ${f.webUrl}`);
        } catch (e) { stats.errors++; console.error(`${label} ${c.Name}:`, e.message); }
      }
    } catch (e) { stats.errors++; console.error(`${label}:`, e.message); }
  }
  console.log('client-folders:', JSON.stringify(stats));
};
