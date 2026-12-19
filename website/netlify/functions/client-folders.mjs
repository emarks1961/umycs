// Hourly (minute 20): customer folders in Teams, grouped by CRM Type, and filing of meeting notes.
//
// 1. Folders. CRM & Sales -> team Umycs Clients, CRM USA -> team Umycs USA. Every Customer gets
//    General/<Clients|Prospects|Suppliers|Labs|Partners|Other>/<customer name> with the
//    standard subfolders, and the link in "SharePoint folder". An existing folder is reused; when the Type
//    changes, the folder (with its files) moves to the new group and the link is updated. Every customer gets a
//    folder: Prospects in Prospects, no Type in Other.
// 2. Meeting notes. New .docx files in Umycs BV > Meetings/<date title> (the automatic Teams meeting notes) are read;
//    when they name exactly one customer (customer name, or the full name of one of its contacts), the meeting's
//    folder content MOVES to <customer>/02 Meeting notes/<date title> and a "Meeting" Interaction is logged.
//    Internal meetings (no single customer) stay in Umycs BV > Meetings.
// 3. Dashboard links. With DASHBOARD_SECRET set, every client's secret dashboard link (client-dashboard.mjs)
//    is written into Clients."Dashboard".
//
// Environment variables:
//   MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET   Entra app with Microsoft Graph Sites.ReadWrite.All (application)
//   SEATABLE_TOKEN_EU, SEATABLE_TOKEN_USA          the same read-write tokens as the email logger
//   SEATABLE_SERVER_URL      optional, default https://cloud.seatable.io
//   CLIENT_SITE_EU           optional, default umycsbio.sharepoint.com:/sites/UmycsClients
//   CLIENT_SITE_USA          optional, default umycsbio.sharepoint.com:/sites/UmycsUSA
//   CLIENT_PARENT_FOLDER     optional, default General (the General channel's folder)
//   MEETING_NOTES_SITE       optional, default umycsbio.sharepoint.com:/sites/UmycsBV
//   MEETING_NOTES_FOLDER     optional, default Meetings
//   MEETING_LOOKBACK_MINUTES optional, default 90
//   DASHBOARD_SECRET         optional: long random text; turns on the client dashboard links
//   CLIENT_CHANNELS          optional, "1" = create client channels in Teams (needs the Graph permissions below)
//   CLIENT_CHANNEL_TYPES     optional, default Client,Supplier,Lab,Partner
//   TEAM_ID_EU, TEAM_ID_USA  optional, default Umycs Clients / Umycs USA
//   DASHBOARD_APP_ID         optional, default the id in teams-app/manifest.json
//   Channels need (application): Channel.Create, Channel.ReadBasic.All, TeamsTab.ReadWrite.All,
//   TeamsAppInstallation.ReadWriteForTeam.All
//   DRY_RUN                  optional, "1" = log only

import { dashboardUrl } from '../lib/client-dashboard.mjs';
import { channelName, channelTypes, wantsChannel, findChannel, websiteTab, dashboardTab, channelLink, firstSortIndex } from '../lib/client-channels.mjs';
import { BASES } from '../lib/form-to-crm.mjs';
import { folderName, groupFor, SUBFOLDERS, docxText, meetingCustomer, meetingFolderName } from '../lib/client-folders.mjs';
import { localStamp } from '../lib/email-crm-match.mjs';

export const config = { schedule: '20 * * * *' };

const env = (k, d) => process.env[k] ?? d;
const GRAPH = 'https://graph.microsoft.com/v1.0';
// Graph addresses a site by path as host:/sites/Name: (the closing colon is required before /drive).
const sitePath = (site) => (site.includes(':/') && !site.endsWith(':') ? `${site}:` : site);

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
  const call = async (method, path, body, what) => json(await fetch(api + path, { method, headers, body: JSON.stringify(body) }), `${what} ${label}`);
  return {
    label,
    sql: async (sql) => (await call('POST', '/sql/', { sql, convert_keys: true }, 'SQL')).results || [],
    update: (table, id, row) => call('PUT', '/rows/', { table_name: table, updates: [{ row_id: id, row }] }, `Update ${table}`),
    insert: async (table, row) => (await call('POST', '/rows/', { table_name: table, rows: [row] }, `Insert ${table}`)).row_ids?.[0]?._id,
    link: (tableId, otherId, linkId, id, ids) => call('POST', '/links/', { table_id: tableId, other_table_id: otherId, link_id: linkId, other_rows_ids_map: { [id]: ids } }, 'Link'),
  };
}

function graph(token) {
  const h = { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' };
  const g = {
    get: async (path) => json(await fetch(GRAPH + path, { headers: h }), `GET ${path}`),
    post: async (path, body) => json(await fetch(GRAPH + path, { method: 'POST', headers: h, body: JSON.stringify(body) }), `POST ${path}`),
    beta: async (path, method = 'GET', body) => json(await fetch(GRAPH.replace('/v1.0', '/beta') + path, { method, headers: h, body: body && JSON.stringify(body) }), `${method} beta ${path}`),
    list: async (path) => {
      const out = [];
      for (let url = GRAPH + path; url;) {
        const j = await json(await fetch(url, { headers: h }), `GET ${path}`);
        out.push(...(j.value || []));
        url = j['@odata.nextLink'];
      }
      return out;
    },
    bytes: async (path) => {
      const r = await fetch(GRAPH + path, { headers: { Authorization: h.Authorization } });
      if (!r.ok) throw new Error(`GET ${path}: HTTP ${r.status}`);
      return Buffer.from(await r.arrayBuffer());
    },
    child: async (driveId, parentId, name) => {
      try { return await g.get(`/drives/${driveId}/items/${parentId}:/${encodeURIComponent(name)}`); } catch (e) { if (e.status === 404) return null; throw e; }
    },
    // Create a folder; when it exists already, return the existing one.
    folder: async (driveId, parentId, name) => {
      const r = await fetch(`${GRAPH}/drives/${driveId}/items/${parentId}/children`, {
        method: 'POST', headers: h, body: JSON.stringify({ name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }),
      });
      if (r.status === 409) return g.child(driveId, parentId, name);
      return json(r, `Create folder ${name}`);
    },
    move: async (driveId, itemId, newParentId) => json(await fetch(`${GRAPH}/drives/${driveId}/items/${itemId}`, {
      method: 'PATCH', headers: h, body: JSON.stringify({ parentReference: { id: newParentId } }),
    }), 'Move folder'),
    // Item behind a SharePoint web link.
    byUrl: async (url) => {
      const id = 'u!' + Buffer.from(url).toString('base64').replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
      try { return await g.get(`/shares/${id}/driveItem?$select=id,name,webUrl,parentReference,folder`); } catch (e) { if (e.status === 404) return null; throw e; }
    },
    // Copy and wait until the copy exists (Graph copies asynchronously). 409 = already there.
    copy: async (driveId, itemId, target, name) => {
      const r = await fetch(`${GRAPH}/drives/${driveId}/items/${itemId}/copy?@microsoft.graph.conflictBehavior=fail`, {
        method: 'POST', headers: h, body: JSON.stringify({ parentReference: { driveId: target.driveId, id: target.id }, name }),
      });
      if (r.status === 409) return 'exists';
      if (r.status !== 202) await json(r, `Copy ${name}`);
      const monitor = r.headers.get('location');
      for (let i = 0; monitor && i < 10; i++) {
        const m = await (await fetch(monitor)).json().catch(() => ({}));
        if (m.status === 'completed') return 'copied';
        if (m.status === 'failed') throw new Error(`Copy ${name} failed`);
        await new Promise((ok) => setTimeout(ok, 1500));
      }
      // No monitor or still running: check that the copy is there before anyone deletes the original.
      return (await g.child(target.driveId, target.id, name)) ? 'copied' : 'pending';
    },
    remove: async (driveId, itemId) => {
      const r = await fetch(`${GRAPH}/drives/${driveId}/items/${itemId}`, { method: 'DELETE', headers: h });
      if (!r.ok && r.status !== 404) await json(r, 'Delete');
    },
  };
  return g;
}

async function syncFolders(g, db, site, parentPath, dry, stats) {
  const customers = await db.sql('select _id, Name, `Type`, `SharePoint folder` from Clients limit 1000');
  const wanted = customers.filter((c) => groupFor(c.Type) && folderName(c.Name));
  if (!wanted.length) return;
  const drive = await g.get(`/sites/${sitePath(site)}/drive?$select=id`);
  const parent = await g.get(`/drives/${drive.id}/root:/${encodeURIComponent(parentPath)}?$select=id`);
  const groups = {};
  const groupFolder = async (grp) => (groups[grp] ??= await g.folder(drive.id, parent.id, grp));
  for (const c of wanted) {
    const grp = groupFor(c.Type);
    const name = folderName(c.Name);
    try {
      const current = c['SharePoint folder'] ? await g.byUrl(c['SharePoint folder']) : null;
      if (current && current.parentReference?.driveId === drive.id) {
        const gf = await groupFolder(grp);
        if (current.parentReference.id === gf.id) continue; // already in the right group
        if (dry) { console.log(`[dry run] ${db.label}: would move ${current.name} to ${parentPath}/${grp}`); continue; }
        const moved = await g.move(drive.id, current.id, gf.id);
        await db.update('Clients', c._id, { 'SharePoint folder': moved.webUrl });
        stats.moved++;
        console.log(`${db.label}: moved ${c.Name} -> ${moved.webUrl}`);
        continue;
      }
      if (current) continue; // a folder somewhere else (another site): leave it as the user set it
      if (dry) { console.log(`[dry run] ${db.label}: would create ${parentPath}/${grp}/${name}`); continue; }
      const gf = await groupFolder(grp);
      const f = await g.folder(drive.id, gf.id, name);
      for (const sub of SUBFOLDERS) await g.folder(drive.id, f.id, sub);
      await db.update('Clients', c._id, { 'SharePoint folder': f.webUrl });
      stats.created++;
      console.log(`${db.label}: ${c.Name} -> ${f.webUrl}`);
    } catch (e) { stats.errors++; console.error(`${db.label} ${c.Name}:`, e.message); }
  }
}

async function fileMeetingNotes(g, dbs, dry, stats) {
  const site = env('MEETING_NOTES_SITE', 'umycsbio.sharepoint.com:/sites/UmycsBV');
  const folderPath = env('MEETING_NOTES_FOLDER', 'Meetings');
  const since = Date.now() - Number(env('MEETING_LOOKBACK_MINUTES', 90)) * 60000;
  const drive = await g.get(`/sites/${sitePath(site)}/drive?$select=id`);
  // Notes sit in one folder per meeting ("<date> <title>"), or loose in the folder itself.
  const sel = '$select=id,name,createdDateTime,lastModifiedDateTime,webUrl,file,folder&$top=200';
  const list = await g.get(`/drives/${drive.id}/root:/${encodeURIComponent(folderPath)}:/children?${sel}`);
  const items = [...(list.value || [])];
  for (const d of list.value || []) {
    if (!d.folder || Date.parse(d.lastModifiedDateTime || d.createdDateTime) < since) continue;
    const sub = await g.get(`/drives/${drive.id}/items/${d.id}/children?${sel}`);
    for (const x of sub.value || []) items.push({ ...x, meeting: d, siblings: sub.value });
  }
  const files = items.filter((f) => f.file && /\.docx$/i.test(f.name) && Date.parse(f.createdDateTime) >= since);
  if (!files.length) return;

  // Customers of both bases that have a folder, with their contacts.
  const customers = [];
  const contacts = [];
  for (const db of dbs) {
    const [cs, ps] = await Promise.all([
      db.sql('select _id, Name, `SharePoint folder` from Clients limit 1000'),
      db.sql('select Name, Customer from Contacts limit 10000'),
    ]);
    for (const c of cs) if (c['SharePoint folder']) customers.push({ key: `${db.label}|${c._id}`, Name: c.Name, db, id: c._id, url: c['SharePoint folder'] });
    for (const p of ps) contacts.push({ Name: p.Name, customerKeys: (p.Customer || []).map((l) => `${db.label}|${l.row_id || l}`) });
  }
  const doneMeetings = new Set();
  for (const f of files) {
    if (f.meeting && doneMeetings.has(f.meeting.id)) continue; // one move per meeting folder
    stats.notes++;
    try {
      const text = docxText(await g.bytes(`/drives/${drive.id}/items/${f.id}/content`));
      const key = meetingCustomer(f.name, text, customers, contacts);
      if (!key) { console.log(`Meeting notes "${f.name}": no single customer recognised`); continue; }
      const c = customers.find((x) => x.key === key);
      const logged = await c.db.sql(`select _id from Interactions where Notes like '%${f.id}%' limit 1`);
      if (logged.length) continue;
      const folder = await g.byUrl(c.url);
      const target = folder && await g.child(folder.parentReference.driveId, folder.id, '02 Meeting notes');
      if (!target) { stats.errors++; console.error(`Meeting notes "${f.name}": no 02 Meeting notes folder for ${c.Name}`); continue; }
      // Client meeting: move the meeting's folder content (or the loose file) to
      // <client>/02 Meeting notes/<date title>/ and remove it from Umycs BV > Meetings.
      const meetingName = f.meeting ? f.meeting.name : meetingFolderName(f.name);
      if (dry) { console.log(`[dry run] meeting notes "${f.name}" -> ${c.Name} > 02 Meeting notes > ${meetingName}`); continue; }
      const clientDrive = folder.parentReference.driveId;
      const dest = await g.folder(clientDrive, target.id, meetingName);
      const toMove = f.meeting ? f.siblings.filter((x) => x.file) : [f];
      let allCopied = true;
      for (const x of toMove) {
        const res = await g.copy(drive.id, x.id, { driveId: clientDrive, id: dest.id }, x.name);
        if (res === 'pending') allCopied = false;
      }
      if (f.meeting) doneMeetings.add(f.meeting.id);
      if (!allCopied) { console.error(`Meeting notes "${f.name}": copy not confirmed yet, next run finishes the move`); continue; }
      if (f.meeting) await g.remove(drive.id, f.meeting.id); else await g.remove(drive.id, f.id);
      const row = await c.db.insert('Interactions', {
        Type: 'Meeting',
        'Date and time': localStamp(f.createdDateTime),
        Subject: f.name.replace(/\.docx$/i, '').slice(0, 250),
        Summary: text.slice(0, 1500),
        Notes: `Meeting notes moved to ${c.Name} > 02 Meeting notes > ${meetingName}.\nFolder: ${dest.webUrl || ''}\nFile id: ${f.id}`,
      });
      await c.db.link('0000', 'deGa', 'J26r', row, [c.id]); // Interactions.Customer
      stats.filed++;
      console.log(`Meeting notes "${f.name}" -> ${c.Name}`);
    } catch (e) { stats.errors++; console.error(`Meeting notes "${f.name}":`, e.message); }
  }
}

// 4. One Teams channel per client (CLIENT_CHANNELS=1). Types in CLIENT_CHANNEL_TYPES get a standard channel in the
//    team of their CRM (EU -> Umycs Clients, USA -> Umycs USA) with the tabs Dashboard (Umycs dashboard app),
//    Client folder and CRM. An existing channel with the same name is reused (only a missing Dashboard tab is added).
//    The channel link is kept in Clients."Teams channel", so a later rename of the client does not make a new channel.
export async function syncChannels(g, db, dry, stats) {
  const code = db.label === 'CRM USA' ? 'USA' : 'EU';
  const teamId = env(`TEAM_ID_${code}`, code === 'USA' ? '27a74f3f-8dbd-4c48-84b1-f01ce04611b0' : '4e6e9a5e-afd5-4bb7-bdb0-13b022f627f3');
  const types = channelTypes(env('CLIENT_CHANNEL_TYPES', 'Client,Supplier,Lab,Partner'));
  const rows = (await db.sql('select _id, Name, `Type`, `SharePoint folder`, Dashboard, `Teams channel` from Clients limit 1000'))
    .filter((r) => wantsChannel(r, types));
  if (!rows.length) return;
  const channels = await g.list(`/teams/${teamId}/channels?$select=id,displayName,webUrl,membershipType`);
  const appId = env('DASHBOARD_APP_ID', '9321656c-0d28-45b0-ac1c-69ce087f96df');
  const catalogId = await dashboardCatalogId(g, teamId, appId, dry);
  for (const r of rows) {
    try {
      let ch = findChannel(r, channels);
      const created = !ch;
      if (created) {
        if (dry) { console.log(`[dry run] ${db.label}: would create channel ${channelName(r.Name)}`); continue; }
        ch = await g.post(`/teams/${teamId}/channels`, { displayName: channelName(r.Name), description: `${r.Type}: ${r.Name}. Created from the CRM.`, membershipType: 'standard' });
        channels.push(ch);
        stats.channels++;
        console.log(`${db.label}: channel ${ch.displayName} created`);
      }
      const tabsPath = `/teams/${teamId}/channels/${encodeURIComponent(ch.id)}/tabs`;
      const tabs = await g.list(`${tabsPath}?$expand=teamsApp`);
      const add = [];
      if (catalogId && r.Dashboard && !tabs.some((t) => t.teamsApp?.id === catalogId)) add.push(dashboardTab(catalogId, r.Dashboard, r._id));
      if (created && r['SharePoint folder']) add.push(websiteTab('Client folder', r['SharePoint folder']));
      if (created) add.push(websiteTab('CRM', BASES[code].url));
      for (const tab of add) {
        if (dry) { console.log(`[dry run] ${db.label}: would add tab ${tab.displayName} to ${ch.displayName}`); continue; }
        const t = await g.post(tabsPath, tab);
        tabs.push({ ...t, teamsApp: { id: tab.displayName === 'Dashboard' ? catalogId : t?.teamsApp?.id } });
        stats.tabs++;
      }
      // The CRM link opens the Dashboard tab directly (Teams always opens a channel itself on Posts).
      const dash = catalogId && tabs.find((t) => t.teamsApp?.id === catalogId);
      const link = channelLink(ch, dash);
      if (link && r['Teams channel'] !== link && !dry) await db.update('Clients', r._id, { 'Teams channel': link });
      // Dashboard as the first tab after Posts (Graph beta sortOrderIndex; skipped for the rest of the run if refused).
      if (dash && !dry && syncChannels.ordering !== false) {
        try {
          const beta = (await g.beta(tabsPath)).value || [];
          const index = firstSortIndex(beta.find((t) => t.id === dash.id), beta);
          if (index !== null) { await g.beta(`${tabsPath}/${encodeURIComponent(dash.id)}`, 'PATCH', { sortOrderIndex: index }); stats.tabs++; }
        } catch (e) { syncChannels.ordering = false; console.log(`Tab order not changed: ${e.message.slice(0, 200)}`); }
      }
    } catch (e) { stats.errors++; console.error(`${db.label} channel ${r.Name}:`, e.message); }
  }
}

// Catalog id of the Umycs dashboard app in this team; installs it in the team when another team already has it.
async function dashboardCatalogId(g, teamId, appId, dry) {
  const find = async (tid) => (await g.list(`/teams/${tid}/installedApps?$expand=teamsApp`)).find((a) => a.teamsApp?.externalId === appId)?.teamsApp?.id;
  const here = await find(teamId);
  if (here) return here;
  for (const tid of [env('TEAM_ID_EU', '4e6e9a5e-afd5-4bb7-bdb0-13b022f627f3'), env('TEAM_ID_USA', '27a74f3f-8dbd-4c48-84b1-f01ce04611b0')]) {
    if (tid === teamId) continue;
    const id = await find(tid).catch(() => null);
    if (!id) continue;
    if (!dry) await g.post(`/teams/${teamId}/installedApps`, { 'teamsApp@odata.bind': `https://graph.microsoft.com/v1.0/appCatalogs/teamsApps/${id}` });
    return id;
  }
  console.log('Umycs dashboard app is not installed in any team yet: channels get no Dashboard tab');
  return null;
}

// Writes each client's dashboard link (see client-dashboard.mjs) into Clients."Dashboard" when it differs.
async function syncDashboardLinks(db, dry, stats) {
  const secret = env('DASHBOARD_SECRET');
  const site = env('URL');
  if (!secret || !site) return;
  const code = db.label === 'CRM USA' ? 'USA' : 'EU';
  const rows = await db.sql('select _id, Dashboard from Clients limit 1000');
  for (const r of rows) {
    const url = dashboardUrl(site, secret, code, r._id);
    if (r.Dashboard === url) continue;
    if (dry) { console.log(`[dry run] ${db.label}: dashboard link for ${r._id}`); continue; }
    await db.update('Clients', r._id, { Dashboard: url });
    stats.dashboards++;
  }
}

export default async () => {
  const dry = env('DRY_RUN') === '1';
  const parentPath = env('CLIENT_PARENT_FOLDER', 'General');
  const bases = [
    ['CRM & Sales', env('SEATABLE_TOKEN_EU'), env('CLIENT_SITE_EU', 'umycsbio.sharepoint.com:/sites/UmycsClients')],
    ['CRM USA', env('SEATABLE_TOKEN_USA'), env('CLIENT_SITE_USA', 'umycsbio.sharepoint.com:/sites/UmycsUSA')],
  ].filter(([, t]) => t);
  const stats = { created: 0, moved: 0, notes: 0, filed: 0, dashboards: 0, channels: 0, tabs: 0, errors: 0 };
  syncChannels.ordering = undefined;
  const g = graph(await graphToken());
  const dbs = [];
  for (const [label, token, site] of bases) {
    try {
      const db = await seatable(token, label);
      dbs.push(db);
      await syncFolders(g, db, site, parentPath, dry, stats);
    } catch (e) { stats.errors++; console.error(`${label}:`, e.message); }
  }
  for (const db of dbs) {
    try { await syncDashboardLinks(db, dry, stats); } catch (e) { stats.errors++; console.error(`${db.label} dashboard links:`, e.message); }
    if (env('CLIENT_CHANNELS') === '1') {
      try { await syncChannels(g, db, dry, stats); } catch (e) { stats.errors++; console.error(`${db.label} channels:`, e.message); }
    }
  }
  try { await fileMeetingNotes(g, dbs, dry, stats); } catch (e) { stats.errors++; console.error('Meeting notes:', e.message); }
  console.log('client-folders:', JSON.stringify(stats));
};
