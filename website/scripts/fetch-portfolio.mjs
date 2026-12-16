// Fetches the active Portfolio rows from the SeaTable PDM base at build time.
// Needs SEATABLE_API_TOKEN (a read-only base API token for the PDM base) and
// optionally SEATABLE_SERVER_URL. Without a token the committed snapshot in
// src/data/portfolio.raw.json is used unchanged.
import { writeFile } from 'node:fs/promises';

const token = process.env.SEATABLE_API_TOKEN;
const server = (process.env.SEATABLE_SERVER_URL || 'https://cloud.seatable.io').replace(/\/$/, '');
const out = new URL('../src/data/portfolio.raw.json', import.meta.url);

const COLUMNS = [
  'ID', 'Industry', 'Sequence', 'Product Type', 'Product name', 'Application',
  'Description', 'GM Status', 'Physical form', 'Activity', 'Shelf Life (Months)',
  'Storage Conditions', 'Dietary Information', 'Allergens', 'Pack Size (kg)',
];

if (!token) {
  console.log('[portfolio] No SEATABLE_API_TOKEN set, using the committed snapshot.');
  process.exit(0);
}

try {
  const authRes = await fetch(`${server}/api/v2.1/dtable/app-access-token/`, {
    headers: { Authorization: `Token ${token}` },
  });
  if (!authRes.ok) throw new Error(`access token request failed: ${authRes.status}`);
  const { access_token, dtable_uuid } = await authRes.json();

  const sql = `select ${COLUMNS.map((c) => `\`${c}\``).join(', ')} from \`Portfolio\` where \`Active\` = true order by \`Sequence\` limit 10000`;
  const sqlRes = await fetch(`${server}/api-gateway/api/v2/dtables/${dtable_uuid}/sql/`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${access_token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({ sql, convert_keys: true }),
  });
  if (!sqlRes.ok) throw new Error(`SQL request failed: ${sqlRes.status}`);
  const { results } = await sqlRes.json();
  if (!Array.isArray(results) || results.length === 0) throw new Error('no rows returned');

  await writeFile(out, JSON.stringify(results, null, 1));
  console.log(`[portfolio] Wrote ${results.length} rows from SeaTable.`);
} catch (err) {
  // Never break the deploy because SeaTable is unreachable: keep the snapshot.
  console.warn(`[portfolio] Could not refresh from SeaTable (${err.message}), using the committed snapshot.`);
}
