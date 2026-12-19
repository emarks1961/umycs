// Small SeaTable client for the base "Technical Service" (used by technical-cases and submission-created).
const env = (k, d) => process.env[k] ?? d;

async function json(res, what) {
  const text = await res.text();
  if (!res.ok) throw new Error(`${what}: HTTP ${res.status} ${text.slice(0, 300)}`);
  return text ? JSON.parse(text) : {};
}

export class TsBase {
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
