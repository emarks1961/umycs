// Pure helpers for the one-page client dashboard (netlify/functions/client-dashboard.mjs).
import { createHmac, timingSafeEqual } from 'node:crypto';

/** Secret key for one client: HMAC of base + row id, so no key has to be stored anywhere. */
export function dashboardKey(secret, base, rowId) {
  return createHmac('sha256', String(secret)).update(`${base}:${rowId}`).digest('base64url').slice(0, 32);
}

export function keyMatches(secret, base, rowId, key) {
  if (!secret || !key) return false;
  const a = Buffer.from(dashboardKey(secret, base, rowId));
  const b = Buffer.from(String(key));
  return a.length === b.length && timingSafeEqual(a, b);
}

export function dashboardUrl(siteUrl, secret, base, rowId) {
  const u = new URL('/api/client-dashboard', siteUrl);
  u.searchParams.set('b', base);
  u.searchParams.set('id', rowId);
  u.searchParams.set('k', dashboardKey(secret, base, rowId));
  return u.toString();
}

export const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const linkIds = (v) => (Array.isArray(v) ? v.map((x) => x?.row_id ?? x).filter(Boolean) : []);
const names = (v) => (Array.isArray(v) ? v.map((x) => x?.display_value ?? x).filter(Boolean).join(', ') : String(v ?? ''));
const day = (v) => (v ? String(v).replace('T', ' ').slice(0, 10) : '');
const stamp = (v) => (v ? String(v).replace('T', ' ').slice(0, 16) : '');
const short = (s, n) => { const t = String(s ?? '').replace(/\s+/g, ' ').trim(); return t.length > n ? `${t.slice(0, n - 1)}…` : t; };
const money = (n, cur) => (Number.isFinite(Number(n)) && n !== null && n !== '' ? `${cur} ${Number(n).toLocaleString('en-GB', { maximumFractionDigits: 0 })}` : '');
const safeUrl = (u) => (/^https?:\/\//i.test(String(u ?? '')) ? String(u) : '');
// Same as caseUrl / caseNo in technical-cases.mjs (kept here to avoid a circular import).
const caseLink = (rowId) => `https://cloud.seatable.io/workspace/120405/dtable/Technical%20Service/?tid=0000&vid=0000&row-id=${encodeURIComponent(rowId)}`;
const caseNumber = (r) => (r['Case no'] ? `TS-${String(r['Case no']).replace(/^TS-/, '').padStart(4, '0')}` : '');
const OPEN = (s) => !/^closed/i.test(String(s ?? ''));

/**
 * Picks the client's rows out of whole-table reads.
 * data = { client, contacts, opportunities, interactions, offers } (arrays of SeaTable rows, convert_keys)
 */
export function collect(clientId, data, today = new Date()) {
  const has = (row, col) => linkIds(row[col]).includes(clientId);
  const contacts = data.contacts.filter((r) => has(r, 'Customer')).sort((a, b) => Number(!!b.VIP) - Number(!!a.VIP) || String(a.Name).localeCompare(String(b.Name)));
  const contactIds = new Set(contacts.map((c) => c._id));
  const opportunities = data.opportunities.filter((r) => has(r, 'Customer'));
  const interactions = data.interactions.filter((r) => has(r, 'Customer'))
    .sort((a, b) => String(b['Date and time'] ?? '').localeCompare(String(a['Date and time'] ?? '')));
  const offers = data.offers.filter((r) => linkIds(r.Contact).some((id) => contactIds.has(id)))
    .sort((a, b) => Number(b.Offer ?? 0) - Number(a.Offer ?? 0));
  const todayIso = today.toISOString().slice(0, 10);
  const followUps = interactions.filter((r) => r['Follow-up date'])
    .map((r) => ({ ...r, due: day(r['Follow-up date']), overdue: day(r['Follow-up date']) <= todayIso }))
    .filter((r) => r.due >= new Date(today.getTime() - 60 * 864e5).toISOString().slice(0, 10))
    .sort((a, b) => a.due.localeCompare(b.due));
  const since30 = new Date(today.getTime() - 30 * 864e5).toISOString().slice(0, 10);
  const open = opportunities.filter((o) => OPEN(o.Status));
  return {
    contacts, opportunities, interactions, offers, followUps,
    stats: {
      openOpportunities: open.length,
      pipeline: open.reduce((s, o) => s + (Number(o['Estimated value']) || 0), 0),
      dueNow: followUps.filter((f) => f.overdue).length,
      lastContact: day(interactions[0]?.['Date and time']),
      last30: interactions.filter((r) => day(r['Date and time']) >= since30).length,
    },
  };
}

const table = (head, rows, empty) => (rows.length
  ? `<table><thead><tr>${head.map((h) => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${rows.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join('')}</tr>`).join('')}</tbody></table>`
  : `<p class="empty">${esc(empty)}</p>`);

/**
 * Sections per CRM Type. A section left out for a type still shows when it has rows, so no data is ever hidden.
 * Clients and prospects see everything; suppliers and labs have no sales sections; partners get no offers.
 */
export const SECTIONS_BY_TYPE = {
  Client: ['followUps', 'contacts', 'opportunities', 'offers', 'cases', 'interactions'],
  Prospect: ['followUps', 'contacts', 'opportunities', 'offers', 'cases', 'interactions'],
  Supplier: ['followUps', 'contacts', 'cases', 'interactions'],
  Lab: ['followUps', 'contacts', 'cases', 'interactions'],
  Partner: ['followUps', 'contacts', 'opportunities', 'cases', 'interactions'],
};
const ALL_SECTIONS = ['followUps', 'contacts', 'opportunities', 'offers', 'cases', 'interactions'];

/** Set of section keys to render for this client and view. */
export function sectionsFor(type, view = {}) {
  const base = SECTIONS_BY_TYPE[String(type || '').trim()] || ALL_SECTIONS;
  return new Set(ALL_SECTIONS.filter((k) => base.includes(k) || (Array.isArray(view[k]) && view[k].length)));
}

/** Full HTML page. All values are escaped; only http(s) links are rendered as links. */
export function renderDashboard({ client, view, crmUrl, currency = 'EUR', generatedAt = new Date() }) {
  const c = client;
  const s = view.stats;
  const show = sectionsFor(c.Type, view);
  const sales = show.has('opportunities');
  const openCases = (view.cases || []).filter((k) => !/^(solved|closed)/i.test(k.Status || '')).length;
  const website = c['Company website'] ? (/^https?:/i.test(c['Company website']) ? c['Company website'] : `https://${c['Company website']}`) : '';
  const facts = [
    ['Type', c.Type], ['Status', c.Status], ['Industry', c.Industry], ['Company size', c['Company size']],
    ['Country', c.Country], ['Address', c.Address],
  ].filter(([, v]) => v);
  const links = [
    safeUrl(c['SharePoint folder']) && `<a href="${esc(c['SharePoint folder'])}" target="_blank" rel="noopener">Client folder</a>`,
    safeUrl(crmUrl) && `<a href="${esc(crmUrl)}" target="_blank" rel="noopener">Open in CRM</a>`,
    safeUrl(website) && `<a href="${esc(website)}" target="_blank" rel="noopener noreferrer">${esc(c['Company website'])}</a>`,
  ].filter(Boolean);

  const followRows = view.followUps.map((f) => [
    `<span class="${f.overdue ? 'due' : ''}">${esc(f.due)}</span>`, esc(f.Type), esc(short(f.Subject, 80)), esc(names(f.Contact)),
  ]);
  const contactRows = view.contacts.map((p) => [
    `${esc(p.Name)}${p.VIP ? ' <span class="tag">VIP</span>' : ''}`, esc(p.Title),
    p.email ? `<a href="mailto:${esc(p.email)}">${esc(p.email)}</a>` : '', esc(p.phone), esc(p.Language),
  ]);
  const oppRows = view.opportunities.map((o) => [
    esc(o.Name), `<span class="${OPEN(o.Status) ? '' : 'muted'}">${esc(o.Status)}</span>`, esc(o.Prio),
    esc(money(o['Estimated value'], currency)), esc(day(o['Proposal deadline'])),
  ]);
  const offerRows = view.offers.map((o) => [
    esc(o.Offer), esc(names(o.Contact)), esc(short(names(o.Products), 80)), esc(o.Status), esc(o['Delivery terms']),
  ]);
  const caseRows = (view.cases || []).map((k) => [
    `<a href="${esc(caseLink(k._id))}" target="_blank" rel="noopener"><strong>${esc(caseNumber(k))}</strong> ${esc(short(k.Case, 80))}</a>`,
    `<span class="${/^(solved|closed)/i.test(k.Status || '') ? 'muted' : ''}">${esc(k.Status)}</span>`, esc(k.role),
    esc(short(names(k.Products), 60)), esc(day(k.Opened)), esc(short(k.Recommendation, 140)),
  ]);
  const intRows = view.interactions.slice(0, 15).map((r) => [
    esc(stamp(r['Date and time'])), esc(r.Type), `<strong>${esc(short(r.Subject, 90))}</strong><br><span class="muted">${esc(short(r.Summary, 220))}</span>`,
    esc(names(r.Contact)),
  ]);

  return `<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex, nofollow"><title>${esc(c.Name)} · Client dashboard</title>
<style>
:root{--ink:#2b2b2b;--grey:#6b6b6b;--line:#e3e3e3;--bg:#f6f6f6;--red:#d6202a}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;color:var(--ink);background:var(--bg)}
main{max-width:1100px;margin:0 auto;padding:20px}
header{display:flex;flex-wrap:wrap;align-items:baseline;gap:8px 16px;margin-bottom:4px}
h1{margin:0;font-size:24px}h1::after{content:"";display:inline-block;width:8px;height:8px;border-radius:50%;background:var(--red);margin-left:6px;vertical-align:super}
h2{font-size:15px;margin:0 0 10px;text-transform:uppercase;letter-spacing:.04em;color:var(--grey)}
.links a{margin-right:14px;color:var(--ink);font-weight:600}.links{margin:6px 0 16px}
.facts{display:flex;flex-wrap:wrap;gap:6px 22px;color:var(--grey)}.facts b{color:var(--ink);font-weight:600}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin:16px 0}
.kpi{background:#fff;border:1px solid var(--line);border-radius:8px;padding:12px}.kpi .v{font-size:22px;font-weight:700}.kpi .l{color:var(--grey);font-size:12px}
.kpi.alert .v{color:var(--red)}
section{background:#fff;border:1px solid var(--line);border-radius:8px;padding:14px 16px;margin-bottom:14px;overflow-x:auto}
table{border-collapse:collapse;width:100%}th,td{text-align:left;padding:6px 8px;border-bottom:1px solid var(--line);vertical-align:top}
th{font-size:12px;color:var(--grey);font-weight:600}tr:last-child td{border-bottom:0}
.muted{color:var(--grey)}.due{color:var(--red);font-weight:700}.empty{color:var(--grey);margin:0}
.tag{font-size:11px;background:var(--red);color:#fff;border-radius:4px;padding:1px 5px}
.notes{white-space:pre-wrap}footer{color:var(--grey);font-size:12px;margin-top:8px}
</style></head><body><main>
<header><h1>${esc(c.Name)}</h1></header>
<div class="facts">${facts.map(([k, v]) => `<span>${esc(k)}: <b>${esc(short(v, 120))}</b></span>`).join('')}</div>
<div class="links">${links.join('')}</div>
<div class="kpis">
${sales ? `<div class="kpi"><div class="v">${s.openOpportunities}</div><div class="l">Open opportunities</div></div>
<div class="kpi"><div class="v">${esc(money(s.pipeline, currency) || '–')}</div><div class="l">Open pipeline value</div></div>
` : ''}${!sales && view.cases ? `<div class="kpi"><div class="v">${openCases}</div><div class="l">Open technical cases</div></div>
` : ''}<div class="kpi${s.dueNow ? ' alert' : ''}"><div class="v">${s.dueNow}</div><div class="l">Follow-ups due</div></div>
<div class="kpi"><div class="v">${esc(s.lastContact || '–')}</div><div class="l">Last contact</div></div>
<div class="kpi"><div class="v">${s.last30}</div><div class="l">Interactions, last 30 days</div></div>
</div>
${show.has('followUps') ? `<section><h2>Follow-ups</h2>${table(['Due', 'Type', 'Subject', 'Contact'], followRows, 'No follow-ups planned.')}</section>` : ''}
${show.has('contacts') ? `<section><h2>Contacts</h2>${table(['Name', 'Title', 'Email', 'Phone', 'Language'], contactRows, 'No contacts yet.')}</section>` : ''}
${show.has('opportunities') ? `<section><h2>Opportunities</h2>${table(['Name', 'Status', 'Prio', 'Value', 'Deadline'], oppRows, 'No opportunities yet.')}</section>` : ''}
${show.has('offers') ? `<section><h2>Offers</h2>${table(['Offer', 'Contact', 'Products', 'Status', 'Delivery terms'], offerRows, 'No offers yet.')}</section>` : ''}
${view.cases && show.has('cases') ? `<section><h2>Technical cases</h2>${table(['Case', 'Status', 'Involved as', 'Products', 'Opened', 'Recommendation'], caseRows, 'No technical cases yet.')}</section>` : ''}
${show.has('interactions') ? `<section><h2>Recent interactions</h2>${table(['Date', 'Type', 'Subject', 'Contact'], intRows, 'No interactions yet.')}</section>` : ''}
${c.Notes ? `<section><h2>Notes</h2><div class="notes">${esc(c.Notes)}</div></section>` : ''}
<footer>Live from the CRM · ${esc(stamp(generatedAt.toISOString()))} UTC · Reload the tab to refresh.</footer>
</main></body></html>`;
}
