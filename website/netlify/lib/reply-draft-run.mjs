// Builds the proposed reply to a website request (or an offer prepared from the CRM) and saves it as a
// draft in the team's mailbox: PJ's for Umycs Clients, info@ for Umycs USA.
// The team reviews, edits and sends it from Outlook; nothing is sent automatically.
//
// Environment variables:
//   ANTHROPIC_API_KEY                        writes the cover text (falls back to a fixed text without it)
//   MS_TENANT_ID, MS_CLIENT_ID, MS_CLIENT_SECRET   Entra app with Graph Mail.ReadWrite (application)
//   REPLY_MAILBOX_EU                         optional, default pj.heijkoop@umycs.com (Umycs Clients)
//   REPLY_MAILBOX_USA                        optional, default info@umycs.com (Umycs USA; later Ryan)
//   SEATABLE_API_TOKEN                       read-only PDM token (prices and datasheet PDFs)
//   SEATABLE_SERVER_URL                      optional

import Anthropic from '@anthropic-ai/sdk';
import { products as catalog } from '../../src/lib/products.js';
import {
  wants, splitProducts, nameKey, priceFor, quoteTable, quoteNote, sampleTable, SYSTEM_PROMPT, userPrompt,
  fallbackCover, emailHtml, subjectFor,
} from './reply-draft.mjs';
import { quotationData, renderQuotation, fileNameFor } from './quotation.mjs';

const env = (k, d) => process.env[k] ?? d;
const server = () => env('SEATABLE_SERVER_URL', 'https://cloud.seatable.io').replace(/\/$/, '');

async function json(res, what) {
  const text = await res.text();
  if (!res.ok) throw new Error(`${what}: HTTP ${res.status} ${text.slice(0, 300)}`);
  return text ? JSON.parse(text) : {};
}

async function pdm() {
  const token = env('SEATABLE_API_TOKEN');
  if (!token) return null;
  const t = await json(await fetch(`${server()}/api/v2.1/dtable/app-access-token/`, { headers: { Authorization: `Token ${token}` } }), 'PDM token');
  const api = `${server()}/api-gateway/api/v2/dtables/${t.dtable_uuid}`;
  const headers = { Authorization: `Bearer ${t.access_token}`, 'Content-Type': 'application/json' };
  return {
    uuid: t.dtable_uuid,
    sql: async (sql) => (await json(await fetch(`${api}/sql/`, { method: 'POST', headers, body: JSON.stringify({ sql, convert_keys: true }) }), 'PDM SQL')).results || [],
    downloadLink: async (path) => (await json(await fetch(
      `${server()}/api/v2.1/dtable/app-download-link/?path=${encodeURIComponent(path)}`, { headers: { Authorization: `Token ${token}` } }), 'PDM download link')).download_link,
  };
}

// Umycs Clients quotes the EUR price, Umycs USA the USD price (column "Price (USD/kg)" in the PDM Financial view).
async function loadPrices(db, region) {
  const col = region === 'USA' ? 'Price (USD/kg)' : 'Price (EUR/kg)';
  const rows = await db.sql(`select \`Product name\`, \`${col}\` from \`Financial view\` limit 1000`);
  return rows.map((r) => ({ name: r['Product name']?.[0]?.display_value || '', price: Number(r[col]) }));
}

// Datasheet PDFs: file column "Document" in the PDM's TPDS view (filled by the TPDS script).
async function loadDatasheets(db, products) {
  const rows = await db.sql('select `Datasheet code`, `Product name`, `Document` from `TPDS view` limit 1000');
  const out = [], missing = [];
  for (const name of products) {
    const row = rows.find((r) => nameKey(r['Product name']?.[0]?.display_value) === nameKey(name));
    const file = (row?.Document || []).find((f) => /\.pdf$/i.test(f.name || f.url || ''));
    if (!file) { missing.push(name); continue; }
    try {
      const path = decodeURIComponent(new URL(file.url).pathname.split(`/workspace/`)[1]?.replace(/^\d+\/asset\/[^/]+/, '') || '');
      const link = await db.downloadLink(path);
      const bytes = Buffer.from(await (await fetch(link)).arrayBuffer());
      out.push({ name: file.name || `${row['Datasheet code']}.pdf`, contentBytes: bytes.toString('base64'), size: bytes.length });
    } catch (e) { console.error(`Datasheet ${name}:`, e.message); missing.push(name); }
  }
  // Graph accepts up to 3 MB per inline attachment and about 4 MB per request.
  let total = 0;
  const fitting = out.filter((a) => (total += a.size) < 3_000_000);
  return { attachments: fitting, missing: [...missing, ...out.filter((a) => !fitting.includes(a)).map((a) => a.name)] };
}

export const mailboxFor = (region) =>
  region === 'USA' ? env('REPLY_MAILBOX_USA', 'info@umycs.com') : env('REPLY_MAILBOX_EU', 'pj.heijkoop@umycs.com');

async function coverText(f, products, w) {
  if (!env('ANTHROPIC_API_KEY')) return fallbackCover(f, w);
  try {
    const client = new Anthropic({ timeout: 20_000, maxRetries: 1 });
    const res = await client.beta.messages.create({
      model: 'claude-opus-5-5',
      max_tokens: 2000,
      output_config: { effort: 'low' },
      betas: ['server-side-fallback-2026-07-01'],
      fallbacks: 'default',
      system: SYSTEM_PROMPT,
      messages: [{ role: 'user', content: userPrompt(f, products, catalog) }],
    });
    if (res.stop_reason === 'refusal') return fallbackCover(f, w);
    const text = res.content.filter((b) => b.type === 'text').map((b) => b.text).join('\n').trim();
    return text || fallbackCover(f, w);
  } catch (e) {
    console.error('Claude cover text failed, using the standard text:', e.message);
    return fallbackCover(f, w);
  }
}

async function graphToken() {
  const body = new URLSearchParams({
    client_id: env('MS_CLIENT_ID'), client_secret: env('MS_CLIENT_SECRET'),
    scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials',
  });
  return (await json(await fetch(`https://login.microsoftonline.com/${env('MS_TENANT_ID')}/oauth2/v2.0/token`, { method: 'POST', body }), 'Graph token')).access_token;
}

/**
 * Returns { webLink, mailbox, attached, missingSheets, missingPrices } or throws. region: 'EU' or 'USA'.
 * quote: { terms, freight } from the CRM's Offers row, filled into the quotation.
 */
export async function createReplyDraft(f, region = 'EU', quote = {}) {
  const w = wants(f.request);
  if (!w.info && !w.samples && !w.quote && !f.message) return null;
  const products = splitProducts(f.product);
  const db = await pdm().catch((e) => { console.error(e.message); return null; });

  const [cover, prices, sheets] = await Promise.all([
    coverText(f, products, w),
    w.quote && db ? loadPrices(db, region).catch((e) => { console.error(e.message); return []; }) : [],
    w.info && db && products.length ? loadDatasheets(db, products).catch((e) => { console.error(e.message); return { attachments: [], missing: products }; })
      : { attachments: [], missing: w.info && !db ? products : [] },
  ]);

  const sections = [];
  if (w.samples && products.length) sections.push(sampleTable(products));
  const attachments = sheets.attachments.map((a) => ({ name: a.name, contentType: 'application/pdf', contentBytes: a.contentBytes }));
  if (w.quote && products.length) {
    // The quotation goes out as a Word file from the Umycs template, so the team can adjust it before sending.
    try {
      const docx = renderQuotation(quotationData(f, products, prices, catalog, new Date(), { ...quote, region }), region);
      attachments.unshift({ name: fileNameFor(f), contentBytes: docx.toString('base64'),
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
      sections.push(quoteNote(products.filter((p) => !priceFor(p, prices))));
    } catch (e) {
      console.error('Quotation document failed, using a table in the email:', e.message);
      sections.push(quoteTable(products, prices, catalog));
    }
  }
  const html = emailHtml(f, cover, sections, sheets.missing);

  const mailbox = mailboxFor(region);
  const token = await graphToken();
  const draft = await json(await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(mailbox)}/messages`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({
      subject: subjectFor(f, w),
      body: { contentType: 'HTML', content: html },
      toRecipients: [{ emailAddress: { address: f.email, name: f.name } }],
      attachments: attachments.map((a) => ({ '@odata.type': '#microsoft.graph.fileAttachment', ...a })),
    }),
  }), 'Create draft');

  const missingPrices = w.quote ? products.filter((p) => !prices.some((x) => nameKey(x.name) === nameKey(p) && x.price > 0)) : [];
  return { webLink: draft.webLink, mailbox, attached: sheets.attachments.length, missingSheets: sheets.missing, missingPrices };
}
