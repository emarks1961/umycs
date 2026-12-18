// Fills the Umycs quotation template (netlify/assets/quotation-template-eu.docx or -usa.docx, embedded
// in quotation-template.mjs; made from
// "Quotation Template empty.docx") for a website request. Prices come from the PDM, never from Claude.
// Fields the website form does not ask for (annual quantity, minimum order quantity) stay empty
// for the reviewer to fill in.

import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import { nameKey, priceFor } from './reply-draft.mjs';
import * as TEMPLATES from './quotation-template.mjs';
export const VALID_DAYS = 30;

const ddmmyy = (d) => [d.getDate(), d.getMonth() + 1, d.getFullYear() % 100].map((n) => String(n).padStart(2, '0')).join('.');
// Umycs Clients quotes in euro, Umycs USA in US dollars.
export const CURRENCY = {
  EU: { symbol: '€', name: 'Euro', amount: (n) => n.toFixed(2).replace('.', ','), money: (n) => `€ ${n.toFixed(2).replace('.', ',')}` },
  USA: { symbol: '$', name: 'US Dollar', amount: (n) => n.toFixed(2), money: (n) => `$${n.toFixed(2)}` },
};

/** "CPT (Carriage Paid To)" -> "CPT according to Incoterms 2020"; empty -> "To be confirmed". */
export function termsText(terms) {
  const code = String(terms || '').trim().split(/[\s(]/)[0].toUpperCase();
  return code ? `${code} according to Incoterms 2020` : 'To be confirmed';
}

/**
 * Template values for the request (pure, tested).
 * opts: { region: 'EU' | 'USA', terms: delivery terms from the CRM, freight: cost of freight (number) }
 */
export function quotationData(f, products, prices, catalog, today = new Date(), opts = {}) {
  const cur = CURRENCY[opts.region] || CURRENCY.EU;
  const freight = opts.freight === '' || opts.freight == null ? NaN : Number(opts.freight);
  const until = new Date(today.getTime() + VALID_DAYS * 86_400_000);
  const items = products.map((name) => {
    const info = catalog.find((p) => nameKey(p.name) === nameKey(name)) || {};
    const price = priceFor(name, prices);
    return {
      name: info.name || name,
      price: price ? cur.amount(price) : 'to be confirmed',
      annual: '',
      moq: '',
      remarks: info.packSize ? `Pack size: ${info.packSize}` : '',
    };
  });
  const missing = items.filter((i) => i.price === 'to be confirmed').length;
  return {
    company: f.company || f.name || '',
    name: f.name || '',
    email: f.email || '',
    country: f.country || '',
    date: ddmmyy(today),
    re: `Umycs / quotation${products.length === 1 ? ` ${items[0].name}` : ''}`,
    first: (f.name || '').split(' ')[0] || 'Sir or Madam',
    intro: `our prices for the Nutrycs® products you asked about.`,
    note: missing ? 'Prices marked "to be confirmed" will follow shortly.' : '',
    validity: `${ddmmyy(today)} - ${ddmmyy(until)}`,
    cur: cur.symbol,
    currency: cur.name,
    terms: termsText(opts.terms),
    freight: Number.isFinite(freight) ? cur.money(freight) : 'To be confirmed',
    items,
  };
}

export function fileNameFor(f, today = new Date()) {
  const who = String(f.company || f.name || 'customer').replace(/[^\w .-]+/g, '').trim().slice(0, 60) || 'customer';
  return `Umycs quotation ${who} ${today.toISOString().slice(0, 10)}.docx`;
}

/** Returns the filled .docx as a Buffer. region: 'EU' (Umycs BV, PJ) or 'USA' (for now a copy of EU). */
export function renderQuotation(data, region = 'EU') {
  const template = TEMPLATES[region] || TEMPLATES.EU;
  const doc = new Docxtemplater(new PizZip(Buffer.from(template, 'base64')), { paragraphLoop: true, linebreaks: true });
  doc.render(data);
  return doc.getZip().generate({ type: 'nodebuffer', compression: 'DEFLATE' });
}
