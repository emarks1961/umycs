// Pure helpers for the email -> CRM logger. No network calls here, so they can be tested locally.

export const FREEMAIL = new Set([
  'gmail.com', 'googlemail.com', 'outlook.com', 'hotmail.com', 'live.com', 'msn.com', 'yahoo.com', 'icloud.com',
  'me.com', 'aol.com', 'proton.me', 'protonmail.com', 'gmx.com', 'gmx.net', 'gmx.de', 'web.de', 'telenet.be',
  'skynet.be', 'ziggo.nl', 'kpnmail.nl', 'xs4all.nl', 'planet.nl', 'home.nl', 'orange.fr', 'free.fr', 'comcast.net',
  'att.net', 'verizon.net', 'sbcglobal.net',
]);

export const domainOf = (email) => (email || '').toLowerCase().trim().split('@')[1] || '';

// "https://www.example.com/en/" -> "example.com"
export function normalizeWebsite(site) {
  if (!site) return '';
  let s = String(site).trim().toLowerCase();
  s = s.replace(/^[a-z]+:\/\//, '').replace(/^www\./, '');
  s = s.split(/[\/?#:\s]/)[0];
  return s;
}

// true when the mail domain is the site domain or a subdomain of it (mail.example.com ~ example.com)
export function domainMatches(mailDomain, siteDomain) {
  if (!mailDomain || !siteDomain) return false;
  return mailDomain === siteDomain || mailDomain.endsWith('.' + siteDomain);
}

/**
 * Build a lookup index for one CRM base.
 * customers: [{ _id, Name, 'Company website' }]
 * contacts:  [{ _id, email, Customer: [{ row_id }] }]
 */
export function buildIndex(customers, contacts) {
  const byEmail = new Map();
  for (const c of contacts) {
    const e = (c.email || '').toLowerCase().trim();
    if (!e) continue;
    const custIds = (c.Customer || []).map((l) => l.row_id || l).filter(Boolean);
    byEmail.set(e, { contactId: c._id, customerIds: custIds });
  }
  const sites = customers
    .map((c) => ({ id: c._id, name: c.Name, domain: normalizeWebsite(c['Company website']) }))
    .filter((c) => c.domain && !FREEMAIL.has(c.domain));
  return { byEmail, sites };
}

/**
 * Match a list of external addresses against one base index.
 * Returns null when nothing matches, else { customerIds:[...], contactIds:[...] }.
 */
export function matchAddresses(addresses, index) {
  const customerIds = new Set();
  const contactIds = new Set();
  for (const raw of addresses) {
    const a = (raw || '').toLowerCase().trim();
    if (!a) continue;
    const hit = index.byEmail.get(a);
    if (hit) {
      contactIds.add(hit.contactId);
      hit.customerIds.forEach((id) => customerIds.add(id));
      continue;
    }
    const d = domainOf(a);
    if (!d || FREEMAIL.has(d)) continue;
    for (const s of index.sites) if (domainMatches(d, s.domain)) customerIds.add(s.id);
  }
  if (!customerIds.size && !contactIds.size) return null;
  return { customerIds: [...customerIds], contactIds: [...contactIds] };
}

// Keep the new part of an email: cut at the first quoted-reply marker, collapse whitespace, cap length.
export function cleanBody(text, max = 1500) {
  if (!text) return '';
  const lines = String(text).replace(/\r/g, '').split('\n');
  const out = [];
  const stop = [
    /^-{2,}\s*(original message|oorspronkelijk bericht|message d'origine|ursprüngliche nachricht)/i,
    /^_{5,}/,
    /^(from|van|de|von):\s.+/i,
    /^on .+wrote:$/i,
    /^op .+schreef .+:$/i,
    /^le .+a écrit\s?:$/i,
    /^am .+schrieb .+:$/i,
  ];
  for (const l of lines) {
    const t = l.trim();
    if (out.length && stop.some((r) => r.test(t))) break;
    if (t.startsWith('>')) continue;
    out.push(t);
  }
  let s = out.join('\n').replace(/\n{3,}/g, '\n\n').trim();
  if (s.length > max) s = s.slice(0, max).trimEnd() + ' …';
  return s;
}

export const isInternal = (addr, internalDomains) => internalDomains.some((d) => domainMatches(domainOf(addr), d));

// "2026-12-17T13:05:00Z" -> "2026-12-17 14:05" in the given time zone
export function localStamp(iso, timeZone = 'Europe/Amsterdam') {
  const p = Object.fromEntries(
    new Intl.DateTimeFormat('en-GB', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hour12: false })
      .formatToParts(new Date(iso)).map((x) => [x.type, x.value]),
  );
  return `${p.year}-${p.month}-${p.day} ${p.hour === '24' ? '00' : p.hour}:${p.minute}`;
}
