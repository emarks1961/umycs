// Pure helpers that assemble the proposed reply to a website request (used by netlify/lib/reply-draft-run.mjs).
// Prices and products come from data, never from the language model: Claude only writes the cover text.

export const SAMPLE_SIZE = '0.25 kg';

const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

export const wants = (request) => {
  const r = String(request || '').toLowerCase();
  return { info: r.includes('information'), samples: r.includes('sample'), quote: r.includes('quotation') };
};

export const splitProducts = (product) => String(product || '').split(',').map((s) => s.replace(/\s+/g, ' ').trim()).filter(Boolean);

// Product names in the PDM sometimes carry a double space ("Nutrycs®  TGT 101"); compare loosely.
export const nameKey = (s) => String(s || '').toLowerCase().replace(/[®\s]+/g, '');

export function priceFor(name, prices) {
  const hit = prices.find((p) => nameKey(p.name) === nameKey(name));
  return hit && Number.isFinite(hit.price) && hit.price > 0 ? hit.price : null;
}

const eur = (n) => `EUR ${n.toFixed(2)}`;

export function quoteTable(products, prices, catalog) {
  const rows = products.map((name) => {
    const info = catalog.find((p) => nameKey(p.name) === nameKey(name)) || {};
    const price = priceFor(name, prices);
    return `<tr><td>${esc(name)}</td><td>${esc(info.packSize || '-')}</td>` +
      `<td style="text-align:right">${price ? eur(price) : '<b>[price to be confirmed]</b>'}</td></tr>`;
  }).join('');
  return '<p><b>Quotation</b></p>' +
    '<table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px">' +
    '<tr style="background:#f0f0f0"><th align="left">Product</th><th align="left">Pack size (kg)</th><th align="right">Price per kg</th></tr>' +
    rows + '</table>' +
    '<p style="font-size:12px;color:#555">Prices in EUR per kg, excluding VAT and shipping. Valid for 30 days.</p>';
}

export function quoteNote(missingPrices = []) {
  return '<p>Please find our quotation attached (Word document).</p>' + (missingPrices.length
    ? `<p style="background:#fff3cd;padding:6px">[Reviewer: no price in the PDM for ${esc(missingPrices.join(', '))}. Fill it in the attached quotation or leave "to be confirmed".]</p>` : '');
}

export function sampleTable(products) {
  const rows = products.map((name) => `<tr><td>${esc(name)}</td><td>${SAMPLE_SIZE}</td></tr>`).join('');
  return '<p><b>Samples</b></p>' +
    '<table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px">' +
    '<tr style="background:#f0f0f0"><th align="left">Product</th><th align="left">Sample size</th></tr>' + rows + '</table>' +
    '<p>Please send us the full delivery address for the samples (company, street, postcode, city, country) and a contact phone number for the courier.</p>';
}

export function productFacts(products, catalog) {
  return products.map((name) => {
    const p = catalog.find((c) => nameKey(c.name) === nameKey(name));
    return p ? `- ${p.name} (${p.industry}): ${p.application}. ${p.description}`.trim() : `- ${name}`;
  }).join('\n');
}

export const SYSTEM_PROMPT = `You write the cover text of a reply email from Umycs, a supplier of Nutrycs® enzyme solutions for the food and bio-based industries.
A colleague will review and edit the draft before it is sent.
Write in English, friendly and professional, 2 to 4 short paragraphs, no subject line, no greeting line and no signature (those are added separately).
For a reply to a request, thank the person for their interest and respond to their message if they wrote one; for a proactive offer, briefly introduce why these products may interest them. Say what is included below or attached (datasheets, sample list, quotation), following the "Requested" line.
Never mention prices, discounts, delivery times, stock or certifications, and never make claims that are not in the product facts. If the message asks something the facts do not answer, say a colleague will follow up on that point.
Return plain text paragraphs separated by blank lines, nothing else.`;

export function userPrompt(f, products, catalog) {
  return [
    `Name: ${f.name}`, `Company: ${f.company}`, `Country: ${f.country}`,
    `Requested: ${f.request || 'More information'}`,
    `Products:\n${productFacts(products, catalog) || '- none selected'}`,
    f.origin === 'offer'
      ? `This is not a reply: our colleague is sending this on his own initiative. Write it as a proactive offer, not as thanks for a request.\nNotes from our colleague (guidance only, do not quote them):\n${f.message || '(none)'}`
      : `Message from the customer:\n${f.message || '(no message)'}` +
        (f.guidance ? `\n\nNotes from our colleague (guidance only, do not quote them):\n${f.guidance}` : ''),
  ].join('\n\n');
}

export function fallbackCover(f, w) {
  const parts = [w.info && 'the technical datasheets', w.samples && 'a sample list', w.quote && 'a quotation'].filter(Boolean);
  return (f.origin === 'offer' ? `We would like to introduce some of our Nutrycs® enzyme solutions to you.\n\n`
    : `Thank you for your interest in our Nutrycs® enzyme solutions.\n\n`) +
    (parts.length ? `${f.origin === 'offer' ? 'Please' : 'As requested, please'} find ${parts.join(', ').replace(/, ([^,]*)$/, ' and $1')} below or attached.` : 'A colleague will come back to you shortly.') +
    `\n\nPlease let us know if you have any further questions.`;
}

export function emailHtml(f, cover, sections, missingSheets = []) {
  const first = (f.name || '').split(' ')[0];
  const paras = String(cover).split(/\n\s*\n/).map((p) => `<p>${esc(p.trim()).replace(/\n/g, '<br>')}</p>`).join('');
  const note = missingSheets.length
    ? `<p style="background:#fff3cd;padding:6px">[Reviewer: no datasheet found for ${esc(missingSheets.join(', '))}. Attach it by hand or remove this line.]</p>` : '';
  return `<div style="font-family:Arial,sans-serif;font-size:14px">` +
    `<p>Dear ${esc(first || 'Sir or Madam')},</p>${paras}${sections.join('')}${note}` +
    `<p>Kind regards,</p><p>Umycs<br><a href="https://umycs.netlify.app">umycs.netlify.app</a></p></div>`;
}

export function subjectFor(f, w) {
  if (f.replySubject) return String(f.replySubject).slice(0, 250);
  if (f.origin === 'offer') {
    const what = [w.info && 'product information', w.samples && 'samples', w.quote && 'quotation'].filter(Boolean).join(', ');
    return `Umycs Nutrycs® ${what || 'information'}`.replace(/, ([^,]*)$/, ' and $1');
  }
  const what = [w.info && 'information', w.samples && 'samples', w.quote && 'quotation'].filter(Boolean).join(', ');
  return `Your request to Umycs${what ? ` (${what})` : ''}`;
}
