// Pure helpers for the website contact form -> CRM routing (used by netlify/functions/submission-created.mjs).
import { FREEMAIL, domainOf, localStamp } from './email-crm-match.mjs';

// Requests from these countries go to the CRM USA base and the Umycs USA team; everything else to CRM & Sales.
const USA_COUNTRIES = new Set(['united states', 'united states of america', 'usa', 'us', 'u.s.', 'u.s.a.', 'america', 'canada', 'ca']);

export const BASES = {
  USA: {
    label: 'CRM USA',
    tokenVar: 'SEATABLE_TOKEN_USA',
    teamsVar: 'TEAMS_WEBHOOK_USA',
    url: 'https://cloud.seatable.io/workspace/120458/dtable/CRM%20USA/',
    offers: { table: 'wKtZ', contactLink: 'AjWY' },
  },
  EU: {
    label: 'CRM & Sales',
    tokenVar: 'SEATABLE_TOKEN_EU',
    teamsVar: 'TEAMS_WEBHOOK_EU',
    url: 'https://cloud.seatable.io/workspace/120405/dtable/CRM%20%26%20Sales/',
    offers: { table: 'jB71', contactLink: 'D2G1' },
  },
};

export const regionFor = (country) => (USA_COUNTRIES.has(String(country || '').trim().toLowerCase()) ? 'USA' : 'EU');

/** Company domain of the sender, or '' for free-mail addresses (gmail, outlook, ...). */
export function companyDomain(email) {
  const d = domainOf(email);
  return d && !FREEMAIL.has(d) ? d : '';
}

export const sqlText = (s) => String(s ?? '').replace(/'/g, "''");

const clean = (v) => String(v ?? '').replace(/\s+/g, ' ').trim();

/** Normalised submission fields. */
export function fields(data = {}) {
  return {
    name: clean(data.name),
    company: clean(data.company),
    email: clean(data.email).toLowerCase(),
    country: clean(data.country),
    product: clean(data.product),
    request: clean(data.request),
    message: String(data.message ?? '').trim(),
    // Technical support requests (optional)
    // Application area(s): the industries ticked on the form (comma-separated); application = the first one.
    industry: clean(data.industry || data.application),
    application: clean(data.application) || clean(data.industry).split(',')[0].trim(),
    question: String(data.question ?? '').trim(),
    process: String(data.process ?? '').trim(),
    target: clean(data.target),
  };
}

export function interactionRow(f, createdAt, submissionId) {
  const email = f.source === 'email';
  const subject = `${email ? 'Email enquiry' : 'Website request'}${f.request ? ` (${f.request})` : ''}${f.product ? `: ${f.product}` : ''}`;
  const summary = [f.question && `Technical question: ${f.question}`, f.message].filter(Boolean).join('\n\n') || `Requested: ${f.request || '-'}${f.product ? ` for ${f.product}` : ''}`;
  const followUp = new Date(Date.parse(createdAt || '') || Date.now());
  followUp.setUTCDate(followUp.getUTCDate() + 2);
  return {
    Type: email ? 'Email in' : 'Web request',
    'Date and time': localStamp(createdAt || new Date().toISOString()),
    'Follow-up date': followUp.toISOString().slice(0, 10),
    Subject: subject.slice(0, 250),
    Summary: summary.slice(0, 5000),
    Notes: [
      `From: ${f.name} (${f.email})`,
      `Company: ${f.company}`,
      `Country: ${f.country}`,
      `Requested: ${f.request}`,
      `Products: ${f.product}`,
      ...(f.industry ? [`Application area(s): ${f.industry}`] : []),
      ...(f.question ? [`Process conditions: ${f.process}`, `Target: ${f.target}`] : []),
      email ? `Enquiry handled from ${f.mailbox || 'Outlook'}, original subject: ${f.subject || ''}\nMessage-ID: ${submissionId || ''}`
        : `Netlify submission: ${submissionId || ''}`,
    ].join('\n'),
  };
}

/** Interaction for an offer prepared from the CRM's Offers table (follow-up after a week). */
export function offerInteractionRow(f, offerId, mailbox, now = new Date()) {
  const followUp = new Date(now); followUp.setUTCDate(followUp.getUTCDate() + 7);
  return {
    Type: 'Email out',
    'Date and time': localStamp(now.toISOString()),
    'Follow-up date': followUp.toISOString().slice(0, 10),
    Subject: `Offer ${offerId}${f.request ? ` (${f.request})` : ''}${f.product ? `: ${f.product}` : ''}`.slice(0, 250),
    Summary: `Draft prepared in ${mailbox} > Drafts. ${f.message || ''}`.trim().slice(0, 5000),
    Notes: [`To: ${f.name} (${f.email})`, `Company: ${f.company}`, `Requested: ${f.request}`, `Products: ${f.product}`, `Offer: ${offerId}`].join('\n'),
  };
}

/** Offers row for a website request that asks for a quotation (finished in the CRM, then "Prepare offer"). */
export function offerRowFromRequest(f) {
  const split = (s) => String(s || '').split(',').map((x) => x.trim()).filter(Boolean);
  return {
    Products: split(f.product),
    Send: split(f.request),
    Source: f.source === 'email' ? 'Email enquiry' : 'Website request',
    'Customer message': f.message || '',
    Status: 'New',
  };
}

/** Message for a Teams "Workflows" webhook (Post to a channel when a webhook request is received). */
export function teamsMessage(f, base, outcome, draft = null) {
  const facts = [
    ['Name', f.name], ['Company', f.company], ['Email', f.email], ['Country', f.country],
    ['Requested', f.request || '-'], ...(f.industry ? [['Application areas', f.industry]] : []), ['Products', f.product || '-'],
  ].map(([title, value]) => ({ title, value: value || '-' }));
  const body = [
    { type: 'TextBlock', size: 'Medium', weight: 'Bolder', wrap: true,
      text: f.origin === 'offer' ? `Offer prepared for ${f.company || f.name}${f.by ? ` by ${f.by}` : ''}`
        : f.source === 'email' ? `Email enquiry from ${f.company || f.name}${f.mailbox ? ` (to ${f.mailbox})` : ''}` : `New website request from ${f.company || f.name}` },
    { type: 'FactSet', facts },
  ];
  if (f.question) body.push({ type: 'TextBlock', text: `Technical question: ${f.question.slice(0, 1200)}`, wrap: true });
  if (f.message) body.push({ type: 'TextBlock', text: `${f.origin === 'offer' ? 'Notes: ' : ''}${f.message.slice(0, 1500)}`, wrap: true });
  body.push({ type: 'TextBlock', isSubtle: true, size: 'Small', wrap: true, text: outcome });
  if (draft) body.push({ type: 'TextBlock', wrap: true, weight: 'Bolder', text: draft.note });
  return {
    type: 'message',
    attachments: [{
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
        type: 'AdaptiveCard',
        version: '1.4',
        body,
        actions: [
          ...(draft?.webLink ? [{ type: 'Action.OpenUrl', title: 'Review draft reply', url: draft.webLink }] : []),
          ...(draft?.offerUrl ? [{ type: 'Action.OpenUrl', title: 'Open the offer in the CRM', url: draft.offerUrl }] : []),
          ...(draft?.caseUrl ? [{ type: 'Action.OpenUrl', title: 'Open the technical case', url: draft.caseUrl }] : []),
          ...(draft?.replyUrl ? [{ type: 'Action.OpenUrl', title: 'Reply to the client', url: draft.replyUrl }] : []),
          { type: 'Action.OpenUrl', title: `Open ${base.label}`, url: base.url },
          ...(!draft?.webLink && !draft?.offerUrl && !draft?.replyUrl && f.email ? [{ type: 'Action.OpenUrl', title: 'Reply by email', url: `mailto:${f.email}?subject=${encodeURIComponent('Your request to Umycs')}` }] : []),
        ],
      },
    }],
  };
}

/** One line for the Teams card about the proposed reply. */
export function draftNote(d) {
  if (!d) return null;
  if (d.error) return { note: `No draft reply could be prepared (${d.error.slice(0, 120)}). Please answer by hand.` };
  const todo = [
    d.missingPrices?.length ? `fill in prices for ${d.missingPrices.join(', ')}` : '',
    d.missingSheets?.length ? `attach datasheets for ${d.missingSheets.join(', ')}` : '',
  ].filter(Boolean);
  return {
    // Graph's webLink opens the item in the signed-in user's own mailbox, so a draft in a
    // shared mailbox shows "moved or deleted". Link to the shared mailbox's Drafts folder instead.
    webLink: `https://outlook.office.com/mail/${d.mailbox}/drafts`,
    draftLink: d.webLink,
    note: `Draft reply ready in ${d.mailbox} > Drafts${d.attached ? ` with ${d.attached} datasheet(s)` : ''}. ` +
      `Please review and send it${todo.length ? `; still to do: ${todo.join('; ')}` : ''}.`,
  };
}
