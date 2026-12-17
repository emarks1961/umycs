import { test } from 'node:test';
import assert from 'node:assert/strict';
import { regionFor, companyDomain, sqlText, fields, interactionRow, teamsMessage, BASES } from '../form-to-crm.mjs';

test('United States and Canada go to CRM USA, the rest to CRM & Sales', () => {
  assert.equal(regionFor('United States'), 'USA');
  assert.equal(regionFor(' canada '), 'USA');
  assert.equal(regionFor('USA'), 'USA');
  assert.equal(regionFor('Mexico'), 'EU');
  assert.equal(regionFor('Belgium'), 'EU');
  assert.equal(regionFor(''), 'EU');
});

test('free-mail addresses give no company domain', () => {
  assert.equal(companyDomain('Jo@Brewery.example'), 'brewery.example');
  assert.equal(companyDomain('jo@gmail.com'), '');
});

test('sqlText escapes quotes', () => {
  assert.equal(sqlText("O'Brien"), "O''Brien");
});

test('interaction row lists request and products', () => {
  const f = fields({ name: 'Jo', company: 'Brew', email: 'JO@brew.example', country: 'Canada', product: 'A, B', request: 'Product samples, A quotation', message: '' });
  const row = interactionRow(f, '2026-12-17T15:00:00Z', 'sub1');
  assert.equal(row.Subject, 'Website request (Product samples, A quotation): A, B');
  assert.equal(row.Summary, 'Requested: Product samples, A quotation for A, B');
  assert.equal(row['Follow-up date'], '2026-12-19');
  assert.equal(row['Date and time'], '2026-12-17 16:00');
  assert.match(row.Notes, /jo@brew\.example/);
});

test('Teams card has the facts and a link to the base', () => {
  const f = fields({ name: 'Jo', company: 'Brew', email: 'jo@brew.example', country: 'Canada', message: 'Hello' });
  const m = teamsMessage(f, BASES.USA, 'Logged.');
  const card = m.attachments[0].content;
  assert.equal(card.type, 'AdaptiveCard');
  assert.ok(card.body.some((b) => b.type === 'FactSet' && b.facts.some((x) => x.value === 'Canada')));
  assert.equal(card.actions[0].url, BASES.USA.url);
});

test('draft note lists what the reviewer still has to do', async () => {
  const { draftNote } = await import('../form-to-crm.mjs');
  const n = draftNote({ webLink: 'https://outlook/x', mailbox: 'info@umycs.com', attached: 1, missingPrices: ['B'], missingSheets: [] });
  assert.match(n.note, /info@umycs\.com > Drafts with 1 datasheet/);
  assert.match(n.note, /fill in prices for B/);
  assert.equal(n.webLink, 'https://outlook.office.com/mail/info@umycs.com/drafts');
  const m = teamsMessage(fields({ name: 'Jo', email: 'jo@x.example' }), BASES.EU, 'ok', n);
  assert.equal(m.attachments[0].content.actions[0].title, 'Review draft reply');
  assert.equal(draftNote(null), null);
});
