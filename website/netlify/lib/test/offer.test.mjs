import { test } from 'node:test';
import assert from 'node:assert/strict';
import { offerInteractionRow, teamsMessage, BASES } from '../form-to-crm.mjs';
import { subjectFor, wants, userPrompt, fallbackCover } from '../reply-draft.mjs';

const f = { origin: 'offer', name: 'Ann Lee', email: 'ann@brew.example', company: 'Brew NV', country: 'Belgium',
  product: 'Nutrycs® PMA 101', request: 'More information, A quotation', message: 'Met at the fair', by: 'Pieter-Jan' };

test('offer interaction is an Email out with a follow-up after a week', () => {
  const r = offerInteractionRow(f, 'OF-0003', 'pj.heijkoop@umycs.com', new Date('2026-12-18T10:00:00Z'));
  assert.equal(r.Type, 'Email out');
  assert.equal(r['Follow-up date'], '2026-12-25');
  assert.match(r.Subject, /^Offer OF-0003 \(More information, A quotation\): Nutrycs® PMA 101/);
  assert.match(r.Summary, /pj\.heijkoop@umycs\.com > Drafts/);
});

test('offer texts are proactive, not a reply', () => {
  assert.equal(subjectFor(f, wants(f.request)), 'Umycs Nutrycs® product information and quotation');
  assert.match(userPrompt(f, ['Nutrycs® PMA 101'], []), /own initiative/);
  assert.match(fallbackCover(f, wants(f.request)), /^We would like to introduce/);
  const card = teamsMessage(f, BASES.EU, 'ok', null);
  assert.equal(card.attachments[0].content.body[0].text, 'Offer prepared for Brew NV by Pieter-Jan');
});

test('a website quotation request becomes an Offers row', async () => {
  const { offerRowFromRequest } = await import('../form-to-crm.mjs');
  const r = offerRowFromRequest({ product: 'Nutrycs® PMA 101, Nutrycs® ADCB 101', request: 'Product samples, A quotation', message: 'Price for 1 t?' });
  assert.deepEqual(r, { Products: ['Nutrycs® PMA 101', 'Nutrycs® ADCB 101'], Send: ['Product samples', 'A quotation'],
    Source: 'Website request', 'Customer message': 'Price for 1 t?', Status: 'New' });
});
