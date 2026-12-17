import { test } from 'node:test';
import assert from 'node:assert/strict';
import { wants, splitProducts, priceFor, quoteTable, sampleTable, emailHtml, subjectFor, fallbackCover } from '../reply-draft.mjs';

test('request options are recognised', () => {
  assert.deepEqual(wants('More information, A quotation'), { info: true, samples: false, quote: true });
});

test('product list splits and prices match loosely', () => {
  assert.deepEqual(splitProducts('Nutrycs® A, Nutrycs®  TGT 101'), ['Nutrycs® A', 'Nutrycs® TGT 101']);
  assert.equal(priceFor('Nutrycs® TGT 101', [{ name: 'Nutrycs®  TGT 101', price: 12.5 }]), 12.5);
  assert.equal(priceFor('X', [{ name: 'X', price: NaN }]), null);
});

test('quotation never invents a price', () => {
  const html = quoteTable(['A', 'B'], [{ name: 'A', price: 9.5 }], [{ name: 'A', packSize: '25' }]);
  assert.match(html, /EUR 9\.50/);
  assert.match(html, /\[price to be confirmed\]/);
  assert.match(html, /excluding VAT and shipping/);
});

test('sample list uses 0.25 kg and asks for the address', () => {
  const html = sampleTable(['A']);
  assert.match(html, /0\.25 kg/);
  assert.match(html, /delivery address/);
});

test('email escapes customer text and flags missing datasheets', () => {
  const f = { name: 'Jo <b>', request: 'Product samples' };
  const html = emailHtml(f, 'Hello <script>', [], ['A']);
  assert.ok(!html.includes('<script>'));
  assert.match(html, /no datasheet found for A/);
  assert.equal(subjectFor(f, wants(f.request)), 'Your request to Umycs (samples)');
  assert.match(fallbackCover(f, wants('More information, A quotation')), /datasheets and a quotation/);
});
