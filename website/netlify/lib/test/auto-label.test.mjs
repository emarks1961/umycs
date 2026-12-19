import { test } from 'node:test';
import assert from 'node:assert/strict';
import { shouldCheck, parseLabels, labelPrompt, LABEL_SCHEMA, MARKER_ID, LABELS } from '../auto-label.mjs';

const msg = (o = {}) => ({ isDraft: false, categories: [], from: { emailAddress: { address: 'a@client.com' } }, ...o });

test('auto-label: which emails are checked', () => {
  assert.equal(shouldCheck(msg(), ['umycs.com']), true);
  assert.equal(shouldCheck(msg({ isDraft: true }), ['umycs.com']), false);
  assert.equal(shouldCheck(msg({ categories: ['CRM'] }), ['umycs.com']), false, 'a person already set a category');
  assert.equal(shouldCheck(msg({ from: { emailAddress: { address: 'pj@umycs.com' } } }), ['umycs.com']), false);
  assert.equal(shouldCheck(msg({ singleValueExtendedProperties: [{ id: MARKER_ID, value: 'none' }] }), ['umycs.com']), false);
});

test('auto-label: Claude answer is cleaned', () => {
  const r = parseLabels({ emails: [
    { n: 1, labels: ['Technical', 'Enquiry', 'Hack'], reason: 'asks dosage and samples' },
    { n: 2, labels: ['Private', 'Enquiry'], reason: 'family' },
    { n: 2, labels: ['Technical'], reason: 'duplicate' },
    { n: 9, labels: ['Technical'], reason: 'out of range' },
  ] }, 3);
  assert.deepEqual(r.get(0).labels, ['Technical', 'Enquiry']);
  assert.deepEqual(r.get(1).labels, ['Private']);
  assert.equal(r.has(2), false);
  assert.equal(r.size, 2);
  assert.equal(parseLabels(null, 2).size, 0);
});

test('auto-label: prompt and schema', () => {
  const p = labelPrompt([{ from: 'a@b.com', fromName: 'A', mailbox: 'info@umycs.com', subject: 'Samples', text: 'Please send samples.' }]);
  assert.match(p, /### Email 1/);
  assert.match(p, /Please send samples/);
  assert.deepEqual(LABEL_SCHEMA.properties.emails.items.properties.labels.items.enum, Object.keys(LABELS));
});
