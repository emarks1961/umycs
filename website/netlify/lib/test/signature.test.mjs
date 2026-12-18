import { test } from 'node:test';
import assert from 'node:assert/strict';
import { sanitizeSignature, planUpdates, updateNote } from '../signature.mjs';

const raw = {
  found: true, name: 'Mike Stone', title: 'Head Brewer', company: 'Cascade Brewing', phone: '+1 (503) 555-0142',
  mobile: '', website: 'https://www.cascadebrewing.example/', address: '939 SE Belmont St, Portland, OR 97214',
  country: 'United States',
};

test('sanitize keeps plausible values and drops junk', () => {
  const s = sanitizeSignature(raw);
  assert.equal(s.website, 'cascadebrewing.example');
  assert.equal(s.phone, '+1 (503) 555-0142');
  assert.equal(sanitizeSignature({ ...raw, found: false }), null);
  const bad = sanitizeSignature({ ...raw, phone: 'call me', website: 'gmail.com', country: '<script>' });
  assert.equal(bad.phone, '');
  assert.equal(bad.website, '');
  assert.equal(bad.country, '');
});

test('fills only empty fields, reports differences', () => {
  const sig = sanitizeSignature(raw);
  const contact = { _id: 'p1', Name: 'Mike Stone', Title: '', phone: '+1 503 555 0199' };
  const customer = { _id: 'c1', Name: 'Cascade', 'Company website': '', Country: 'USA', Address: '' };
  const plan = planUpdates(contact, customer, sig, 'mike@cascadebrewing.example');
  assert.deepEqual(plan.contact, { Title: 'Head Brewer' });
  assert.deepEqual(plan.customer, { 'Company website': 'https://www.cascadebrewing.example', Address: raw.address });
  assert.equal(plan.differences.length, 2); // phone and country differ
  assert.match(updateNote(plan, false), /Check \(not changed\)/);
});

test('website from another domain is not taken; new contact gets all fields', () => {
  const sig = sanitizeSignature({ ...raw, website: 'other-company.example' });
  const plan = planUpdates(null, { _id: 'c1', Name: 'Cascade' }, sig, 'mike@cascadebrewing.example');
  assert.equal(plan.customer['Company website'], undefined);
  assert.deepEqual(plan.contact, { Name: 'Mike Stone', Title: 'Head Brewer', phone: '+1 (503) 555-0142' });
  assert.match(updateNote(plan, true), /^New contact created/);
});

test('same phone written differently is not a difference', () => {
  const sig = sanitizeSignature(raw);
  const plan = planUpdates({ Name: 'Mike Stone', Title: 'Head Brewer', phone: '+1 503-555-0142' }, null, sig, 'mike@x.example');
  assert.deepEqual(plan, { contact: {}, customer: {}, differences: [] });
});
