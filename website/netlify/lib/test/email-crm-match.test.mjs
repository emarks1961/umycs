import { test } from 'node:test';
import assert from 'node:assert/strict';
import { normalizeWebsite, buildIndex, matchAddresses, cleanBody, isInternal, localStamp } from '../email-crm-match.mjs';

const idx = buildIndex(
  [
    { _id: 'c1', Name: 'Cascade', 'Company website': 'https://www.cascadebrewing.example/en' },
    { _id: 'c2', Name: 'Gmail person', 'Company website': 'gmail.com' },
    { _id: 'c3', Name: 'No site', 'Company website': '' },
  ],
  [
    { _id: 'p1', email: 'Mike@CascadeBrewing.example', Customer: [{ row_id: 'c1', display_value: 'Cascade' }] },
    { _id: 'p2', email: 'jane.doe@gmail.com', Customer: [{ row_id: 'c3' }] },
  ],
);

test('normalizeWebsite', () => {
  assert.equal(normalizeWebsite('https://www.example.com/en/'), 'example.com');
  assert.equal(normalizeWebsite('example.com'), 'example.com');
  assert.equal(normalizeWebsite(''), '');
});

test('contact by exact email links contact and customer', () => {
  assert.deepEqual(matchAddresses(['mike@cascadebrewing.example'], idx), { customerIds: ['c1'], contactIds: ['p1'] });
});

test('unknown person at a known domain links the customer only', () => {
  assert.deepEqual(matchAddresses(['sales@mail.cascadebrewing.example'], idx), { customerIds: ['c1'], contactIds: [] });
});

test('free-mail is matched only by exact contact address', () => {
  assert.deepEqual(matchAddresses(['jane.doe@gmail.com'], idx), { customerIds: ['c3'], contactIds: ['p2'] });
  assert.equal(matchAddresses(['someone@gmail.com'], idx), null);
});

test('no match returns null', () => {
  assert.equal(matchAddresses(['x@other.example'], idx), null);
});

test('cleanBody cuts quoted replies', () => {
  const b = 'Hi Eric,\n\nThanks, samples arrived.\n\nOn Tue, 16 Dec 2026, Eric wrote:\n> old text';
  assert.equal(cleanBody(b), 'Hi Eric,\n\nThanks, samples arrived.');
  assert.equal(cleanBody('Hello\nVan: Eric Marks\nold'), 'Hello');
  assert.ok(cleanBody('a'.repeat(3000)).length < 1510);
});

test('internal domains', () => {
  assert.ok(isInternal('eric.marks@umycs.com', ['umycs.com']));
  assert.ok(!isInternal('mike@cascadebrewing.example', ['umycs.com']));
});

test('localStamp uses Amsterdam time', () => {
  assert.equal(localStamp('2026-12-17T13:05:00Z'), '2026-12-17 14:05');
});
