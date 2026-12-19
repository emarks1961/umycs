import { test } from 'node:test';
import assert from 'node:assert/strict';
import { dashboardKey, keyMatches, dashboardUrl, collect, renderDashboard } from '../client-dashboard.mjs';

test('key is stable, per client and per base', () => {
  const k = dashboardKey('s3cret', 'EU', 'row1');
  assert.equal(k.length, 32);
  assert.equal(k, dashboardKey('s3cret', 'EU', 'row1'));
  assert.notEqual(k, dashboardKey('s3cret', 'USA', 'row1'));
  assert.notEqual(k, dashboardKey('s3cret', 'EU', 'row2'));
  assert.ok(keyMatches('s3cret', 'EU', 'row1', k));
  assert.ok(!keyMatches('s3cret', 'EU', 'row2', k));
  assert.ok(!keyMatches('', 'EU', 'row1', k));
  assert.ok(!keyMatches('s3cret', 'EU', 'row1', 'short'));
});

test('dashboardUrl', () => {
  const u = new URL(dashboardUrl('https://umycs.netlify.app', 'x', 'EU', 'abc'));
  assert.equal(u.pathname, '/api/client-dashboard');
  assert.equal(u.searchParams.get('b'), 'EU');
  assert.equal(u.searchParams.get('k'), dashboardKey('x', 'EU', 'abc'));
});

const link = (id, name) => [{ row_id: id, display_value: name }];
const data = {
  contacts: [
    { _id: 'p1', Name: 'Ann', Customer: link('c1', 'Acme'), email: 'ann@acme.com' },
    { _id: 'p2', Name: 'Bob', Customer: link('c2', 'Other') },
    { _id: 'p3', Name: 'Cid', VIP: true, Customer: link('c1', 'Acme') },
  ],
  opportunities: [
    { Name: 'Big deal', Status: 'Proposal', 'Estimated value': 1000, Customer: link('c1', 'Acme') },
    { Name: 'Old', Status: 'Closed: won', 'Estimated value': 500, Customer: link('c1', 'Acme') },
  ],
  interactions: [
    { Type: 'Email in', Subject: 'Hi <script>', 'Date and time': '2026-12-10 10:00', 'Follow-up date': '2026-12-12', Customer: link('c1', 'Acme'), Contact: link('p1', 'Ann') },
    { Type: 'Email out', Subject: 'Later', 'Date and time': '2026-12-15 10:00', 'Follow-up date': '2026-12-30', Customer: link('c1', 'Acme') },
    { Type: 'Email in', Subject: 'Not ours', 'Date and time': '2026-12-16 10:00', Customer: link('c2', 'Other') },
  ],
  offers: [{ Offer: 3, Contact: link('p1', 'Ann'), Products: ['X'], Status: 'Draft created' }, { Offer: 4, Contact: link('p2', 'Bob') }],
};

test('collect picks only this client and computes figures', () => {
  const v = collect('c1', data, new Date('2026-12-18T12:00:00Z'));
  assert.deepEqual(v.contacts.map((c) => c.Name), ['Cid', 'Ann']);
  assert.equal(v.interactions.length, 2);
  assert.equal(v.interactions[0].Subject, 'Later');
  assert.equal(v.offers.length, 1);
  assert.equal(v.stats.openOpportunities, 1);
  assert.equal(v.stats.pipeline, 1000);
  assert.equal(v.stats.dueNow, 1);
  assert.equal(v.stats.lastContact, '2026-12-15');
  assert.equal(v.stats.last30, 2);
});

test('render escapes values and skips unsafe links', () => {
  const v = collect('c1', data, new Date('2026-12-18T12:00:00Z'));
  const html = renderDashboard({ client: { Name: 'Acme <b>', 'SharePoint folder': 'javascript:alert(1)', 'Company website': 'acme.com' }, view: v, crmUrl: 'https://cloud.seatable.io/x' });
  assert.ok(html.includes('Acme &lt;b&gt;'));
  assert.ok(!html.includes('<script>'));
  assert.ok(!html.includes('javascript:'));
  assert.ok(html.includes('href="https://acme.com"'));
  assert.ok(html.includes('EUR 1,000'));
});

test('dashboard sections depend on the CRM Type', async () => {
  const { sectionsFor } = await import('../client-dashboard.mjs');
  const empty = collect('c1', { contacts: [], opportunities: [], interactions: [], offers: [] });
  const supplier = renderDashboard({ client: { Name: 'S', Type: 'Supplier' }, view: { ...empty, cases: [{ _id: 'k', Case: 'Q', Status: 'With supplier' }] }, crmUrl: '' });
  assert.ok(!supplier.includes('<h2>Opportunities</h2>'));
  assert.ok(!supplier.includes('<h2>Offers</h2>'));
  assert.ok(!supplier.includes('Open pipeline value'));
  assert.ok(supplier.includes('Open technical cases'));
  assert.ok(supplier.includes('<h2>Technical cases</h2>'));
  const client = renderDashboard({ client: { Name: 'C', Type: 'Client' }, view: empty, crmUrl: '' });
  assert.ok(client.includes('<h2>Opportunities</h2>') && client.includes('<h2>Offers</h2>') && client.includes('Open pipeline value'));
  const partner = sectionsFor('Partner', empty);
  assert.ok(partner.has('opportunities') && !partner.has('offers'));
  // A left-out section still shows when it has rows.
  assert.ok(sectionsFor('Supplier', { offers: [{ Offer: 'x' }] }).has('offers'));
  assert.equal(sectionsFor('', empty).size, 6);
});
