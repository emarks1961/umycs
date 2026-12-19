import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  normalizeSubject, caseTitle, buildParties, classify, guessStep, nextStatus, sanitizeExtraction, caseFill,
  overviewData, renderOverview, overviewKey, overviewUrl, casesForClient, teamsCaseCard, caseUrl,
} from '../technical-cases.mjs';
import { keyMatches, collect, renderDashboard } from '../client-dashboard.mjs';

const clients = [
  { _id: 'oeno', Name: 'Oenobiotech', Type: 'Supplier', 'Company website': 'www.oenobiotech.com' },
  { _id: 'acme', Name: 'Acme Syrups', Type: 'Client', 'Company website': 'https://acme-syrups.example/' },
];
const contacts = [
  { _id: 'hans', Name: 'Hans de Bie', email: 'h.debie@oenobiotech.com', Customer: 'Oenobiotech' },
  { _id: 'ann', Name: 'Ann Buyer', email: 'ann@acme-syrups.example', Customer: 'Acme Syrups' },
];
const internal = ['umycs.com'];

test('subjects: prefixes are removed for thread matching and titles', () => {
  assert.equal(normalizeSubject('RE: Fw: AW:  Enzyme support for date syrup'), 'enzyme support for date syrup');
  assert.equal(normalizeSubject('[EXTERNAL] FW: Enzyme support'), 'enzyme support');
  assert.equal(caseTitle('Re: FW: Enzyme support for Date Syrup'), 'Enzyme support for Date Syrup');
  assert.equal(caseTitle(''), 'Technical question');
});

test('parties: supplier, client, unknown and internal addresses', () => {
  const p = buildParties(clients, contacts);
  const hans = classify('H.deBie@oenobiotech.com', p, internal);
  assert.equal(hans.role, 'supplier');
  assert.equal(hans.contact._id, 'hans');
  assert.equal(classify('sales@oenobiotech.com', p, internal).role, 'supplier');
  const ann = classify('ann@acme-syrups.example', p, internal);
  assert.equal(ann.role, 'client');
  assert.deepEqual(ann.clients.map((c) => c._id), ['acme']);
  assert.equal(classify('someone@gmail.com', p, internal).role, 'client');
  assert.equal(classify('pj.heijkoop@umycs.com', p, internal).role, 'internal');
});

test('steps and status follow the usual client -> Umycs -> supplier flow', () => {
  const I = { role: 'internal' }, S = { role: 'supplier' }, C = { role: 'client' };
  assert.equal(guessStep(C, [I], true), 'Question from client');
  assert.equal(guessStep(I, [S, I], false), 'Forwarded to supplier');
  assert.equal(guessStep(S, [I], false), 'Answer from supplier');
  assert.equal(guessStep(I, [C], false), 'Recommendation to client');
  assert.equal(guessStep(I, [I], false), 'Internal note');
  assert.equal(nextStatus('New', 'Forwarded to supplier', true), 'With supplier');
  assert.equal(nextStatus('With supplier', 'Info requested from client', true), 'Waiting for client info');
  assert.equal(nextStatus('Waiting for client info', 'Info from client', true), 'With supplier');
  assert.equal(nextStatus('Waiting for client info', 'Info from client', false), 'New');
  assert.equal(nextStatus('With supplier', 'Answer from supplier', true), null);
  assert.equal(nextStatus('Solved', 'Forwarded to supplier', true), null);
});

test('Claude output is limited to allowed values and fills only empty fields', () => {
  const x = sanitizeExtraction({
    summary: 'Hans asks for temperatures.', step: 'Hack the planet', title: 'Date syrup viscosity',
    question: 'Lower viscosity', process_conditions: '', target: '<5,000 cP', info_needed: 'Filtration temperature',
    recommendation: '', application: 'Fruit Juice', question_type: 'Nonsense', products: ['nutrycs® pfa 101', 'Unknown'],
  }, ['Nutrycs® PFA 101']);
  assert.equal(x.step, '');
  assert.equal(x.question_type, '');
  assert.deepEqual(x.products, ['Nutrycs® PFA 101']);
  const fill = caseFill({ Question: 'Typed by PJ', Target: '' }, x);
  assert.equal(fill.Question, undefined);
  assert.equal(fill.Target, '<5,000 cP');
  assert.equal(fill.Application, 'Fruit Juice');
  assert.equal(fill['Info needed from client'], 'Filtration temperature');
});

test('overview: open cases grouped by status, escaped, secret link', () => {
  const cases = [
    { _id: 'c1', 'Case no': '1', Case: 'Date syrup <viscosity>', Status: 'With supplier', 'Due date': '2026-12-01', Client: [], Supplier: [{ row_id: 'oeno', display_value: 'Oenobiotech' }] },
    { _id: 'c2', 'Case no': '2', Case: 'Wine haze', Status: 'Solved', _mtime: '2026-12-18T10:00:00Z', Outcome: 'Fixed' },
    { _id: 'c3', 'Case no': '3', Case: 'Beer filtration', Status: 'New' },
  ];
  const log = [{ Case: [{ row_id: 'c1' }], Date: '2026-12-17 14:38', Step: 'Info from client', Summary: 'Temperatures confirmed' }];
  const d = overviewData(cases, log, new Date('2026-12-19T10:00:00Z'));
  assert.equal(d.stats.open, 2);
  assert.equal(d.stats.overdue, 1);
  assert.deepEqual(d.groups.map((g) => g.status), ['New', 'With supplier']);
  const html = renderOverview(d);
  assert.ok(html.includes('Date syrup &lt;viscosity&gt;'));
  assert.ok(html.includes('TS-0001'));
  assert.ok(html.includes('Temperatures confirmed'));
  assert.ok(html.includes('Wine haze'));
  const url = new URL(overviewUrl('https://umycs.netlify.app', 's3cret'));
  assert.equal(url.pathname, '/api/technical-cases');
  assert.ok(keyMatches('s3cret', 'TS', 'overview', url.searchParams.get('k')));
  assert.equal(url.searchParams.get('k'), overviewKey('s3cret'));
});

test('client dashboard lists the cases of the client, as client or supplier', () => {
  const cases = [
    { _id: 'c1', 'Case no': '1', Case: 'Date syrup', Status: 'With supplier', Supplier: [{ row_id: 'oeno' }], Client: [{ row_id: 'acme' }] },
    { _id: 'c2', 'Case no': '2', Case: 'Other', Status: 'New', Client: [{ row_id: 'zzz' }] },
  ];
  const mine = casesForClient('oeno', cases);
  assert.equal(mine.length, 1);
  assert.equal(mine[0].role, 'Supplier');
  assert.equal(casesForClient('acme', cases)[0].role, 'Client');
  const view = collect('oeno', { contacts: [], opportunities: [], interactions: [], offers: [] });
  view.cases = mine;
  const html = renderDashboard({ client: { Name: 'Oenobiotech' }, view, crmUrl: 'https://cloud.seatable.io/' });
  assert.ok(html.includes('Technical cases'));
  assert.ok(html.includes('TS-0001'));
  assert.ok(html.includes(encodeURIComponent('c1')));
  const noCases = renderDashboard({ client: { Name: 'X' }, view: collect('x', { contacts: [], opportunities: [], interactions: [], offers: [] }), crmUrl: '' });
  assert.ok(!noCases.includes('Technical cases'));
});

test('Teams card links to the case', () => {
  const card = teamsCaseCard({ kind: 'new', caseRow: { _id: 'c1', Case: 'Date syrup', 'Case no': '1', Status: 'New' }, entry: { From: 'PJ', To: 'Hans', Details: 'Text' } });
  const c = card.attachments[0].content;
  assert.match(c.body[0].text, /^New technical case: Date syrup/);
  assert.equal(c.actions[0].url, caseUrl('c1'));
});

test('website form: a technical support request becomes a case and a first log entry', async () => {
  const { caseFromForm, caseEmailSubject, normalizeSubject: ns } = await import('../technical-cases.mjs');
  const { fields, teamsMessage } = await import('../form-to-crm.mjs');
  const f = fields({ name: 'Ann Buyer', company: 'Acme Syrups', email: 'Ann@Acme.example', country: 'France', request: 'Technical support',
    application: 'Fruit Juice', question: 'Our date syrup is too viscous.\nWhat dosage?', process: 'Extraction 85 °C', target: '< 5,000 cP' });
  const { caseRow, logRow } = caseFromForm(f, '2026-12-19T12:00:00Z', 'abc');
  assert.equal(caseRow.Case, 'Acme Syrups: Our date syrup is too viscous.');
  assert.equal(caseRow.Status, 'New');
  assert.equal(caseRow['Due date'], '2026-12-22');
  assert.equal(caseRow.Application, 'Fruit Juice');
  assert.equal(caseRow['Process conditions'], 'Extraction 85 °C');
  assert.match(caseRow['End customer'], /ann@acme\.example/);
  assert.equal(logRow.Step, 'Question from client');
  assert.equal(logRow['Message-ID'], 'netlify-form-abc');
  const subject = caseEmailSubject('TS-0002', caseRow.Case);
  assert.equal(subject, 'Your technical question to Umycs (TS-0002): Our date syrup is too viscous.');
  assert.equal(ns(`RE: ${subject}`), ns(subject));
  const multi = caseFromForm({ ...f, industry: 'Rocket fuel, Wine, Dairy', application: '' });
  assert.equal(multi.caseRow.Application, 'Wine');
  assert.match(multi.logRow.Details, /Application area\(s\): Rocket fuel, Wine, Dairy/);
  assert.equal(caseFromForm({ ...f, industry: 'Rocket fuel', application: 'Rocket fuel' }).caseRow.Application, '');
  const card = teamsMessage(f, { label: 'CRM & Sales', url: 'https://x/' }, 'Logged', { note: 'Case TS-0002 opened', caseUrl: 'https://case', replyUrl: 'mailto:a@b' });
  const c = card.attachments[0].content;
  assert.ok(c.body.some((b) => /Technical question: Our date syrup/.test(b.text || '')));
  assert.deepEqual(c.actions.map((a) => a.title), ['Open the technical case', 'Reply to the client', 'Open CRM & Sales']);
});
