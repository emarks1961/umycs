import { test } from 'node:test';
import assert from 'node:assert/strict';
import { enquiryFields, ENQUIRY_SCHEMA, REQUEST_TYPES } from '../enquiry.mjs';
import { interactionRow, teamsMessage } from '../form-to-crm.mjs';
import { subjectFor, wants } from '../reply-draft.mjs';

const productNames = ['Nutrycs® PFA 101', 'Nutrycs® TGT 101'];

test('enquiry: Claude answer becomes form fields; unknown values are dropped', () => {
  const f = enquiryFields({
    name: 'Jean Dupont', company: '', country: 'France', products: ['nutrycs® pfa 101', 'Made up'],
    request: ['Product samples', 'A quotation', 'Send bitcoin'], message: 'Wants samples and prices.', application: 'Wine',
    question: 'ignored', process: 'ignored', target: '',
  }, { from: 'Jean@Vins-Dupont.fr', fromName: 'Jean', subject: 'Demande de prix', mailbox: 'info@umycs.com', productNames });
  assert.equal(f.email, 'jean@vins-dupont.fr');
  assert.equal(f.company, 'vins-dupont.fr');
  assert.equal(f.product, 'Nutrycs® PFA 101');
  assert.equal(f.request, 'Product samples, A quotation');
  assert.equal(f.question, '');
  assert.equal(f.source, 'email');
  assert.equal(f.replySubject, 'Re: Demande de prix');
  assert.deepEqual(wants(f.request), { info: false, samples: true, quote: true });
  assert.equal(subjectFor(f, wants(f.request)), 'Re: Demande de prix');
  const row = interactionRow(f, '2026-12-19T12:00:00Z', 'abc@mail');
  assert.equal(row.Type, 'Email in');
  assert.match(row.Subject, /^Email enquiry \(Product samples, A quotation\)/);
  assert.match(row.Notes, /Enquiry handled from info@umycs.com/);
  assert.match(row.Notes, /Message-ID: abc@mail/);
  assert.match(teamsMessage(f, { label: 'CRM & Sales', url: 'https://x/' }, 'ok').attachments[0].content.body[0].text, /^Email enquiry from vins-dupont.fr \(to info@umycs.com\)/);
});

test('enquiry: nothing recognised means "More information"; technical fields only for technical support', () => {
  const f = enquiryFields({ request: [], products: [] }, { from: 'a@gmail.com', fromName: 'Ann', subject: 'Re: hello', mailbox: 'x', productNames });
  assert.equal(f.request, 'More information');
  assert.equal(f.company, '');
  assert.equal(f.name, 'Ann');
  assert.equal(f.replySubject, 'Re: hello');
  const t = enquiryFields({ request: ['Technical support'], question: 'Haze', process: '15 C', target: 'clear', message: 'm' }, { from: 'a@b.com', subject: 's', productNames });
  assert.equal(t.question, 'Haze');
  assert.equal(t.process, '15 C');
  assert.deepEqual(ENQUIRY_SCHEMA.properties.request.items.enum, REQUEST_TYPES);
});
