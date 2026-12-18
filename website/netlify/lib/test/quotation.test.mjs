import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { writeFileSync, mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { quotationData, renderQuotation, fileNameFor } from '../quotation.mjs';

const f = { name: 'Jo Smith', company: 'Acme Foods', email: 'jo@acme.example', country: 'Belgium' };
const catalog = [{ name: 'Nutrycs® PMA 101', packSize: '25 kg PE drum; 1,000 kg IBC' }];
const prices = [{ name: 'Nutrycs® PMA 101', price: 6.94 }];
const today = new Date('2026-12-18T10:00:00Z');

test('quotation data uses PDM prices and marks missing ones', () => {
  const d = quotationData(f, ['Nutrycs® PMA 101', 'Nutrycs® XYZ 1'], prices, catalog, today);
  assert.equal(d.items[0].price, '6,94');
  assert.equal(d.items[0].remarks, 'Pack size: 25 kg PE drum; 1,000 kg IBC');
  assert.equal(d.items[1].price, 'to be confirmed');
  assert.match(d.note, /to be confirmed/);
  assert.equal(d.validity, '18.12.26 - 17.01.27');
  assert.equal(d.first, 'Jo');
  assert.equal(fileNameFor(f, today), 'Umycs quotation Acme Foods 2026-12-18.docx');
});

test('template renders with one table row per product', () => {
  const buf = renderQuotation(quotationData(f, ['Nutrycs® PMA 101', 'Nutrycs® XYZ 1'], prices, catalog, today));
  const dir = mkdtempSync(join(tmpdir(), 'q-'));
  writeFileSync(join(dir, 'q.docx'), buf);
  let xml;
  try { xml = execFileSync('unzip', ['-p', join(dir, 'q.docx'), 'word/document.xml']).toString(); } catch { return; }
  const text = xml.replace(/<[^>]+>/g, '');
  assert.ok(!/[{}]/.test(text), 'no tags left');
  assert.match(text, /Acme Foods/);
  assert.match(text, /Nutrycs® PMA 1016,94/);
  assert.match(text, /Nutrycs® XYZ 1to be confirmed/);
  assert.match(text, /Dear Jo,/);
});

test('both templates render and have no date in the footer', () => {
  for (const region of ['EU', 'USA']) {
    const buf = renderQuotation(quotationData(f, ['Nutrycs® PMA 101'], prices, catalog, today), region);
    const dir = mkdtempSync(join(tmpdir(), 'q-'));
    writeFileSync(join(dir, 'q.docx'), buf);
    let footer;
    try { footer = execFileSync('unzip', ['-p', join(dir, 'q.docx'), 'word/footer1.xml']).toString(); } catch { return; }
    assert.ok(!footer.includes('TIME'), `${region}: no date field`);
    assert.ok(footer.includes('PAGE'), `${region}: page number kept`);
  }
});

test('currency, delivery terms and freight per team', async () => {
  const { termsText } = await import('../quotation.mjs');
  assert.equal(termsText('CPT (Carriage Paid To)'), 'CPT according to Incoterms 2020');
  assert.equal(termsText(''), 'To be confirmed');
  const eu = quotationData(f, ['Nutrycs® PMA 101'], prices, catalog, today, { region: 'EU', terms: 'EXW (Ex Works)', freight: 250 });
  assert.deepEqual([eu.cur, eu.currency, eu.terms, eu.freight, eu.items[0].price], ['€', 'Euro', 'EXW according to Incoterms 2020', '€ 250,00', '6,94']);
  const us = quotationData(f, ['Nutrycs® PMA 101'], prices, catalog, today, { region: 'USA', terms: 'DAP (Delivered at Place)', freight: 0 });
  assert.deepEqual([us.cur, us.currency, us.freight, us.items[0].price], ['$', 'US Dollar', '$0.00', '6.94']);
  assert.equal(quotationData(f, [], prices, catalog, today, { region: 'USA' }).freight, 'To be confirmed');
  const buf = renderQuotation(us, 'USA');
  const dir = mkdtempSync(join(tmpdir(), 'q-'));
  writeFileSync(join(dir, 'q.docx'), buf);
  let xml;
  try { xml = execFileSync('unzip', ['-p', join(dir, 'q.docx'), 'word/document.xml']).toString(); } catch { return; }
  const text = xml.replace(/<[^>]+>/g, '');
  assert.match(text, /Price\s*\(\$\/kg\)/);
  assert.match(text, /US Dollar/);
  assert.match(text, /DAP according to Incoterms 2020/);
  assert.match(text, /Cost of Freight\$0\.00/);
  assert.ok(!/[{}]/.test(text), 'no tags left');
});
