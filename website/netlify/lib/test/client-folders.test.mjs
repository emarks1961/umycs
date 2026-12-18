import { test } from 'node:test';
import assert from 'node:assert/strict';
import PizZip from 'pizzip';
import { folderName, groupFor, SUBFOLDERS, docxText, meetingCustomer, meetingFolderName } from '../client-folders.mjs';

test('folder names are safe for SharePoint', () => {
  assert.equal(folderName('Escaut Valley'), 'Escaut Valley');
  assert.equal(folderName('A/B "Foods" Inc.'), 'A B Foods Inc');
  assert.equal(folderName('  '), '');
  assert.equal(SUBFOLDERS.length, 4);
});

test('groups by CRM type, prospects get none', () => {
  assert.equal(groupFor('Supplier'), 'Suppliers');
  assert.equal(groupFor('Client'), 'Clients');
  assert.equal(groupFor('Prospect'), 'Prospects');
  assert.equal(groupFor(null), 'Other');
});

test('docx text', () => {
  const zip = new PizZip();
  zip.file('word/document.xml', '<w:document><w:body><w:p><w:r><w:t>Meeting with Incopa</w:t></w:r></w:p><w:p><w:r><w:t>R&amp;D</w:t></w:r></w:p></w:body></w:document>');
  assert.equal(docxText(zip.generate({ type: 'nodebuffer' })), 'Meeting with Incopa\nR&D');
});

test('meeting customer recognition', () => {
  const customers = [{ key: 'a', Name: 'Incopa' }, { key: 'b', Name: 'Escaut Valley' }, { key: 'c', Name: 'Umycs BV' }, { key: 'd', Name: 'ABC' }];
  const contacts = [{ Name: 'Marie Dupont', customerKeys: ['b'] }];
  assert.equal(meetingCustomer('2026-12-18 Incopa review - meeting notes.docx', 'Escaut Valley was mentioned', customers, contacts), 'a');
  assert.equal(meetingCustomer('Weekly - meeting notes.docx', 'Marie Dupont presented the trial', customers, contacts), 'b');
  assert.equal(meetingCustomer('Weekly.docx', 'Incopa and Escaut Valley both', customers, contacts), null);
  assert.equal(meetingCustomer('Weekly.docx', 'Umycs BV internal; abc', customers, contacts), null);
  assert.equal(meetingCustomer('Weekly.docx', 'Incopanese', customers, contacts), null);
});

test('meeting folder name comes from the notes file name', () => {
  assert.equal(meetingFolderName('2026-12-18 Weekly - meeting notes.docx'), '2026-12-18 Weekly');
  assert.equal(meetingFolderName('Call: Acme.docx'), 'Call Acme');
});
