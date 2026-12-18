import { test } from 'node:test';
import assert from 'node:assert/strict';
import { folderName, SUBFOLDERS } from '../client-folders.mjs';

test('folder names are safe for SharePoint', () => {
  assert.equal(folderName('Escaut Valley'), 'Escaut Valley');
  assert.equal(folderName('A/B "Foods" Inc.'), 'A B Foods Inc');
  assert.equal(folderName('  '), '');
  assert.equal(SUBFOLDERS.length, 4);
});
