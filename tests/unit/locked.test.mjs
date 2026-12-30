import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { lock, toModern } from '../../web/js/converter/core.js';
import { formatOf } from '../../web/js/converter/foreign.js';
import { wordText } from '../support/office.mjs';

const fixture = (name) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const locked = { ext: 'locked', type: 'word' };

test('a password opens the file, and gives it as it was before it was locked', async () => {
  const bytes = fixture('password.docx');
  assert.deepEqual(wordText(toModern(await loadX2t(), bytes, locked, '1234')), wordText(fixture('sample.docx')));
  await assert.rejects(async () => toModern(await loadX2t(), bytes, locked), { code: 'password' });
  await assert.rejects(async () => toModern(await loadX2t(), bytes, locked, '12345'), { code: 'wrongPassword' });
});

test('what is locked opens with its password only, byte for byte as it was', async () => {
  for (const [name, password] of [['sample.docx', 'पासवर्ड <1> & "2"'], ['sample.xlsx', ' a '], ['sample.pptx', 'é']]) {
    const bytes = fixture(name), safe = lock(await loadX2t(), bytes, password);
    assert.equal(formatOf(name, safe).ext, 'locked');
    assert.ok(Buffer.from(toModern(await loadX2t(), safe, locked, password)).equals(bytes), name);
    await assert.rejects(async () => toModern(await loadX2t(), safe, locked, password.trim() + 'x'), { code: 'wrongPassword' });
  }
});
