import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { changeEntries, readDirectory, replaceEntries, unpack } from '../../web/js/converter/zip.js';
import { unzipSync, zipSync } from '../../web/js/vendor/fflate.js';
import { unzip } from '../support/office.mjs';

const fixture = (name) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const text = (value) => new TextEncoder().encode(value);
const content = (bytes) => unzip(bytes).names.map((name) => [name, Buffer.from(unzip(bytes).bytes(name)).toString('base64')]);

for (const name of ['sample.docx', 'zip64.xlsx'])
  test(`parts of a zip file get other content, and all else stays as it was, in its order: ${name}`, () => {
    const before = fixture(name), changes = { '[Content_Types].xml': text('<a>दफ़्तर</a>'), 'docProps/core.xml': new Uint8Array(), 'not/there.xml': text('x') };
    const after = replaceEntries(before, changes);
    assert.deepEqual(content(after), content(before).map(([part, old]) => [part, part in changes ? Buffer.from(changes[part]).toString('base64') : old]));
    for (const entry of readDirectory(after)) assert.equal(unpack(after, entry).length, entry.size); // the sums are right too
    const data = Buffer.from(after), end = data.length - 22;
    assert.equal(data.readUInt32LE(end + 16) + data.readUInt32LE(end + 12), end, 'the directory begins and ends where the last record says');
  });

test('a part with a Hindi name keeps it', () => {
  const bytes = replaceEntries(zipSync({ 'word/दस्तावेज़.xml': text('<a/>') }), { 'word/दस्तावेज़.xml': text('<b/>') });
  assert.equal(unzip(bytes).xml('word/दस्तावेज़.xml'), '<b/>');
});

test('new entries come behind the old ones', () => {
  const before = zipSync({ 'a.xml': text('<a/>'), 'b.xml': text('<b/>') });
  assert.deepEqual(unzipSync(changeEntries(before, { 'b.xml': text('<c/>'), 'd/नया.xml': text('<d/>') })), { 'a.xml': text('<a/>'), 'b.xml': text('<c/>'), 'd/नया.xml': text('<d/>') });
});
