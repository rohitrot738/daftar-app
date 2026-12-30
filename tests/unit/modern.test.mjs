import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor, toModern } from '../../web/js/converter/core.js';
import { formatOf } from '../../web/js/converter/foreign.js';
import { inspect } from '../../web/js/converter/parts.js';
import { cells, slideText, unzip, wordText } from '../support/office.mjs';

const fixture = (name) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const text = (value) => new TextEncoder().encode(value);
const modern = async (name, bytes = fixture(name), password) => toModern(await loadX2t(), bytes, formatOf(name, bytes), password);

for (const name of ['old.doc', 'old.odt', 'old.rtf']) {
  test(`${name} becomes a docx with its words`, async () => {
    const bytes = await modern(name), words = wordText(bytes);
    assert.equal(inspect(bytes).type, 'word');
    for (const line of ['मासिक रिपोर्ट', 'यह एक परीक्षण दस्तावेज़ है। मोटा और तिरछा text in English.', 'दिल्ली']) assert.ok(words.includes(line), `${line} in ${words}`);
    toEditor(await loadX2t(), bytes, 'word');
  });
}
for (const name of ['old.xls', 'old.ods']) {
  test(`${name} becomes an xlsx with its numbers and formulas`, async () => {
    const bytes = await modern(name), found = cells(bytes), expected = cells(fixture('sample.xlsx'));
    for (const address in expected) if (String(expected[address]).length) assert.equal(String(found[address]).replace(/\s/g, ''), String(expected[address]).replace(/\s/g, ''), address);
    toEditor(await loadX2t(), bytes, 'cell');
  });
}
for (const [name, words] of [['old.ppt', ['नमस्ते भारत', 'अंत']], ['old.odp', ['नमस्ते भारत', 'दूसरा बिंदु']]]) {
  test(`${name} becomes a pptx with its slides`, async () => {
    const bytes = await modern(name), slides = slideText(bytes);
    assert.equal(slides.length, 2);
    for (const line of words) assert.ok(slides.flat().some((found) => found.trim() === line), `${line} in ${JSON.stringify(slides)}`);
    toEditor(await loadX2t(), bytes, 'slide');
  });
}

test('a text keeps every line and letter, in each encoding', async () => {
  const lines = ['नमस्ते, दुनिया', '', '  <b>&amp;</b>x', 'अंत'];
  const inUtf16 = new Uint8Array(Buffer.from(`\ufeff${lines.join('\r\n')}`, 'utf16le'));
  assert.match(unzip(await modern('a.txt', text('a\tb'))).xml('word/document.xml'), /<w:t [^>]*>a<\/w:t><w:tab\/><w:t [^>]*>b<\/w:t>/);
  for (const bytes of [text(lines.join('\n')), text(`\ufeff${lines.join('\r\n')}`), inUtf16])
    assert.deepEqual(wordText(await modern('a.txt', bytes)), lines);
  assert.equal(wordText(await modern('a.txt', Uint8Array.of(0x63, 0x61, 0x66, 0xe9)))[0], 'café');
});

test('a web page keeps its letters, whatever it says about them', async () => {
  for (const bytes of [text('<html><body><p>नमस्ते <b>भारत</b></p></body></html>'), text('<html><head><meta charset="utf-8"></head><body><p>नमस्ते भारत</p></body></html>'),
    new Uint8Array(Buffer.from('\ufeff<html><head><meta charset="utf-16"></head><body><p>नमस्ते भारत</p>', 'utf16le'))])
    assert.ok(wordText(await modern('a.html', bytes)).includes('नमस्ते भारत'));
});

test('a csv and a table in a web page become sheets', async () => {
  assert.deepEqual(cells(await modern('a.csv', text('नाम,खाता\nराम,00123'))), { A1: 'नाम', B1: 'खाता', A2: 'राम', B2: '00123' });
  assert.deepEqual(cells(await modern('a.xls', text('<table><tr><td>कुल<td>1,500.50</table>'))), { A1: 'कुल', B1: 1500.5 });
});

test('a table of Office 2003', async () => {
  const table = `<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
    <Worksheet ss:Name="खाता"><Table><Row><Cell><Data ss:Type="String">नाम</Data></Cell><Cell><Data ss:Type="Number">1500.5</Data></Cell></Row></Table></Worksheet></Workbook>`;
  assert.deepEqual(cells(await modern('a.xls', text(table))), { A1: 'नाम', B1: 1500.5 });
});

test('templates and files with macros go on as they are, for nothing of them needs another form to be read', async () => {
  const bytes = fixture('sample.docx');
  assert.equal(toModern(await loadX2t(), bytes, { ext: 'docm', type: 'word' }), bytes);
});

test('a file that cannot be read is damaged', async () => {
  const damaged = fixture('old.xls').map((byte, at) => (at > 1000 && at < 4000 ? 0 : byte));
  await assert.rejects(modern('a.xls', damaged), { code: 'damaged' });
});
