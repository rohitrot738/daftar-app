// A document for people with other programs: core.js makes it from the docx.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toModern, toOther } from '../../web/js/converter/core.js';
import { formatOf } from '../../web/js/converter/foreign.js';
import { cells, paragraphs, unzip } from '../support/office.mjs';
import { png } from '../support/picture.mjs';

const fixture = (name) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const make = async (name, ext, charts) => toOther(await loadX2t(), fixture(name), name.endsWith('.xlsx') ? 'cell' : 'word', ext, charts);
const latin = (bytes) => new TextDecoder('latin1').decode(bytes);
const text = (bytes) => paragraphs(bytes).map((one) => one.text).filter(Boolean);

for (const ext of ['odt', 'rtf', 'dotx']) test(`a document as ${ext} is one, and opens again with the same text`, async () => {
  const bytes = await make('sample.docx', ext);
  assert.deepEqual(formatOf('x', bytes), { ext, type: 'word' });
  assert.deepEqual(text(await toModern(await loadX2t(), bytes, { ext, type: 'word' })), text(fixture('sample.docx')));
});

test('a template has all parts of the document', async () => {
  const before = unzip(fixture('settings.docx')), after = unzip(await make('settings.docx', 'dotx'));
  assert.deepEqual(after.names, before.names);
  for (const name of before.names) if (name !== '[Content_Types].xml') assert.deepEqual(after.bytes(name), before.bytes(name), name);
  assert.equal(after.xml('[Content_Types].xml'), before.xml('[Content_Types].xml').replace('wordprocessingml.document.main+xml', 'wordprocessingml.template.main+xml'));
});

for (const ext of ['ods', 'xltx']) test(`a workbook as ${ext} is one, and opens again with the same cells`, async () => {
  const bytes = await make('sample.xlsx', ext);
  assert.deepEqual(formatOf('x', bytes), { ext, type: 'cell' });
  assert.deepEqual(cells(await toModern(await loadX2t(), bytes, { ext, type: 'cell' })), cells(fixture('sample.xlsx')));
});

test('a template of a workbook has all its parts', async () => {
  const before = unzip(fixture('settings.xlsx')), after = unzip(await make('settings.xlsx', 'xltx'));
  for (const name of before.names) if (name !== '[Content_Types].xml') assert.deepEqual(after.bytes(name), before.bytes(name), name);
  assert.equal(after.xml('[Content_Types].xml'), before.xml('[Content_Types].xml').replace('spreadsheetml.sheet.main+xml', 'spreadsheetml.template.main+xml'));
});

test('fonts and styles have names that other programs read, and the dots of a list are dots', async () => {
  for (const name of ['sample.docx', 'rare.docx']) {
    const rtf = latin(await make(name, 'rtf')), fonts = rtf.slice(rtf.indexOf('{\\fonttbl'), rtf.indexOf('{\\colortbl'));
    assert.match(fonts, /\{\\f1\\fnil\\fcharset2\\fprq2[^;]* Symbol;\}/, name);
    assert.match(fonts, /\{\\f\d+\\fnil\\fprq2[^;]* Calibri;\}/);
    assert.equal(fonts.match(/\\fcharset2/g).length, fonts.match(/ (Symbol|Wingdings( \d)?|Webdings);/g).length);
    assert.match(rtf, /\{\\s\d+[^{}]* heading 1;\}/);
    for (const [, letters] of rtf.matchAll(/ \{\\uc1([^{}]*)\};/g)) assert.match(letters, /\\u(-|\d{3})/); // only names that ASCII does not have
  }
});

const PICTURE = png(40, 24), CHARTS = [{ name: 'Picture 1', title: 'बिक्री & दाम', picture: PICTURE }];

test('a chart is a picture in both: the converter would spoil it', async () => {
  const rtf = latin(await make('chart.docx', 'rtf', CHARTS));
  assert.ok(!rtf.includes('\\object'));
  assert.ok(rtf.includes(Buffer.from(PICTURE).toString('hex')));
  const odt = unzip(await make('chart.docx', 'odt', CHARTS)), pictures = odt.names.filter((name) => /^Pictures\//.test(name));
  assert.deepEqual(pictures.map((name) => Buffer.from(odt.bytes(name)).equals(Buffer.from(PICTURE))), [true]);
  assert.ok(!odt.names.some((name) => /^Object/.test(name)), odt.names.join());
  assert.match(odt.xml('content.xml'), /svg:width="12\.7(0\d*)?cm"/); // as large as the chart
});

test('old drawings are not made as small as nothing', async () => {
  const rtf = latin(await make('drawings.docx', 'rtf'));
  assert.equal(rtf.match(/\\picscalex100\\picscaley100/g).length, 6); // four, and what older programs get of two
  assert.doesNotMatch(rtf, /\\picscale[xy]0/);
});

test('an rtf ends where it ends', async () => assert.match(latin((await make('sample.docx', 'rtf')).slice(-3)), /\}\s*$/));

test('the room between lines and paragraphs that a document gives to all of them, but not in its tables', async () => {
  const odt = unzip(await make('sample.docx', 'odt')), body = odt.xml('content.xml');
  const [normal] = odt.xml('styles.xml').match(/<style:style [^>]*style:name="Normal">[^]*?<\/style:style>/);
  assert.match(normal, /fo:line-height="115%"/);
  assert.match(normal, /fo:margin-bottom="10pt"/);
  const styleOf = (words) => {
    const name = body.match(new RegExp(`<text:p text:style-name="(\\w+)"><text:span[^>]*>${words}<`))?.[1];
    return body.match(new RegExp(`<style:style [^>]*style:name="${name}">[^]*?</style:style>`))?.[0] ?? '';
  };
  assert.match(styleOf('दिल्ली'), /fo:margin-bottom="0pt"/);
  assert.match(styleOf('दिल्ली'), /fo:line-height="100%"/);
  assert.doesNotMatch(styleOf('बीच में'), /fo:margin-bottom/);
  assert.match(styleOf('बीच में'), /style:parent-style-name="Normal"/); // the converter leaves the usual style out
});

test('nothing is said about the room around a drawing when the document says nothing', async () => {
  for (const name of ['sample.docx', 'settings.docx']) assert.doesNotMatch(latin(await make(name, 'rtf')), /-2147483648/); // with that number LibreOffice does not show text boxes
});
