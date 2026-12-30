import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { formatOf } from '../../web/js/converter/foreign.js';
import { rewrite } from '../../web/js/converter/zip.js';
import { compound } from '../support/compound.mjs';

const fixture = (name) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const text = (value) => new TextEncoder().encode(value);
const zipOf = (name, from, to) => rewrite(fixture(name), (part) => part === '[Content_Types].xml' && ((types) => types.replace(from, to)));

test('the files of today are known by what is in them', () => {
  assert.deepEqual(formatOf('a.docx', fixture('sample.docx')), { ext: 'docx', type: 'word' });
  assert.deepEqual(formatOf('msf:1234', fixture('sample.xlsx')), { ext: 'xlsx', type: 'cell' });
  assert.deepEqual(formatOf('a.docx', fixture('sample.pptx')), { ext: 'pptx', type: 'slide' });
});

test('templates, shows and files with macros are something else', () => {
  const word = 'vnd.openxmlformats-officedocument.wordprocessingml.document.main';
  const cell = 'vnd.openxmlformats-officedocument.spreadsheetml.sheet.main', slide = 'vnd.openxmlformats-officedocument.presentationml.presentation.main';
  for (const [name, from, to, ext, type] of [
    ['sample.docx', word, 'vnd.ms-word.document.macroEnabled.main', 'docm', 'word'],
    ['sample.docx', word, 'vnd.openxmlformats-officedocument.wordprocessingml.template.main', 'dotx', 'word'],
    ['sample.docx', word, 'vnd.ms-word.template.macroEnabledTemplate.main', 'dotm', 'word'],
    ['sample.xlsx', cell, 'vnd.ms-excel.sheet.macroEnabled.main', 'xlsm', 'cell'],
    ['sample.xlsx', cell, 'vnd.openxmlformats-officedocument.spreadsheetml.template.main', 'xltx', 'cell'],
    ['sample.xlsx', cell, 'vnd.ms-excel.template.macroEnabled.main', 'xltm', 'cell'],
    ['sample.xlsx', `${cell}+xml`, 'vnd.ms-excel.sheet.binary.macroEnabled.main', 'xlsb', 'cell'],
    ['sample.pptx', slide, 'vnd.ms-powerpoint.presentation.macroEnabled.main', 'pptm', 'slide'],
    ['sample.pptx', slide, 'vnd.openxmlformats-officedocument.presentationml.slideshow.main', 'ppsx', 'slide'],
    ['sample.pptx', slide, 'vnd.ms-powerpoint.slideshow.macroEnabled.main', 'ppsm', 'slide'],
    ['sample.pptx', slide, 'vnd.openxmlformats-officedocument.presentationml.template.main', 'potx', 'slide'],
    ['sample.pptx', slide, 'vnd.ms-powerpoint.template.macroEnabled.main', 'potm', 'slide'],
  ]) assert.deepEqual(formatOf('x', zipOf(name, from, to)), { ext, type }, ext);
});

test('old files are known by what is in them, whatever they are called', () => {
  for (const [name, ext, type] of [['old.doc', 'doc', 'word'], ['old.xls', 'xls', 'cell'], ['old.ppt', 'ppt', 'slide'],
    ['old.odt', 'odt', 'word'], ['old.ods', 'ods', 'cell'], ['old.odp', 'odp', 'slide'], ['old.rtf', 'rtf', 'word']])
    for (const called of [name, 'x', 'x.docx', 'x.xlsx']) assert.deepEqual(formatOf(called, fixture(name)), { ext, type }, `${name} as ${called}`);
});

test('of a file with a password only the name tells the type', () => {
  assert.deepEqual(formatOf('a.docx', fixture('password.docx')), { ext: 'locked', type: 'word' });
  assert.deepEqual(formatOf('a.XLSM', fixture('password.docx')), { ext: 'locked', type: 'cell' });
  assert.deepEqual(formatOf('a', fixture('password.docx')), { ext: 'locked', type: null });
});

test('texts go by their name', () => {
  for (const [name, content, ext, type] of [
    ['a.txt', 'नमस्ते', 'txt', 'word'], ['a.TXT', '', 'txt', 'word'], ['a.csv', 'क,ख', 'csv', 'cell'], ['a.tsv', 'क\tख', 'csv', 'cell'],
    ['a.html', '<p>नमस्ते', 'html', 'word'], ['a.htm', ' \n<!DOCTYPE html><p>x', 'html', 'word'],
  ]) assert.deepEqual(formatOf(name, text(content)), { ext, type }, name);
  assert.deepEqual(formatOf('a.csv', Uint8Array.of(0xff, 0xfe, 0x15, 0x09)), { ext: 'csv', type: 'cell' }, 'UTF-16');
});

test('what banks call xls is often a web page, a table of 2003 or a text', () => {
  for (const [content, ext] of [
    ['<html><body><table><tr><td>1</table>', 'table'], ['\ufeff\n<TABLE border=1>', 'table'], ['<style>x</style><table>', 'table'],
    ['<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">', 'xls'],
    ['Date\tAmount\n1\t2', 'csv'],
  ]) assert.deepEqual(formatOf('Statement.xls', text(content)), { ext, type: 'cell' }, content);
  assert.deepEqual(formatOf('a.xml', text('<?xml version="1.0"?><?mso-application progid="Word.Document"?><w:wordDocument xmlns:w="x">')), { ext: 'doc', type: 'word' });
  assert.deepEqual(formatOf('a.xml', text('<?xml version="1.0"?>\n<office:document xmlns:office="x" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet">')), { ext: 'fods', type: 'cell' });
  assert.deepEqual(formatOf('a.doc', text('<html><body><p>x')), { ext: 'html', type: 'word' });
});

test('a PDF is known by how it begins, whatever it is called', () => {
  for (const name of ['a.pdf', 'a', 'a.docx']) assert.deepEqual(formatOf(name, text('%PDF-1.7\n')), { ext: 'pdf', type: 'pdf' }, name);
  assert.deepEqual(formatOf('a.pdf', text('\n\n%PDF-1.4\n')), { ext: 'pdf', type: 'pdf' });
  assert.deepEqual(formatOf('a.txt', text('about %PDF-1.4')), { ext: 'txt', type: 'word' });
});

test('other files are none of ours', () => {
  const damaged = fixture('old.doc').slice(0, 700);
  for (const [name, bytes] of [
    ['a.docx', Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 0, 0)], ['a.docx', new Uint8Array(0)], ['a.xls', Uint8Array.of(1, 0, 2, 0)],
    ['a.docx', text('hello')], ['a.txt', Uint8Array.of(0x50, 0, 0, 1)], ['a.doc', damaged], ['a', text('hello')], ['a.xml', text('<a/>')], ['a.zip', zipOf('sample.docx', 'main+xml', 'x')],
  ]) assert.equal(formatOf(name, bytes), null, name);
});

test('a sheet inside a document does not make it a sheet', () => {
  const inside = [['Root Entry', 5, -1, -1, 2], ['WordDocument', 2], ['ObjectPool', 1, -1, 1, 3], ['_1', 1, -1, -1, 4], ['Workbook', 2]];
  assert.equal(formatOf('x', compound(inside)).ext, 'doc');
  assert.equal(formatOf('x', compound([['Root Entry', 5, -1, -1, 1], ['Book', 2]])).ext, 'xls'); // of Excel 95
  assert.equal(formatOf('x', compound([['Root Entry', 5, -1, -1, 1], ['MBD01', 1, -1, -1, 2], ['Workbook', 2]])), null);
});

test('a directory that goes round in circles comes to an end', () => {
  assert.equal(formatOf('x', compound([['Root Entry', 5, -1, -1, 1], ['a', 2, 1, 1]])), null);
  const endless = compound([['Root Entry', 5, -1, -1, 1], ['a', 2]]);
  endless.set([1, 0, 0, 0], 512 + 4);
  assert.equal(formatOf('x', endless), null);
});
