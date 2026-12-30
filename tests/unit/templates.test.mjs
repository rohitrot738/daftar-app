import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { inspect } from '../../web/js/converter/parts.js';
import { unzip } from '../support/office.mjs';

const folder = mkdtempSync(join(tmpdir(), 'templates-'));
after(() => rmSync(folder, { recursive: true }));
execFileSync('python3', ['templates/make_templates.py', folder]);
const file = (name) => new Uint8Array(readFileSync(join(folder, name)));

test('the blank files are what their names say', () => {
  assert.equal(inspect(file('word.docx')).type, 'word');
  assert.equal(inspect(file('cell.xlsx')).type, 'cell');
  assert.equal(inspect(file('slide.pptx')).type, 'slide');
});

test('every part that is referred to exists', () => {
  for (const name of ['word.docx', 'cell.xlsx', 'slide.pptx']) {
    const { names, xml } = unzip(file(name));
    for (const rels of names.filter((part) => part.endsWith('.rels'))) {
      const base = new URL(rels.replace(/_rels\/[^/]*$/, ''), 'http://x/');
      for (const [, target] of xml(rels).matchAll(/Target="([^"]+)"/g)) assert.ok(names.includes(new URL(target, base).pathname.slice(1)), `${name}: ${rels} → ${target}`);
    }
    const types = xml('[Content_Types].xml');
    for (const [, part] of types.matchAll(/PartName="\/([^"]+)"/g)) assert.ok(names.includes(part), `${name}: ${part}`);
    for (const part of names.filter((part) => /^(word|xl|ppt|docProps)\/.*(?<!\.rels)$/.test(part))) assert.ok(types.includes(`/${part}"`), `${name}: ${part} has no type`);
  }
});

test('a new document is A4 in Calibri 11, and in Mangal for Hindi', () => {
  const { xml } = unzip(file('word.docx'));
  assert.match(xml('word/document.xml'), /<w:pgSz w:w="11906" w:h="16838"\/>/);
  const defaults = xml('word/styles.xml').match(/<w:docDefaults>.*?<\/w:docDefaults>/s)[0];
  assert.match(defaults, /w:ascii="Calibri"[^>]* w:cs="Mangal"/);
  assert.match(defaults, /<w:sz w:val="22"\/><w:szCs w:val="22"\/>/);
  assert.match(defaults, /w:bidi="hi-IN"/);
});

test('a new document has the styles that the toolbar offers', () => {
  const styles = unzip(file('word.docx')).xml('word/styles.xml');
  for (const name of ['Normal', 'Title', 'Subtitle', 'heading 1', 'heading 2', 'heading 3', 'Quote', 'List Paragraph', 'Table Grid', 'header', 'footer'])
    assert.ok(styles.includes(`<w:name w:val="${name}"/>`), name);
});

test('a new document takes its fonts and the colours of its styles from its theme', () => {
  const styles = unzip(file('word.docx')).xml('word/styles.xml'), of = (name) => styles.match(new RegExp(`<w:style [^>]*><w:name w:val="${name}"/>.*?</w:style>`, 's'))[0];
  assert.match(styles.match(/<w:docDefaults>.*?<\/w:docDefaults>/s)[0], /w:asciiTheme="minorHAnsi"[^>]* w:cstheme="minorBidi"/);
  for (const name of ['Title', 'heading 1', 'heading 6']) assert.match(of(name), /w:asciiTheme="majorHAnsi"[^>]* w:cstheme="majorBidi"/, name);
  assert.match(of('heading 1'), /<w:color w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"\/>/);
  assert.doesNotMatch(styles, /<w:color w:val="[0-9A-F]{6}"\/>/);
});

test('a new sheet is one empty sheet in Calibri 11', () => {
  const { names, xml } = unzip(file('cell.xlsx'));
  assert.deepEqual(names.filter((name) => name.includes('worksheets/')), ['xl/worksheets/sheet1.xml']);
  assert.match(xml('xl/styles.xml'), /<sz val="11"\/>.*<name val="Calibri"\/>/s);
});

test('a new presentation is 16:9 with one title slide and the eleven layouts of PowerPoint', () => {
  const { names, xml } = unzip(file('slide.pptx'));
  assert.match(xml('ppt/presentation.xml'), /<p:sldSz cx="12192000" cy="6858000"\/>/);
  assert.deepEqual(names.filter((name) => /^ppt\/slides\/slide/.test(name)), ['ppt/slides/slide1.xml']);
  const layouts = names.filter((name) => /slideLayouts\/slideLayout\d/.test(name)).map(xml);
  assert.deepEqual(layouts.map((layout) => [layout.match(/<p:sldLayout [^>]*type="(\w+)"/)[1], layout.match(/<p:cSld name="([^"]+)"/)[1]]), [
    ['title', 'Title Slide'], ['obj', 'Title and Content'], ['secHead', 'Section Header'], ['twoObj', 'Two Content'], ['twoTxTwoObj', 'Comparison'], ['titleOnly', 'Title Only'], ['blank', 'Blank'],
    ['objTx', 'Content with Caption'], ['picTx', 'Picture with Caption'], ['vertTx', 'Title and Vertical Text'], ['vertTitleAndTx', 'Vertical Title and Text'],
  ]);
});
