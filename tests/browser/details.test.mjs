// Details of drawings that the engine does not write by itself are still there in the saved file. Most designs of
// presentations have them, and so do diagrams, charts and big coloured letters in all files.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { replaceEntries } from '../../web/js/converter/zip.js';
import { openEditor } from '../support/editor.mjs';
import { unzip } from '../support/office.mjs';

const read = (name) => new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));
const open = async (type, name) => openEditor(type, toEditor(await loadX2t(), read(name), type));

/** All spaces around lines in charts and in the design of slides that are in percent of the height of the letters. */
function spaces(file) {
  const zip = unzip(file);
  return zip.names.filter((name) => /\/(chart|slideMaster)\d+\.xml$/.test(name)).sort()
    .flatMap((name) => zip.xml(name).match(/<a:spc(Bef|Aft)><a:spcPct val="[1-9]\d*"/g) ?? []);
}

/** Of each round gradient in a file, where its middle and its tile are. Those that every design has are there only once. */
function gradients(file, part = '.xml') {
  const zip = unzip(file);
  const sorted = (tag) => { const [name, ...values] = tag.match(/[\w:]+(="[^"]*")?/g); return [name, ...values.sort()].join(' '); };
  return zip.names.filter((name) => name.endsWith('.xml') && name.includes(part))
    .flatMap((name) => zip.xml(name).match(/<(\w+):path\s+(\1:)?path=[^]*?<\/\1:gradFill>/g) ?? [])
    .map((gradient) => gradient.match(/<\w+:(path|fillToRect|tileRect)\b[^>]*>/g).map(sorted).join(', '));
}
const IN_DESIGN = ['a:path path="circle", a:fillToRect b="180000" l="50000" r="50000" t="-80000"', 'a:path path="circle", a:fillToRect b="50000" l="50000" r="50000" t="50000"'];
const IN_CHART = 'a:path path="circle", a:fillToRect l="100000" t="100000", a:tileRect b="-100000" r="-100000"';
const IN_TEXT = 'w14:path w14:path="circle", w14:fillToRect w14:l="100000" w14:t="100000"';

for (const [type, name, count, more] of [['word', 'details.docx', 2, [IN_TEXT]], ['cell', 'details.xlsx', 2, []], ['slide', 'details.pptx', 11, []]]) {
  test(name, async () => {
    assert.equal(spaces(read(name)).length, count);
    assert.deepEqual([...new Set(gradients(read(name)))].sort(), [...IN_DESIGN, IN_CHART, ...more].sort());
    const editor = await open(type, name), saved = await editor.save();
    assert.deepEqual(spaces(saved), spaces(read(name)));
    assert.deepEqual([...new Set(gradients(saved))].sort(), [...IN_DESIGN, IN_CHART, ...more].sort());
    assert.deepEqual(editor.problems, []);
    await editor.close();
  });
}

test('the distances between lines and between letters stay the same to the hundredth of a point', async () => {
  const lines = [['lnSpc', 'spcPct', 115000], ['lnSpc', 'spcPct', 114000], ['lnSpc', 'spcPts', 1191], ['spcBef', 'spcPts', 608], ['spcAft', 'spcPts', 146]], letters = [-291, -12, 3, 29];
  const texts = [...lines.map(([side, kind, val]) => `<a:p><a:pPr><a:${side}><a:${kind} val="${val}"/></a:${side}></a:pPr><a:r><a:rPr/><a:t>x</a:t></a:r></a:p>`), ...letters.map((spc) => `<a:p><a:r><a:rPr spc="${spc}"/><a:t>x</a:t></a:r></a:p>`)].join('');
  const name = 'ppt/slides/slide1.xml', before = read('details.pptx'), slide = unzip(before).xml(name).replace('</p:txBody>', `${texts}</p:txBody>`);
  const editor = await openEditor('slide', toEditor(await loadX2t(), replaceEntries(before, { [name]: new TextEncoder().encode(slide) }), 'slide')), saved = unzip(await editor.save()).xml(name);
  const found = (tag) => [...saved.matchAll(tag)].map(([, ...values]) => values.map((value) => (/^-?\d+$/.test(value) ? Number(value) : value)));
  assert.deepEqual(found(/<a:(lnSpc|spcBef|spcAft)>\s*<a:(\w+) val="(\d+)"/g).slice(-lines.length), lines);
  assert.deepEqual(found(/ spc="(-?\d+)"/g).flat().slice(-letters.length), letters);
  await editor.close();
});

test('a copied slide has the same light', async () => {
  const editor = await open('slide', 'details.pptx');
  await editor.page.evaluate(() => window.engine.api.DublicateSlide());
  assert.deepEqual(gradients(await editor.save(), '/chart'), [IN_CHART, IN_CHART]);
  await editor.close();
});
