// The menu "insert" of a sheet. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, enter, inMenu, message, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { choose, chosen, choosePhoto, drawn, file, fillIn, inFile, isOff, links, look, undo, write as writeIn } from '../support/menu-cell.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('cell');

const COSTS = { A1: 'माह\tख़र्च\tबचत\nजन\t5\t9\nफ़र\t7\t4\nमार्च\t6\t8' };
const write = (values) => writeIn('insert', values);
/** How far the middle of what is chosen is from the middle of the sheet that is seen, in px. */
const offMiddle = () => page.evaluate(() => {
  const { box: [left, top, right, bottom] } = window.Daftar.selection(window.Asc.editor), { width, height } = document.querySelector('#holder').getBoundingClientRect();
  return [(left + right) / 2 - width / 2, (top + bottom) / 2 - height / 2, right - left - width];
});
const charts = async () => { const { names, xml } = unzip(await file()); return names.filter((name) => /^xl\/charts\/chart\d+\.xml$/.test(name)).map(xml); };

test('a picture stands in the middle of what is seen, and its menu comes', async () => {
  await write();
  await choosePhoto(() => use('picture'));
  const [picture, ...others] = await drawn();
  assert.deepEqual([picture.kind, others.length], ['pic', 0]);
  await tap('menu');
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'तस्वीर');
  await undo();
  assert.deepEqual(await drawn(), []);
});

for (const preset of ['star5', 'flowChartDecision', 'line', 'lineWithArrow', 'bentConnector5WithTwoArrows']) test(`the shape ${preset}`, async () => {
  await write({ B2: 'पाठ' });
  await use('shape', `shape-${preset}`);
  const [across, down] = await offMiddle();
  assert.ok(Math.abs(across) < 25 && Math.abs(down) < 25, `${across} ${down}`);
  const [shape, ...others] = await drawn();
  assert.deepEqual([shape.preset, others.length, shape.goesWith], [preset.replace(/With(Two)?Arrows?$/, ''), 0, 'twoCell']);
  assert.equal(/<a:tailEnd type="arrow"/.test(shape.xml), /With/.test(preset));
  assert.equal(/<a:headEnd type="arrow"/.test(shape.xml), /Two/.test(preset));
  assert.deepEqual(await inFile(), { B2: 'पाठ' });
  await undo();
  assert.deepEqual(await drawn(), []);
});

test('text in a box, and letters with a look', async () => {
  await write({ A1: 'बाहर' });
  await use('textBox');
  await phone.type('अंदर');
  assert.match((await drawn())[0].xml, /<xdr:txBody>.*अंदर/s);
  assert.deepEqual(await inFile(), { A1: 'बाहर' });
  await write();
  await use('wordArt', 'wordArt-3');
  await phone.wait(300);
  const [across, down, wider] = await offMiddle();
  assert.ok(Math.abs(across) < 40 && Math.abs(down) < 40 && wider < 0, `${across} ${down} ${wider}`);
  assert.match((await drawn())[0].xml, /<a:rPr [^>]*>.*<a:(gradFill|solidFill)>/s);
});

for (const [type, kind] of [[0, 'barChart'], [15, 'pie3DChart'], [10, 'lineChart'], [33, 'scatterChart'], [39, 'lineChart'], [44, 'radarChart']]) test(`the chart ${type}, a ${kind}`, async () => {
  await write(COSTS);
  await choose('A1:C4');
  await use('chart', `chart-${type}`);
  const [across, , wider] = await offMiddle();
  assert.ok(Math.abs(across) < 25 && wider < 0, `${across} ${wider}`);
  const [xml] = await charts();
  assert.match(xml, new RegExp(`<c:${kind}>`));
  assert.match(xml, /<c:f>Sheet1!\$B\$2:\$B\$4<\/c:f>/);
  await undo();
  assert.deepEqual(await charts(), []);
});

test('a chart of whole columns has only the rows with numbers', async () => {
  await write(COSTS);
  await choose('A:B');
  await use('chart', 'chart-0');
  assert.match((await charts())[0], /<c:f>Sheet1!\$B\$2:\$B\$4<\/c:f>/);
});

test('a chart takes the whole table around the chosen cell, and says when there are no numbers', async () => {
  await write(COSTS);
  await choose('B2');
  await use('chart', 'chart-0');
  assert.match((await charts())[0], /<c:f>Sheet1!\$B\$2:\$B\$4<\/c:f>.*<c:f>Sheet1!\$C\$2:\$C\$4<\/c:f>/s);
  await page.evaluate(() => window.Daftar.chooseDrawings(window.Asc.editor, []));
  assert.equal(await chosen(), 'B2');
  await write();
  await choose('H20');
  await use('chart', 'chart-0');
  await message('पहले वे सेल चुनें जिनकी संख्याओं का चार्ट बनाना है।');
  assert.deepEqual(await charts(), []);
});

test('charts that suit the numbers are shown as pictures', async () => {
  await write(COSTS);
  await choose('A1:C4');
  await use('chartsThatSuit');
  const pictures = page.locator('#menu [data-tool^="suits-"] img');
  assert.ok(await pictures.count() > 2);
  assert.ok(await pictures.evaluateAll((all) => all.every((one) => one.complete && one.naturalWidth > 100)), JSON.stringify(await pictures.evaluateAll((all) => all.map((one) => [one.complete, one.naturalWidth, one.src.length]))));
  await use('suits-1');
  assert.equal((await charts()).length, 1);
  await write();
  await inMenu('chartsThatSuit').tap({ force: true });
  await message('पहले वे सेल चुनें जिनकी संख्याओं का चार्ट बनाना है।');
});

// ---- links ----

test('a link to a page: made, changed and removed', async () => {
  await write();
  await choose('B2');
  await use('link');
  assert.ok(await isOff('linkMake'));
  await enter('linkText', 'हमारी साइट');
  await enter('linkAddress', 'example.com/a');
  await enter('linkTip', 'यहाँ छुएँ');
  await use('linkMake');
  assert.deepEqual(await links(), [{ cells: 'B2', address: 'https://example.com/a', place: undefined, tip: 'यहाँ छुएँ' }]);
  assert.deepEqual(await inFile(), { B2: 'हमारी साइट' });
  assert.match((await look('B2')).font, /<u[ />]/);
  await openMenu('insert');
  await use('link');
  assert.deepEqual([await valueOf('linkAddress'), await valueOf('linkText'), await valueOf('linkTip')], ['https://example.com/a', 'हमारी साइट', 'यहाँ छुएँ']);
  await enter('linkAddress', 'name@example.com');
  await use('linkMake');
  assert.equal((await links())[0].address, 'mailto:name@example.com');
  await openMenu('insert');
  await use('link', 'linkRemove');
  assert.deepEqual(await links(), []);
  assert.deepEqual(await inFile(), { B2: 'हमारी साइट' });
});

test('a number and a formula stay what they are when they become a link', async () => {
  await write({ A1: '12', A2: '=A1*2' });
  await choose('A2');
  await use('link');
  assert.equal(await inMenu('linkText').count(), 0);
  await enter('linkAddress', 'example.com');
  await use('linkMake');
  assert.deepEqual(await inFile(), { A1: 12, A2: '=A1*2' });
  assert.equal((await links())[0].cells, 'A2');
});

test('a link to a cell of another sheet, and to a name', async () => {
  await write({ A1: 'देखें', C3: '5' });
  await page.evaluate(() => {
    const { editor: api, Asc = window.Asc } = window.Asc;
    api.asc_addWorksheet('ख़र्च 2026');
    api.asc_showWorksheet(0);
  });
  await choose('A1');
  await openMenu('insert');
  await use('link', 'linkPlace');
  await use('place-1');
  await enter('linkCell', 'd4');
  await use('linkMake');
  assert.deepEqual((await links()).map(({ cells, place, address }) => [cells, place, address]), [['A1', '&apos;ख़र्च 2026&apos;!D4', undefined]]);
  await openMenu('insert');
  await use('link');
  assert.deepEqual([await valueOf('linkPlace'), await valueOf('linkCell'), await valueOf('linkAddress')], ['ख़र्च 2026', 'D4', '']);
  await enter('linkCell', 'कुछ');
  assert.ok(await isOff('linkMake'));
});

test('a shape becomes a link', async () => {
  await write();
  await use('shape', 'shape-star5');
  await openMenu('insert');
  await use('link');
  assert.equal(await inMenu('linkText').count(), 0);
  await enter('linkAddress', 'example.com');
  await use('linkMake');
  assert.match((await drawn())[0].xml, /<a:hlinkClick [^>]*r:id="/);
  assert.deepEqual(await links(), []);
});

// ---- signs and equations ----

test('an equation as it is written, a ready one, and one with empty boxes', async () => {
  await write();
  await use('equation');
  await enter('equationText', 'a^2+b^2=c^2');
  await use('equationMake');
  await phone.wait(300);
  const [equation] = await drawn();
  assert.match(equation.xml, /<m:oMath>.*<m:sSup>/s);
  await openMenu('insert');
  await use('equation', 'equation-circle');
  await phone.wait(300);
  assert.match((await drawn()).map(({ xml }) => xml).join(''), /π/);
  await write();
  await use('equation', 'structure-1000000');
  await phone.wait(300);
  assert.match((await drawn())[0].xml, /<m:f>/);
});

test('signs go into the cell, more than one', async () => {
  await write({ A1: 'दाम' });
  await choose('B2');
  await use('sign', 'sign-20b9', 'sign-2713');
  await page.evaluate(() => window.Asc.editor.asc_closeCellEditor(false));
  await phone.wait(200);
  assert.deepEqual(await inFile(), { A1: 'दाम', B2: '₹✓' });
});

test('nothing in the menu is without a test', async () => {
  const mine = /^(shape|chart|suits|equation|structure|sign|hidden|place|wordArt|palette|tableLook)-/, KNOWN = ['smartArt', 'asTable', 'newSlicer', 'pageWords', 'pivot', 'sparkline', 'hidden.space', 'hidden.hyphen', 'hidden.wide', 'hidden.joiner', 'hidden.nonJoiner'];
  await write(COSTS);
  assert.deepEqual((await untested('#menu')).filter((id) => !mine.test(id) && !KNOWN.includes(id)), []);
});
