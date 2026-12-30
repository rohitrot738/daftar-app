// The menu "home" of a sheet: letters, their place in the cell, and numbers. What it did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, choose as tapOffer, dialog, enter, fill, offers, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { cellAt, choose, chosen, inFile, isOff, isOn, look, pick, saved, undo, write as writeIn } from '../support/menu-cell.mjs';

oneEditor('cell');

const write = (values) => writeIn('home', values);
/** What the sheet shows in a cell. */
const shown = (cell) => page.evaluate((cell) => {
  const api = window.Asc.editor;
  api.asc_findCell(cell);
  return api.asc_getLocaleExample(api.asc_getCellInfo().asc_getXfs().asc_getNumFormat()).trim();
}, cell);
/** What a list of the menu shows beside each of its lines, by their ids. */
async function samples(id) {
  await use(id);
  const all = await page.locator('#menu .parts [data-tool]').evaluateAll((lines) => lines.map((line) => [line.dataset.tool, (line.querySelector('.value') ?? line).textContent.trim()]));
  await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  return Object.fromEntries(all);
}

// ---- clipboard ----

test('copy and paste bring formulas and looks, and a text comes without any look', async () => {
  await write({ A1: '5', B1: '=A1*2' });
  await use('bold');
  await choose('A1:B1');
  await use('copy');
  await choose('A3');
  await use('paste');
  await choose('A5');
  await use('pasteText');
  const { A3, B3, A5, B5 } = await inFile();
  assert.deepEqual([A3, B3, A5, B5], [5, '=A3*2', 5, 10]);
  assert.match((await look('A3')).font, /<b ?\/>/);
  assert.doesNotMatch((await look('A5')).font, /<b ?\/>/);
});

test('what is cut moves, and formulas follow it', async () => {
  await write({ A1: '5', B1: '=A1*2' });
  await use('cut');
  await choose('C4');
  await use('paste');
  assert.deepEqual(await inFile(), { C4: 5, B1: '=C4*2' });
});

test('all cells of the sheet are chosen at once', async () => {
  await write({ A1: '5', C3: '7' });
  await use('selectAll', 'bold');
  assert.equal(await isOn('bold'), true);
  for (const cell of ['A1', 'C3']) assert.match((await look(cell)).font, /<b ?\/>/);
});

// ---- letters ----

test('font, size, and how the letters stand, for whole cells', async () => {
  await write({ A1: 'राम\tश्याम' });
  await choose('A1:B1');
  assert.deepEqual([await valueOf('font'), await valueOf('size')], ['Calibri', '11']);
  await pick('font', 'font-Kokila');
  await enter('size', '15.5');
  await use('bold', 'italic', 'strike', 'high');
  assert.deepEqual([await valueOf('font'), await valueOf('size'), await isOn('bold'), await isOn('strike'), await isOn('high'), await isOn('low')], ['Kokila', '15.5', true, true, true, false]);
  for (const cell of ['A1', 'B1']) for (const part of [/<name val="Kokila"/, /<sz val="15.50*"/, /<b ?\/>/, /<i ?\/>/, /<strike ?\/>/, /<vertAlign val="superscript"/]) assert.match((await look(cell)).font, part);
  await use('low');
  assert.deepEqual([await isOn('high'), await isOn('low')], [false, true]);
  assert.match((await look('A1')).font, /<vertAlign val="subscript"/);
  await use('low', 'strike');
  assert.doesNotMatch((await look('A1')).font, /vertAlign|strike/);
});

test('only the chosen letters of an open cell change', async () => {
  await write({ A1: 'H2O 25' });
  await button('मेनू बंद करें').tap();
  await phone.doubleTap(...await cellAt('A1'));
  await phone.wait(200);
  const { x, y, height } = await page.locator('#ce-cursor').boundingBox();
  await phone.doubleTap(x - 6, y + height / 2);
  await phone.wait(200);
  await openMenu('home');
  await use('low');
  assert.equal(await isOn('low'), true);
  await button('मेनू बंद करें').tap();
  await button('ठीक है').tap();
  const runs = [...(await saved('sharedStrings')).matchAll(/<r>.*?<\/r>/gs)].map(([run]) => [run.match(/<t[^>]*>([^<]*)/)[1], /subscript/.test(run)]);
  assert.deepEqual(runs, [['H2O', true], [' 25', false]]);
});

test('one line, two lines, and lines as in accounts under the letters', async () => {
  await write({ A1: 'कुल' });
  for (const [id, xml] of [['double', /<u val="double"/], ['single', /<u ?\/>|<u val="single"/], ['doubleAccounting', /<u val="doubleAccounting"/], ['singleAccounting', /<u val="singleAccounting"/]]) {
    await pick('underlines', `under-${id}`);
    assert.match((await look('A1')).font, xml);
    assert.equal(await isOn('underline'), true);
  }
  await pick('underlines', 'under-none');
  assert.doesNotMatch((await look('A1')).font, /<u[ />]/);
});

test('two lines under the letters are seen as two', async () => {
  await write({ A1: 'mm' });
  await enter('size', '40');
  const lines = async () => {
    const box = await page.evaluate(() => window.Daftar.selection(window.Asc.editor).box);
    await choose('C1'); // the frame of a chosen cell lies over its lowest line
    const found = await countLines(box);
    await choose('A1');
    return found;
  };
  const countLines = (box) => page.evaluate(([left, above, , below]) => {
    const canvas = document.querySelector('#ws-canvas'), scale = canvas.width / canvas.clientWidth;
    const x = Math.round((left + 14) * scale), top = Math.round(above * scale), height = Math.round((below - above - 1) * scale);
    const { data } = canvas.getContext('2d').getImageData(x, top + (height >> 1), 1, height >> 1);
    const dark = Array.from({ length: height >> 1 }, (_, y) => data[y * 4] < 128 && data[y * 4 + 3] > 128);
    return dark.filter((is, y) => is && !dark[y - 1]).length;
  }, box);
  const none = await lines();
  await pick('underlines', 'under-single');
  assert.equal(await lines(), none + 1);
  await pick('underlines', 'under-double');
  assert.equal(await lines(), none + 2);
});

test('colours of the letters and of the cell, also by their code', async () => {
  await write({ A1: 'लाल' });
  await use('colour-FF0000', 'fill-FFFF00');
  assert.match((await look('A1')).font, /<color (rgb="FFFF0000"|indexed="2")/); // the converter has short names for some
  assert.match((await look('A1')).fill, /<fgColor (rgb="FFFFFF00"|indexed="5")/);
  await use('fillMore');
  await fill('fillCode', '#12ab34');
  assert.match((await look('A1')).fill, /<fgColor rgb="FF12AB34"/i);
  await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  await use('colourMore');
  await fill('colourCode', '#123456');
  assert.match((await look('A1')).font, /<color rgb="FF123456"/);
  await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  await use('fill-none', 'colour-auto');
  assert.doesNotMatch((await look('A1')).fill ?? '', /fgColor/);
});

test('capital and small letters', async () => {
  await write({ A1: 'hello big WORLD\t=UPPER("x")' });
  await choose('A1:B1');
  for (const [id, changed] of [['upper', 'HELLO BIG WORLD'], ['words', 'Hello Big World'], ['swap', 'hELLO bIG wORLD'], ['lower', 'hello big world'], ['sentence', 'Hello big world']]) {
    await use(id);
    assert.deepEqual(await inFile(), { A1: changed, B1: '=UPPER("x")' }, id);
  }
});

// ---- place ----

test('a text stands left, right, in the middle, above and below', async () => {
  await write({ A1: 'राम' });
  for (const [id, xml] of [['left', /horizontal="left"/], ['center', /horizontal="center"/], ['right', /horizontal="right"/], ['justify', /horizontal="justify"/]]) {
    await use(id);
    assert.equal(await isOn(id), true);
    assert.match((await look('A1')).align, xml);
  }
  await use('justify');
  assert.doesNotMatch((await look('A1')).align, /horizontal="(?!general)/);
  assert.equal(await isOn('placeBottom'), true);
  for (const [id, xml] of [['placeTop', /vertical="top"/], ['placeMiddle', /vertical="center"/]]) {
    await use(id);
    assert.deepEqual([await isOn(id), await isOn('placeBottom')], [true, false]);
    assert.match((await look('A1')).align, xml);
  }
  await use('placeBottom');
  assert.doesNotMatch((await look('A1')).align, /vertical="(top|center)"/);
  for (const [id, xml] of [['spread', /horizontal="distributed"/], ['across', /horizontal="centerContinuous"/], ['lines', /vertical="justify"/], ['linesSpread', /vertical="distributed"/]]) {
    await pick('places', `place-${id}`);
    assert.match((await look('A1')).align, xml);
  }
});

test('a text further in, turned, wrapped or made to fit', async () => {
  await write({ A1: 'एक लंबा नाम' });
  assert.equal(await valueOf('cellIndent'), '0');
  await enter('cellIndent', '2');
  assert.match((await look('A1')).align, /indent="2"/);
  await use('wrap');
  assert.match((await look('A1')).align, /wrapText="1"/);
  assert.equal(await isOff('shrink'), true); // Excel wraps or shrinks, not both
  await use('wrap', 'shrink');
  assert.deepEqual([await isOn('shrink'), await isOn('wrap')], [true, false]);
  assert.match((await look('A1')).align, /shrinkToFit="1"/);
  for (const [id, angle] of [['up', 45], ['down', 135], ['standing', 90], ['hanging', 180], ['stacked', 255]]) {
    await pick('turned', `turn-${id}`);
    assert.match((await look('A1')).align, new RegExp(`textRotation="${angle}"`), id);
  }
  await pick('turned', 'turn-none');
  assert.doesNotMatch((await look('A1')).align, /textRotation="[1-9]/);
  await enter('angle', '-30');
  assert.equal(await valueOf('angle'), '-30');
  assert.match((await look('A1')).align, /textRotation="120"/);
  await pick('readingOrder', 'reading-right');
  assert.match((await look('A1')).align, /readingOrder="2"/);
  await pick('readingOrder', 'reading-left');
  assert.match((await look('A1')).align, /readingOrder="1"/);
  await pick('readingOrder', 'reading-text');
  assert.doesNotMatch((await look('A1')).align, /readingOrder="[12]"/);
});

test('cells become one: in the middle, line by line, or as they are, and apart again', async () => {
  const joined = async () => [...(await saved()).matchAll(/<mergeCell ref="([^"]+)"/g)].map(([, ref]) => ref);
  await write({ A1: 'शीर्षक' });
  assert.equal(await isOff('joining'), true); // one cell alone
  await choose('A1:C2');
  await pick('joining', 'join-centre');
  assert.deepEqual([await joined(), (await look('A1')).align.match(/horizontal="(\w+)"/)[1]], [['A1:C2'], 'center']);
  await pick('joining', 'join-apart');
  assert.deepEqual(await joined(), []);
  await choose('A1:C2');
  await pick('joining', 'join-lines');
  assert.deepEqual(await joined(), ['A1:C1', 'A2:C2']);
  await undo();
  await choose('A1:C2');
  await pick('joining', 'join-all');
  assert.deepEqual(await joined(), ['A1:C2']);
});

test('before texts would go by joining, the app asks', async () => {
  await write({ A1: 'एक\tदो' });
  await choose('A1:B1');
  await use('joining', 'join-all');
  await dialog().waitFor();
  await button('रहने दें').tap();
  assert.deepEqual(await inFile(), { A1: 'एक', B1: 'दो' });
  await use('joining', 'join-all');
  await dialog().getByRole('button').first().tap();
  await dialog().waitFor({ state: 'detached' });
  await phone.wait(200);
  assert.deepEqual(await inFile(), { A1: 'एक' });
});

// ---- numbers ----

test('the usual ways to show a number, each with the number of this cell beside it', async () => {
  await write({ A1: '46017.5' });
  const all = await samples('format');
  assert.deepEqual(all, {
    general: '46017.5', number: '46017.50', money: '₹ 46,017.50', account: '₹ 46,017.50', date: '26-12-2025', longDate: '26 December 2025', time: '12:00:00', percent: '4601750.00%',
    fraction: '46017 1/2', scientific: '4.60E+04', text: '46017.5',
  });
  for (const [id, code] of [
    ['number', 2], ['percent', 10], ['scientific', 11], ['text', 49], ['fraction', 12], ['longDate', /^\[\$-F800\]/], ['time', /^\[\$-F400\]/], ['date', 'dd/mm/yyyy'], ['money', /₹|\[\$/], ['account', /^_.*_-?/], ['general', 0],
  ]) {
    await pick('format', id);
    const { format } = await look('A1');
    if (code instanceof RegExp) assert.match(String(format), code, id);
    else assert.equal(format, code, id);
  }
});

test('one digit more, one less, thousands apart, and percent', async () => {
  await write({ A1: '1234567.891' });
  await use('thousands');
  assert.equal(await shown('A1'), '12,34,567.89');
  assert.equal(await isOn('thousands'), true);
  await use('moreDigits');
  assert.equal(await shown('A1'), '12,34,567.891');
  await use('fewerDigits', 'fewerDigits', 'fewerDigits');
  assert.equal(await shown('A1'), '12,34,568');
  await use('thousands');
  assert.equal(await shown('A1'), '1234568');
  await write({ A1: '0.256' });
  await use('percent');
  assert.equal(await shown('A1'), '26%');
  assert.equal(await isOn('percent'), true);
});

test('money of other countries', async () => {
  await write({ A1: '1234.5' });
  await pick('currency', 'currency-dollar');
  assert.equal(await shown('A1'), '$1,234.50');
  await pick('currency', 'currency-euro');
  assert.match(await shown('A1'), /€/);
  await pick('currency', 'currency-rupee');
  assert.equal(await shown('A1'), '₹ 1,234.50');
});

test('dates and times in many ways, also with the months in Hindi', async () => {
  await write({ A1: '46017.75' });
  const all = Object.values(await samples('dates'));
  assert.ok(all.includes('26-12-2025') && all.includes('2025-12-26') && all.some((sample) => /26 दिसंबर 2025|26 दिसम्बर 2025/.test(sample)), String(all));
  assert.equal(new Set(all).size, all.length); // none twice
  await use('dates');
  await page.locator('#menu .parts [data-tool]', { hasText: '2025-12-26' }).first().tap();
  assert.equal(await shown('A1'), '2025-12-26');
  assert.match((await look('A1')).format, /yyyy/);
  const times = Object.values(await samples('times'));
  assert.ok(times.includes('18:00') && times.some((time) => /6:00 PM/i.test(time)), String(times));
});

test('fractions, and numbers below zero in red or in brackets', async () => {
  await write({ A1: '-1234.375' });
  assert.equal((await samples('fractions'))['fraction-5'].trim(), '-1234 3/8');
  await pick('negatives', 'negative-red');
  assert.match((await look('A1')).format, /\[Red\]/);
  await pick('negatives', 'negative-brackets');
  assert.match(await shown('A1'), /^\(1,234\.38\)/);
});

test('an own code, with what comes of it below', async () => {
  await write({ A1: '1234.5' });
  await fill('code', '0.0 किलो');
  assert.equal(await page.locator('#menu .note').last().innerText(), '1234.5 किलो');
  assert.equal(await shown('A1'), '1234.5');
  await use('useCode');
  assert.equal(await shown('A1'), '1234.5 किलो');
  assert.equal((await look('A1')).format, '0.0" किलो"');
  await fill('code', '0.0"किलो');
  assert.equal(await page.locator('#menu .note').last().innerText(), 'यह कोड पूरा नहीं है');
  assert.equal(await isOff('useCode'), true);
  assert.equal((await look('A1')).format, '0.0" किलो"');
  await choose('B1');
  assert.equal(await valueOf('code'), 'General');
});

test('the look of one cell is put on others', async () => {
  await write({ A1: 'पहला', A3: 'दूसरा' });
  await use('bold', 'fill-FFFF00', 'copyLook');
  assert.equal(await page.locator('#menu').isVisible(), false);
  const third = await cellAt('A3');
  await choose('B5');
  await phone.tap(...third);
  assert.equal((await offers())[0], 'रूप लगाएँ');
  await tapOffer('look');
  assert.match((await look('A3')).fill, /FFFFFF00|indexed="5"/);
  assert.match((await look('A3')).font, /<b ?\/>/);
  assert.equal(await chosen(), 'A3');
});

test('nothing in the menu is without a test', async () => {
  await write({ A1: 'राम' });
  const elsewhere = ['pasteAs', 'pasteOwn', 'cellBorders', 'clearCells', 'series', 'fillDown', 'fillRight', 'fillUp', 'fillLeft', 'cellStyle', 'asTable', 'rules', 'insertCells', 'cutCells', 'rowSizes', 'columnSizes', 'sheet', 'drawingsList']; // the other tests of sheets
  assert.deepEqual((await untested('#menu .parts')).filter((id) => !elsewhere.includes(id)), []);
});
