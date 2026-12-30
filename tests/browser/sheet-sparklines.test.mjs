// Little charts that stand in one cell each, and their own menu. What they do is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, enter, inMenu, message, oneEditor, openMenu, page, phone, untested, use, valueOf } from '../support/app.mjs';
import { boxOf, choose, file, fillIn, isOff, isOn, pick, pull, undo, write } from '../support/menu-cell.mjs';
import { attribute } from '../support/menu-word.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('cell');

const COSTS = { A1: 'माह\tजन\tफ़र\tमार्च\nकिराया\t5\t9\t-4\nबिजली\t7\t4\t6\nपानी\t2\t8\t3' };
const SPARK = 'x14:sparklineGroup', groupsIn = (xml) => xml.match(new RegExp(`<${SPARK}[ >].*?</${SPARK}>`, 'gs')) ?? [];
/** The groups of little charts in the file: {xml, cells: [numbers, place][], is(name)}. */
async function groups(sheet = 1) {
  return groupsIn(unzip(await file()).xml(`xl/worksheets/sheet${sheet}.xml`)).map((xml) => ({
    xml,
    cells: [...xml.matchAll(/<xm:f>([^<]*)<\/xm:f>\s*<xm:sqref>([^<]*)<\/xm:sqref>/g)].map(([, numbers, place]) => [numbers.replaceAll('$', ''), place]).sort(([, a], [, b]) => a.localeCompare(b)), // the engine puts them back in another order after an undo
    is: (name) => ['1', 'true'].includes(attribute(xml, SPARK, name) ?? '0'),
    has: (name) => attribute(xml, SPARK, name) ?? null,
    colour: (name) => attribute(xml, `x14:color${name}`, 'rgb')?.slice(-6).toUpperCase(),
  }));
}
const ROWS = [['Sheet1!B2:D2', 'E2'], ['Sheet1!B3:D3', 'E3'], ['Sheet1!B4:D4', 'E4']];
/** Three little charts beside their numbers, and their menu. */
async function sparklines(kind = 'line') {
  await write('insert', COSTS);
  await choose('B2:D4');
  await use('sparkline', `sparkType-${kind}`, 'sparkMake');
  await phone.wait(200);
  await choose('E2');
  await openMenu('sparklines');
}

test('they come beside the chosen numbers, one for each row', async () => {
  await write('insert', COSTS);
  await choose('B2:D4');
  await use('sparkline');
  assert.equal(await valueOf('sparkData'), 'B2:D4');
  assert.equal(await valueOf('sparkPlace'), 'E2:E4');
  await use('sparkMake');
  assert.equal(await page.locator('#menu').isVisible(), false);
  const [group, ...others] = await groups();
  assert.deepEqual(others, []);
  assert.deepEqual(group.cells, ROWS);
  assert.equal(group.has('type') ?? 'line', 'line');
  await undo();
  assert.deepEqual(await groups(), []);
});

for (const [kind, type] of [['column', 'column'], ['winLoss', 'stacked']]) test(`they can be of the kind ${kind}`, async () => {
  await sparklines(kind);
  assert.equal((await groups())[0].has('type'), type);
  assert.equal(await isOn(`sparkType-${kind}`), true);
  await use('sparkType-line');
  assert.equal((await groups())[0].has('type') ?? 'line', 'line');
});

test('cells and place can be typed: one for each column, or one for all', async () => {
  await write('insert', COSTS);
  await choose('G1');
  await use('sparkline');
  assert.equal(await valueOf('sparkData'), '');
  assert.equal(await valueOf('sparkPlace'), 'G1');
  assert.equal(await isOff('sparkMake'), true);
  await enter('sparkData', 'b2:d4');
  await enter('sparkPlace', 'B6:D6');
  await use('sparkMake');
  await write('insert', { ...COSTS });
  await choose('B2:D4');
  await use('sparkline');
  await enter('sparkData', 'B2:D2');
  await enter('sparkPlace', 'G9');
  await use('sparkMake');
  assert.deepEqual((await groups()).map(({ cells }) => cells), [[['Sheet1!B2:D2', 'G9']]]);
});

test('numbers and places that do not fit are refused, and the page stays', async () => {
  await write('insert', COSTS);
  await choose('B2:D4');
  await use('sparkline');
  for (const [place, says] of [['E2:F3', 'एक ही पंक्ति'], ['E2:E6', 'बराबर'], ['कुछ', 'नाम ऐसे लिखें'], ['Sheet9!E2:E4', 'नाम ऐसे लिखें']]) {
    await enter('sparkPlace', place);
    await use('sparkMake');
    await message(says);
    assert.equal(await inMenu('sparkMake').isVisible(), true, place);
  }
  await enter('sparkPlace', 'E2:E4');
  await use('sparkMake');
  assert.deepEqual((await groups())[0].cells, ROWS);
});

test('the numbers may be on another sheet, chosen with the finger', async () => {
  await write('insert', COSTS);
  await page.evaluate(() => { const { editor: api } = window.Asc; api.asc_addWorksheet('सार'); });
  await phone.wait(300);
  await choose('B2');
  await openMenu('insert');
  await use('sparkline');
  await inMenu('sparkData').getByRole('button', { name: 'शीट पर चुनें' }).tap();
  await page.getByRole('tab', { name: 'Sheet1' }).tap();
  await phone.wait(300);
  await pull([1, 1], [3, 1]);
  await inMenu('sparkData').getByRole('button', { name: 'शीट पर चुनें' }).tap();
  assert.equal(await valueOf('sparkData'), 'Sheet1!B2:D2');
  await use('sparkMake');
  assert.deepEqual((await groups(2)).map(({ cells }) => cells), [[['Sheet1!B2:D2', 'B2']]]);
});

test('their menu is there only where they are', async () => {
  await sparklines();
  await choose('A2');
  assert.equal(await page.locator('#menu [data-menu=sparklines]').count(), 0);
  await choose('E3');
  assert.equal(await page.locator('#menu [data-menu=sparklines]').count(), 1);
});

test('other numbers and another place, for all of them together', async () => {
  await sparklines();
  assert.equal(await valueOf('sparkNumbers'), 'B2:D4');
  assert.equal(await valueOf('sparkCells'), 'E2:E4');
  await enter('sparkNumbers', 'B2:C4');
  assert.deepEqual((await groups())[0].cells, ROWS.map(([numbers, place]) => [numbers.replace('D', 'C'), place]));
  await undo();
  assert.deepEqual((await groups())[0].cells, ROWS);
  await enter('sparkNumbers', 'B2:C3');
  await message('बराबर');
  assert.deepEqual((await groups())[0].cells, ROWS);
  await enter('sparkCells', 'F2:F4');
  assert.deepEqual((await groups())[0].cells, ROWS.map(([numbers, place]) => [numbers, place.replace('E', 'F')]));
  await undo();
  assert.deepEqual((await groups())[0].cells, ROWS);
});

test('other numbers for only one of them', async () => {
  await sparklines();
  await choose('E3');
  assert.equal(await valueOf('sparkHere'), 'B3:D3');
  await enter('sparkHere', 'B2:B4');
  assert.deepEqual((await groups())[0].cells, [ROWS[0], ['Sheet1!B2:B4', 'E3'], ROWS[2]]);
  assert.equal(await valueOf('sparkNumbers'), 'B2:D2,B2:B4,B4:D4');
  await enter('sparkHere', 'B2:C4');
  await message('बराबर');
  await undo();
  assert.deepEqual((await groups())[0].cells, ROWS);
});

const POINTS = { High: 'high', Low: 'low', First: 'first', Last: 'last', Negative: 'negative', Markers: 'markers' };
for (const [name, key] of Object.entries(POINTS)) test(`the points "${key}" can be shown, in their own colour`, async () => {
  await sparklines();
  await use('sparkPoints');
  assert.equal(await isOn(`spark${name}`), false);
  await use(`spark${name}`);
  const [group] = await groups();
  assert.deepEqual(Object.values(POINTS).filter((other) => group.is(other)), [key]);
  await use(`spark${name}Colour`, 'sparkPointColour-00B050');
  assert.equal((await groups())[0].colour(name), '00B050');
  await undo();
  await undo();
  assert.deepEqual(Object.values(POINTS).filter((other) => group.is(other)), [key]);
  assert.equal((await groups())[0].is(key), false);
});

test('only a line has points of its own and a width', async () => {
  await sparklines('column');
  assert.equal(await isOff('sparkWeight'), true);
  await use('sparkPoints');
  assert.equal(await isOff('sparkMarkers'), true);
  await back();
  await use('sparkType-line');
  assert.equal(await isOff('sparkWeight'), false);
});

test('a design, the colour and the width of the line', async () => {
  await sparklines();
  await use('sparkDesign', 'sparkDesign-14');
  const [designed] = await groups();
  assert.match(designed.xml, /<x14:colorSeries[^>]*theme="\d"/);
  assert.equal(await isOn('sparkDesign-14'), true);
  assert.equal(await inMenu('sparkDesign-14').locator('img').evaluate((image) => image.naturalWidth > 20), true);
  await back();
  await use('sparkColour', 'sparkColour-7030A0');
  assert.equal((await groups())[0].colour('Series'), '7030A0');
  await use('sparkColourMore');
  await enter('sparkColourCode', '#123456');
  assert.equal((await groups())[0].colour('Series'), '123456');
  await back();
  await back();
  await enter('sparkWeight', '2.25');
  assert.equal((await groups())[0].has('lineWeight'), '2.25');
});

test('the axis: shown, its smallest and its largest number, from right to left', async () => {
  await sparklines();
  await use('sparkAxis', 'sparkAxisShown');
  assert.equal((await groups())[0].is('displayXAxis'), true);
  await use('sparkFromRight');
  assert.equal((await groups())[0].is('rightToLeft'), true);
  for (const [id, type, number] of [['sparkLeast', 'minAxisType', 'manualMin'], ['sparkMost', 'maxAxisType', 'manualMax']]) {
    assert.equal(await inMenu(`${id}Number`).count(), 0);
    await use(id, `${id}-same`);
    assert.equal((await groups())[0].has(type), 'group');
    await use(id, `${id}-own`);
    await enter(`${id}Number`, '-2.5');
    const [group] = await groups();
    assert.equal(group.has(type), 'custom');
    assert.equal(group.has(number), '-2.5');
    await use(id, `${id}-each`);
    assert.equal((await groups())[0].has(type) ?? 'individual', 'individual');
  }
});

test('empty and hidden cells', async () => {
  await sparklines();
  await use('sparkAxis');
  for (const [id, is] of [['gap', 'gap'], ['line', 'span'], ['zero', 'zero']]) {
    await pick('sparkGaps', `sparkGaps-${id}`);
    assert.equal((await groups())[0].has('displayEmptyCellsAs') ?? 'zero', is);
  }
  await use('sparkHidden');
  assert.equal((await groups())[0].is('displayHidden'), true);
});

test('some of them apart from the others, and together again', async () => {
  await sparklines();
  await use('sparkDesign', 'sparkDesign-14');
  await back();
  await choose('E3');
  await use('sparkApart');
  assert.deepEqual((await groups()).map(({ cells }) => cells.map(([, place]) => place)), [['E2', 'E4'], ['E3']]);
  await use('sparkType-column');
  assert.deepEqual((await groups()).map((group) => group.has('type') ?? 'line'), ['line', 'column'], 'only this one is another one now');
  await choose('E2:E4');
  await use('sparkTogether');
  const [group, ...others] = await groups();
  assert.deepEqual(others, []);
  assert.deepEqual(group.cells, ROWS);
  assert.equal(group.has('type') ?? 'line', 'line', 'all are like the one with the frame');
  await undo();
  assert.equal((await groups()).length, 2);
  await undo();
  await undo();
  assert.deepEqual((await groups()).map(({ cells }) => cells), [ROWS]);
});

test('one of them goes, or the whole group', async () => {
  await sparklines();
  await choose('E3');
  await use('sparkRemove');
  assert.deepEqual((await groups())[0].cells, [ROWS[0], ROWS[2]]);
  assert.equal(await page.locator('#menu [data-menu=sparklines]').count(), 0);
  await undo();
  await choose('E3');
  await openMenu('sparklines');
  await use('sparkRemoveAll');
  assert.deepEqual(await groups(), []);
  await undo();
  assert.deepEqual((await groups())[0].cells, ROWS);
});

/** What the screen shows of a cell. */
async function seen(column, row) {
  const [left, top, right, bottom] = await boxOf(column, row);
  return (await page.screenshot({ clip: { x: left, y: top, width: right - left, height: bottom - top } })).toString('base64');
}

test('they follow their numbers', async () => {
  await sparklines('column');
  await choose('A8');
  const first = await seen(4, 1);
  await fillIn({ B2: '100' });
  await choose('A8');
  assert.notEqual(await seen(4, 1), first);
  await undo();
  await choose('A8');
  assert.equal(await seen(4, 1), first);
});

test('no frame stays around cells where they were', async () => {
  await write('insert', COSTS);
  await choose('A8');
  const empty = await seen(4, 2);
  await choose('B2:D4');
  await use('sparkline', 'sparkMake');
  await choose('E3');
  await openMenu('sparklines');
  await use('sparkRemove');
  await choose('A8');
  await choose('E2');
  await openMenu('sparklines');
  await use('sparkRemoveAll');
  await choose('A8');
  assert.equal(await seen(4, 2), empty);
});

test('every part of this menu has been tried', async () => {
  await sparklines();
  assert.deepEqual(await untested('#menu .parts'), []);
});
