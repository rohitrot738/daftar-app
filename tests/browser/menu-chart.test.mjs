// The menu "chart" of a document, which is there as long as a chart is chosen. What it does is read from the saved file:
// from the chart, and from the workbook in it that Word opens to change the numbers.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, enter, inMenu, message, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { attribute, file, isOff, isOn, near, number, partsOf, pick, saved, undo, write } from '../support/menu-word.mjs';
import { sizeOf } from '../support/picture.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('word');

/** A document with a chart of this type, which is chosen. The menu "chart" is open. */
async function chart(type = 0) {
  await write('insert', 'पाठ');
  await use('chart', `chart-${type}`);
  await phone.wait(300);
  await openMenu('chart');
}
/** Opens pages, one within the other, from the menu. */
async function openPage(...ids) {
  while (await page.locator('#menu').isVisible() && !await page.locator('[data-menu=chart]').isVisible()) await back();
  await openMenu('chart');
  await use(...ids);
}
/** A line to write in: what is typed counts when it is left. */
async function type(id, text) {
  await enter(id, text);
  await phone.wait(100);
}
const partNamed = async (pattern) => { const zip = unzip(await file()); return { zip, name: zip.names.find((name) => pattern.test(name)) }; };
/** The chart as it is saved. */
async function xml() {
  const { zip, name } = await partNamed(/^word\/charts\/chart\d+\.xml$/);
  return zip.xml(name);
}
const all = (xml, tag) => xml.match(new RegExp(`<${tag}[ >].*?</${tag}>`, 'gs')) ?? [];
const points = (xml) => Object.fromEntries([...xml.matchAll(/<c:pt idx="(\d+)"[^>]*><c:v>([^<]*)<\/c:v>/g)].map(([, idx, value]) => [idx, value]));
const list = (xml) => { const count = number(xml, 'c:ptCount', 'val'), its = points(xml); return Array.from({ length: count }, (_, i) => its[i] ?? null); };
/** Its series: {name, categories, values}, each as text. */
const series = (xml) => all(xml, 'c:ser').map((one) => ({
  name: list(all(one, 'c:tx')[0] ?? '')[0], categories: list((all(one, 'c:cat')[0] ?? all(one, 'c:xVal')[0]) ?? ''), values: list((all(one, 'c:val')[0] ?? all(one, 'c:yVal')[0])),
}));
/** The rows of the workbook in it, each cell as text. Missing ones are ''. */
async function book() {
  const { zip, name } = await partNamed(/^word\/embeddings\/.*\.xlsx$/), inner = unzip(zip.bytes(name));
  const texts = all(inner.xml('xl/sharedStrings.xml'), 'si').map((one) => [...one.matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map(([, text]) => text).join(''));
  const rows = [];
  for (const [, at, digits, rest] of inner.xml('xl/worksheets/sheet1.xml').matchAll(/<c r="([A-Z]+)(\d+)"([^/]*?(?:\/>|>.*?<\/c>))/gs)) {
    const value = rest.match(/<v>([^<]*)<\/v>/)?.[1], row = (rows[digits - 1] ??= []);
    if (value !== undefined) row[at.charCodeAt(0) - 65] = / t="s"/.test(rest) ? texts[value] : value;
  }
  return rows.map((row) => Array.from({ length: 1 + Math.max(...rows.map((one) => one.length)) - 1 }, (_, i) => row?.[i] ?? ''));
}
const axes = (xml, tag) => all(xml, tag);
/** The words of a title. */
const words = (xml) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(([, text]) => text).join('');
const titleOf = (xml) => xml.match(/<c:chart>\s*(<c:title>.*?<\/c:title>)/s)?.[1];
const cell = (row, column) => page.locator(`#menu [data-cell="${row}:${column}"]`);
/** Writes into a cell of the table: rows and columns as they are seen, from 0. */
async function writeCell(row, column, text) {
  await cell(row, column).tap();
  await cell(row, column).fill(text);
  await cell(row, column).blur();
  await phone.wait(150);
}
/** The chart as it is drawn: the address of a picture. */
const seen = () => page.evaluate(() => window.Daftar.drawingAsPicture(window.Asc.editor));
const lookOf = (xml) => xml.match(/<c:spPr.*?<\/c:spPr>/s)?.[0];

test('the menu is there while a chart is chosen, and it is the first to be seen then', async () => {
  await write('insert', 'पाठ');
  assert.equal(await page.locator('[data-menu=chart]').count(), 0);
  await use('chart', 'chart-0');
  await phone.wait(300);
  await tap('menu');
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'चार्ट');
  assert.equal(await page.locator('[data-menu=shape]').count(), 0);
  await write('home', 'पाठ');
  assert.equal(await page.locator('[data-menu=chart]').count(), 0);
});

// ---- the chart itself ----

test('it becomes another kind of chart with the same numbers', async () => {
  await chart();
  const before = series(await xml());
  assert.equal(await valueOf('chartType'), 'कॉलम');
  await pick('chartType', 'chart-7');
  assert.match(await xml(), /<c:lineChart>/);
  assert.deepEqual(series(await xml()), before);
  assert.equal(await valueOf('chartType'), 'लाइन');
  await use('chartType');
  assert.equal(await isOn('chart-7'), true);
  await use('chart-14');
  assert.match(await xml(), /<c:pieChart>/);
  await undo();
  assert.match(await xml(), /<c:lineChart>/);
});

test('a chart that needs other numbers says so', async () => {
  await chart();
  await pick('chartType', 'chart-26');
  await message('चार');
  assert.match(await xml(), /<c:barChart>/);
});

test('it gets one of the looks for its kind', async () => {
  await chart();
  const before = await xml();
  await use('chartStyle');
  assert.ok(await page.locator('#menu [data-tool^=chartStyle-] img').count() >= 8);
  await use('chartStyle-4');
  const after = await xml();
  assert.notEqual(after, before);
  assert.deepEqual(series(after), series(before));
  assert.equal(await isOn('chartStyle-4'), true);
  await undo();
  assert.equal(await isOn('chartStyle-1'), true);
});

test('its colours are those of the theme, in another order or in shades of one', async () => {
  await chart();
  const colours = async () => all(await xml(), 'c:ser').map((one) => lookOf(one).match(/<a:schemeClr\s+val="(\w+)"/)[1]);
  assert.deepEqual(await colours(), ['accent1', 'accent2', 'accent3']);
  await use('chartColours', 'palette-1');
  assert.deepEqual(await colours(), ['accent1', 'accent3', 'accent5']);
  await use('chartColours', 'palette-5');
  assert.deepEqual(await colours(), ['accent2', 'accent2', 'accent2']);
  const shades = all(await xml(), 'c:ser').map((one) => lookOf(one).match(/<a:lumMod\s+val="(\d+)"/)?.[1]);
  assert.equal(new Set(shades).size, 3);
  await undo();
  await undo();
  assert.deepEqual(await colours(), ['accent1', 'accent2', 'accent3']);
});

test('the lines of a chart and the slices of a pie get those colours, too', async () => {
  await chart(10);
  await use('chartColours', 'palette-1');
  assert.deepEqual(all(await xml(), 'c:ser').map((one) => lookOf(one).match(/<a:ln.*?<a:schemeClr\s+val="(\w+)"/s)[1]), ['accent1', 'accent3', 'accent5']);
  assert.deepEqual(all(await xml(), 'c:marker').filter((one) => one.includes('schemeClr')).map((one) => one.match(/<a:schemeClr\s+val="(\w+)"/)[1]), ['accent1', 'accent3', 'accent5']);
  await chart(14);
  await use('chartColours', 'palette-1');
  assert.deepEqual(all(await xml(), 'c:dPt').slice(0, 4).map((one) => lookOf(one).match(/<a:schemeClr\s+val="(\w+)"/)[1]), ['accent1', 'accent3', 'accent5', 'accent1']);
});

// ---- its numbers ----

test('a number, a category and the name of a series are changed in its table, in the chart and in the workbook in it', async () => {
  await chart();
  await openPage('chartData');
  assert.equal(await cell(1, 0).inputValue(), 'USA');
  assert.equal(await cell(0, 1).inputValue(), 'Gold');
  assert.equal(await cell(1, 1).inputValue(), '46');
  await writeCell(1, 1, '12.5');
  await writeCell(1, 0, 'भारत');
  await writeCell(0, 1, 'सोना');
  await writeCell(2, 2, '-3');
  await writeCell(3, 3, '');
  const [gold, silver, bronze] = series(await xml());
  assert.deepEqual([gold.name, gold.categories[0], gold.values[0], silver.categories[0], silver.values[1], bronze.values[2]], ['सोना', 'भारत', '12.5', 'भारत', '-3', null]);
  const rows = await book();
  assert.deepEqual(rows[0], ['', 'सोना', 'Silver', 'Bronze']);
  assert.deepEqual(rows[1], ['भारत', '12.5', '29', '29']);
  assert.equal(rows[2][2], '-3');
  assert.equal(rows[3][3], '');
  await undo();
  assert.equal(await cell(3, 3).inputValue(), series(await xml())[2].values[2]);
  assert.notEqual(await cell(3, 3).inputValue(), '');
  for (let i = 0; i < 4; i++) await undo();
  assert.equal(await cell(1, 0).inputValue(), 'USA');
  assert.deepEqual(series(await xml())[0].categories.slice(0, 2), ['USA', 'CHN']);
});

test('what is typed counts, whatever is touched next', async () => {
  await chart();
  await openPage('chartData');
  await cell(1, 1).tap();
  await cell(1, 1).fill('7');
  await page.keyboard.press('Enter');
  assert.equal(await cell(2, 1).evaluate((field) => field === document.activeElement), true);
  await cell(2, 1).fill('8');
  await use('rowAdd');
  await cell(4, 1).tap();
  await cell(4, 1).fill('9');
  await back();
  const [{ values }] = series(await xml());
  assert.deepEqual(values.slice(0, 2), ['7', '8']);
  assert.equal(values.length, 7);
  assert.equal(values[3], '9');
});

test('rows and series come and go', async () => {
  await chart();
  await openPage('chartData');
  await cell(1, 1).tap();
  await use('rowAdd');
  await writeCell(2, 0, 'नई पंक्ति');
  await writeCell(2, 1, '5');
  let now = series(await xml());
  assert.deepEqual(now[0].categories.slice(0, 3), ['USA', 'नई पंक्ति', 'CHN']);
  assert.deepEqual(now[0].values.slice(0, 3), ['46', '5', '38']);
  assert.equal(now[1].values[1], null);
  assert.equal(now[1].values.length, 7);
  await cell(1, 1).tap();
  await use('rowRemove');
  now = series(await xml());
  assert.deepEqual(now[0].categories.slice(0, 2), ['नई पंक्ति', 'CHN']);
  await cell(1, 1).tap();
  await use('seriesAdd');
  await writeCell(0, 2, 'चौथी');
  await writeCell(1, 2, '20');
  now = series(await xml());
  assert.deepEqual(now.map(({ name }) => name), ['Gold', 'चौथी', 'Silver', 'Bronze']);
  assert.equal(now[1].values[0], '20');
  assert.deepEqual((await book())[0], ['', 'Gold', 'चौथी', 'Silver', 'Bronze']);
  await cell(1, 3).tap();
  await use('seriesRemove');
  assert.deepEqual(series(await xml()).map(({ name }) => name), ['Gold', 'चौथी', 'Bronze']);
  await cell(1, 3).tap();
  await use('seriesLeft');
  assert.deepEqual(series(await xml()).map(({ name }) => name), ['Gold', 'Bronze', 'चौथी']);
  await cell(1, 1).tap();
  await use('seriesRight');
  assert.deepEqual(series(await xml()).map(({ name }) => name), ['Bronze', 'Gold', 'चौथी']);
});

test('the only row and the only series stay', async () => {
  await chart(14);
  await openPage('chartData');
  await cell(1, 1).tap();
  await inMenu('seriesRemove').tap({ force: true });
  await message('कम से कम एक कॉलम');
  for (let i = 0; i < 5; i++) {
    await cell(1, 1).tap();
    await use('rowRemove');
  }
  assert.equal(series(await xml())[0].values.length, 1);
  await cell(1, 1).tap();
  await inMenu('rowRemove').tap({ force: true });
  await message('कम से कम एक पंक्ति');
});

test('the rows become the series', async () => {
  await chart();
  const before = series(await xml());
  await openPage('chartData');
  await use('dataSwap');
  const after = series(await xml());
  assert.deepEqual(after.map(({ name }) => name), before[0].categories);
  assert.deepEqual(after[0].categories, ['Gold', 'Silver', 'Bronze']);
  assert.deepEqual(after[1].values, before.map(({ values }) => values[1]));
  const colours = all(await xml(), 'c:ser').map((one) => lookOf(one).match(/<a:schemeClr\s+val="(\w+)"/)[1]);
  assert.equal(new Set(colours).size, 6);
  await use('dataSwap');
  assert.deepEqual(series(await xml()), before);
});

test('a slice keeps its own colour when a row before it goes', async () => {
  await chart(14);
  await openPage('chartSeries', 'seriesPoints', 'point-2', 'partFill');
  await use('fillColour-FF0000');
  await openPage('chartData');
  await cell(1, 1).tap();
  await use('rowRemove');
  const red = all(await xml(), 'c:dPt').filter((one) => /ff0000/i.test(one));
  assert.equal(red.length, 1);
  assert.equal(number(red[0], 'c:idx', 'val'), 1);
});

test('the places of the points of a scatter chart are numbers', async () => {
  await chart(30);
  await openPage('chartData');
  await writeCell(1, 0, '2.5');
  assert.equal(series(await xml())[0].categories[0], '2.5');
  assert.match(await xml(), /<c:xVal>\s*<c:numRef>/);
  assert.equal(await cell(1, 0).getAttribute('type'), 'number');
});

test('names become places in a scatter chart when all of them are numbers', async () => {
  await chart();
  await pick('chartType', 'chart-30');
  await openPage('chartData');
  assert.equal(await cell(1, 0).getAttribute('type'), 'text');
  for (let row = 1; row < 7; row++) {
    assert.match(await xml(), /<c:xVal>\s*<c:strRef>/);
    await writeCell(row, 0, String(row * 10));
  }
  assert.match(await xml(), /<c:xVal>\s*<c:numRef>/);
  assert.deepEqual(series(await xml())[2].categories, ['10', '20', '30', '40', '50', '60']);
});

// ---- its title, its axes, what is beside them ----

test('it has a title above it, over it, or none', async () => {
  await chart();
  await use('chartTitle');
  await type('chartTitleText', 'बिक्री 🏠 2026');
  assert.equal(words(titleOf(await xml())), 'बिक्री 🏠 2026');
  assert.equal(await valueOf('chartTitleText'), 'बिक्री 🏠 2026'); // whoever changes it goes on from there
  assert.equal(number(titleOf(await xml()), 'c:overlay', 'val'), 0);
  await use('title-over');
  assert.equal(number(titleOf(await xml()), 'c:overlay', 'val'), 1);
  assert.equal(words(titleOf(await xml())), 'बिक्री 🏠 2026');
  await use('title-none');
  assert.equal(titleOf(await xml()), undefined);
  assert.equal(number(await xml(), 'c:autoTitleDeleted', 'val'), 1);
  await use('title-above');
  assert.ok(titleOf(await xml()));
  await back();
  assert.equal(await inMenu('chartTitle').isVisible(), true);
});

test('an axis has a title, lines behind the chart, and can be hidden', async () => {
  await chart();
  await use('chartAxes', 'axis-1');
  await type('axisTitle', 'रुपये');
  let [axis] = axes(await xml(), 'c:valAx');
  assert.equal(words(axis), 'रुपये');
  assert.equal(attribute(axis, 'a:bodyPr', 'rot'), '-5400000');
  await use('axisTurned');
  assert.equal(attribute(axes(await xml(), 'c:valAx')[0], 'a:bodyPr', 'rot'), '0');
  const had = axis.includes('<c:majorGridlines>');
  assert.equal(await isOn('axisMajor'), had);
  await use('axisMajor');
  assert.equal(axes(await xml(), 'c:valAx')[0].includes('<c:majorGridlines>'), !had);
  await use('axisMinor');
  assert.ok(axes(await xml(), 'c:valAx')[0].includes('<c:minorGridlines>'));
  await type('axisTitle', '');
  assert.doesNotMatch(axes(await xml(), 'c:valAx')[0], /<c:title>/);
  assert.equal(await isOn('axisShown'), true);
  await use('axisShown');
  assert.equal(number(axes(await xml(), 'c:valAx')[0], 'c:delete', 'val'), 1);
  await use('axisShown');
  assert.equal(number(axes(await xml(), 'c:valAx')[0], 'c:delete', 'val'), 0);
});

test('the numbers of an axis begin, end and go on as they are told', async () => {
  await chart();
  await use('chartAxes', 'axis-1');
  const axis = async () => axes(await xml(), 'c:valAx')[0];
  await type('axisLeast', '-10');
  await type('axisMost', '60');
  await type('axisStep', '20');
  assert.deepEqual([number(await axis(), 'c:min', 'val'), number(await axis(), 'c:max', 'val'), number(await axis(), 'c:majorUnit', 'val')], [-10, 60, 20]);
  await type('axisLeast', '');
  assert.equal(attribute(await axis(), 'c:min', 'val'), undefined);
  await use('axisLog');
  assert.equal(number(await axis(), 'c:logBase', 'val'), 10);
  await use('axisLog');
  assert.equal(attribute(await axis(), 'c:logBase', 'val'), undefined);
  await use('axisBackwards');
  assert.equal(attribute(await axis(), 'c:orientation', 'val'), 'maxMin');
  await pick('axisUnits', 'units-lakh');
  assert.equal(attribute(await axis(), 'c:builtInUnit', 'val'), 'hundredThousands');
  await pick('axisUnits', 'units-none');
  assert.equal(attribute(await axis(), 'c:builtInUnit', 'val'), undefined);
  await pick('axisFormat', 'format-rupees');
  assert.match(attribute(await axis(), 'c:numFmt', 'formatCode'), /\u20b9/);
  await pick('axisFormat', 'format-source');
  assert.equal(attribute(await axis(), 'c:numFmt', 'sourceLinked'), '1');
  await pick('axisLabels', 'labels-low');
  assert.equal(attribute(await axis(), 'c:tickLblPos', 'val'), 'low');
  await pick('axisTicks', 'ticks-out');
  assert.equal(attribute(await axis(), 'c:majorTickMark', 'val'), 'out');
});

test('what the end of an axis cannot be is not taken', async () => {
  await chart();
  await use('chartAxes', 'axis-1');
  await type('axisMost', '40');
  await type('axisLeast', '50');
  await message('छोटी होनी चाहिए');
  assert.equal(await valueOf('axisLeast'), '');
  assert.equal(attribute(axes(await xml(), 'c:valAx')[0], 'c:min', 'val'), undefined);
});

test('the legend stands on every side, over the chart, or is not there', async () => {
  await chart();
  const place = async () => { const [legend] = all(await xml(), 'c:legend'); return legend ? [attribute(legend, 'c:legendPos', 'val'), number(legend, 'c:overlay', 'val')] : null; };
  await pick('chartLegend', 'legend-right');
  assert.deepEqual(await place(), ['r', 0]);
  await pick('chartLegend', 'legend-top');
  assert.deepEqual(await place(), ['t', 0]);
  await pick('chartLegend', 'legend-overRight');
  assert.deepEqual(await place(), ['r', 1]);
  await pick('chartLegend', 'legend-none');
  assert.equal(await place(), null);
  assert.equal(await valueOf('chartLegend'), 'नहीं');
  await pick('chartLegend', 'legend-bottom');
  assert.deepEqual(await place(), ['b', 0]);
});

test('the numbers are written beside the bars, in the order that the format of the file has', async () => {
  await chart();
  await use('chartLabels', 'labelsShown');
  const labels = async () => all(await xml(), 'c:dLbls').at(0);
  assert.equal(number(await labels(), 'c:showVal', 'val'), 1);
  await use('labelSeries');
  await use('labelCategory');
  await pick('labelPlace', 'place-inEnd');
  await use('separator-line');
  const now = await labels();
  assert.deepEqual([number(now, 'c:showSerName', 'val'), number(now, 'c:showCatName', 'val'), attribute(now, 'c:dLblPos', 'val')], [1, 1, 'inEnd']);
  assert.match(now, /<c:separator[^>]*>(\n|&#xA;)<\/c:separator>/);
  const order = [...now.matchAll(/<c:(spPr|txPr|dLblPos|showLegendKey|showVal|showCatName|showSerName|showPercent|showBubbleSize|separator)[ >]/g)].map(([, tag]) => tag);
  assert.deepEqual(order, ['spPr', 'txPr', 'dLblPos', 'showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'separator']);
  await use('labelValue');
  assert.equal(number(await labels(), 'c:showVal', 'val'), 0);
  await use('labelsShown');
  assert.equal(await isOn('labelsShown'), false);
  assert.doesNotMatch(await xml(), /<c:show(Val|SerName|CatName) val="1"/);
});

test('the slices of a pie say how large their part is', async () => {
  await chart(14);
  await use('chartLabels', 'labelsShown', 'labelPercent');
  assert.equal(number(all(await xml(), 'c:dLbls')[0], 'c:showPercent', 'val'), 1);
});

test('the numbers stand in a table beneath the chart', async () => {
  await chart();
  await use('chartTable', 'tableShown');
  assert.equal(number(all(await xml(), 'c:dTable')[0], 'c:showKeys', 'val'), 1);
  assert.match(await page.locator('#menu .note').innerText(), /Word या Excel में दिखती है/); // the engine does not draw it
  await use('tableKeys');
  assert.equal(number(all(await xml(), 'c:dTable')[0], 'c:showKeys', 'val'), 0);
  await use('tableShown');
  assert.equal(await isOff('tableKeys'), true);
  await back();
  assert.doesNotMatch(await xml(), /<c:dTable>/);
  await pick('chartType', 'chart-14');
  assert.equal(await isOff('chartTable'), true);
});

test('a line shows where the numbers go to', async () => {
  await chart();
  await use('chartTrend');
  await pick('trendKind', 'trend-line');
  const lines = async () => all(await xml(), 'c:trendline');
  assert.equal((await lines()).length, 3);
  assert.equal(attribute((await lines())[0], 'c:trendlineType', 'val'), 'linear');
  await enter('trendForward', '2');
  await enter('trendBackward', '0.5');
  await use('trendEquation');
  await use('trendSquare');
  const [one] = await lines();
  assert.deepEqual(['forward', 'backward', 'dispEq', 'dispRSqr'].map((name) => number(one, `c:${name}`, 'val')), [2, 0.5, 1, 1]);
  await pick('trendKind', 'trend-poly');
  await enter('trendOrder', '3');
  assert.equal(number((await lines())[0], 'c:order', 'val'), 3);
  await pick('trendKind', 'trend-average');
  await enter('trendPeriod', '4');
  assert.equal(number((await lines())[0], 'c:period', 'val'), 4);
  await pick('trendKind', 'trend-none');
  assert.equal((await lines()).length, 0);
  await openPage('chartSeries', 'series-1', 'chartTrend');
  await pick('trendKind', 'trend-exp');
  assert.equal((await lines()).length, 1);
  assert.equal(all(await xml(), 'c:ser').findIndex((one) => one.includes('<c:trendline>')), 1);
});

test('bars show how much a number may be wrong', async () => {
  await chart();
  await use('chartErrors');
  const bars = async () => all(await xml(), 'c:errBars');
  await pick('errorKind', 'error-percent');
  assert.equal((await bars()).length, 3);
  assert.equal(attribute((await bars())[0], 'c:errValType', 'val'), 'percentage');
  assert.equal(await valueOf('errorValue'), '5');
  await enter('errorValue', '12');
  assert.equal(number((await bars())[0], 'c:val', 'val'), 12);
  await pick('errorKind', 'error-standard');
  assert.equal(attribute((await bars())[0], 'c:errValType', 'val'), 'stdErr');
  await pick('errorKind', 'error-none');
  assert.equal((await bars()).length, 0);
});

test('bars are wider or narrower, and lie over each other', async () => {
  await chart();
  await use('chartForm');
  await enter('barGap', '40');
  await enter('barOverlap', '25');
  assert.deepEqual([number(await xml(), 'c:gapWidth', 'val'), number(await xml(), 'c:overlap', 'val')], [40, 25]);
});

test('lines have bars between them, and lines down to the axis', async () => {
  await chart(7);
  await use('chartForm', 'barsBetween', 'dropLines', 'highLow');
  assert.match(await xml(), /<c:upDownBars>/);
  assert.match(await xml(), /<c:dropLines>/);
  assert.match(await xml(), /<c:hiLowLines>/);
  await use('barsBetween', 'dropLines', 'highLow');
  assert.doesNotMatch(await xml(), /<c:(upDownBars|dropLines|hiLowLines)>/);
});

test('each of these lines and bars is drawn', async () => {
  for (const [type, ids] of [[7, ['barsBetween', 'dropLines', 'highLow']], [22, ['dropLines']]]) {
    await chart(type);
    await use('chartForm');
    for (const id of ids) {
      const without = await seen();
      await use(id);
      assert.notEqual(await seen(), without, `${id} is not seen`);
      await undo();
      assert.equal(await seen(), without, `${id} is still seen`);
    }
  }
});

test('a ring has a hole and is turned, and a slice comes out of it', async () => {
  await chart(25);
  await use('chartForm');
  await enter('ringHole', '70');
  await enter('pieTurn', '90');
  assert.deepEqual([number(await xml(), 'c:holeSize', 'val'), number(await xml(), 'c:firstSliceAng', 'val')], [70, 90]);
  await openPage('chartSeries');
  await enter('seriesApart', '20');
  assert.equal(number(await xml(), 'c:explosion', 'val'), 20);
});

test('a chart in space is turned', async () => {
  await chart(3);
  await use('chartForm');
  await enter('viewX', '30');
  await enter('viewY', '40');
  const [view] = all(await xml(), 'c:view3D');
  assert.deepEqual([number(view, 'c:rotX', 'val'), number(view, 'c:rotY', 'val')], [30, 40]);
  const straight = await isOn('viewStraight');
  await use('viewStraight');
  assert.equal(number(all(await xml(), 'c:view3D')[0], 'c:rAngAx', 'val'), straight ? 0 : 1);
});

test('a chart without more to set says so', async () => {
  await chart(42);
  assert.equal(await isOff('chartForm'), true);
  await inMenu('chartForm').tap({ force: true });
  await message('और कुछ नहीं');
});

test('colours and lines that were given by hand stay when it becomes another kind of chart', async () => {
  await chart();
  await page.evaluate(() => {
    const { Asc, Daftar } = window;
    for (const [name, red] of [['area', 201], ['plot', 202], ['series:1', 203], ['title', 204]]) {
      const colour = new Asc.asc_CColor(), look = new Asc.asc_CFillSolid(), fill = new Asc.asc_CShapeFill();
      colour.put_type(Asc.c_oAscColor.COLOR_TYPE_SRGB); colour.put_r(red); colour.put_g(16); colour.put_b(16);
      look.put_color(colour); fill.put_type(Asc.c_oAscFill.FILL_TYPE_SOLID); fill.put_fill(look);
      Daftar.changeChartPart(Asc.editor, name, { fill });
    }
  });
  await phone.wait(100);
  for (const type of ['chart-3', 'chart-16', 'chart-22', 'chart-0']) {
    await pick('chartType', type);
    const now = await xml();
    for (const colour of ['C91010', 'CA1010', 'CB1010', 'CC1010']) assert.match(now, new RegExp(`srgbClr\\s+val="${colour}"`, 'i'), `${colour} is gone in ${type}`);
  }
});

// ---- the looks of its parts ----

test('the ground, the plot and each series have a fill and a line of their own', async () => {
  await chart();
  await openPage('look-area', 'partFill');
  await pick('fillKind', 'fill-colour');
  await use('fillColour-FF0000');
  await enter('fillFaint', '40');
  const ground = (await xml()).match(/<\/c:chart>\s*(<c:spPr.*?<\/c:spPr>)/s)[1];
  assert.match(ground, /<a:srgbClr\s+val="ff0000".*?<a:alpha\s+val="60000"/is);
  await back();
  await use('partLine');
  if (!await isOn('lineShown')) await use('lineShown');
  await enter('lineSize', '3');
  near(number((await xml()).match(/<\/c:chart>\s*(<c:spPr.*?<\/c:spPr>)/s)[1], 'a:ln', 'w'), 3 * 12700, 100);
  await openPage('look-plot', 'partFill');
  await pick('fillKind', 'fill-gradient');
  assert.match((await xml()).match(/(<c:spPr(?:(?!<c:spPr).)*?<\/c:spPr>)\s*<\/c:plotArea>/s)[1], /<a:gradFill/);
  await openPage('chartSeries', 'series-1', 'partFill');
  await use('fillColour-0070C0');
  const looks = all(await xml(), 'c:ser').map(lookOf);
  assert.match(looks[1], /0070c0/i);
  assert.doesNotMatch(looks[0], /0070c0/i);
  await openPage('chartSeries', 'series-1', 'partLine');
  await use('lineShown', 'lineColour-FF0000');
  assert.match(lookOf(all(await xml(), 'c:ser')[1]), /<a:ln.*ff0000/is);
});

test('the title and the legend stand on a ground of their own', async () => {
  await chart();
  await openPage('look-title', 'partFill');
  await pick('fillKind', 'fill-colour');
  assert.match(lookOf(titleOf(await xml())), /<\/a:prstGeom>\s*<a:solidFill>/);
  await openPage('look-legend', 'partFill');
  await pick('fillKind', 'fill-colour');
  assert.match(lookOf(all(await xml(), 'c:legend')[0]), /<\/a:prstGeom>\s*<a:solidFill>/);
  await openPage();
  await pick('chartLegend', 'legend-none');
  assert.equal(await isOff('look-legend'), true);
});

test('one bar has another colour than the rest of its series', async () => {
  await chart();
  await openPage('chartSeries', 'series-0', 'seriesPoints', 'point-1', 'partFill');
  await use('fillColour-FF0000');
  const [first] = all(await xml(), 'c:ser'), points = all(first, 'c:dPt');
  assert.equal(points.length, 1);
  assert.equal(number(points[0], 'c:idx', 'val'), 1);
  assert.match(points[0], /ff0000/i);
});

test('a series becomes a line with an axis of its own', async () => {
  await chart();
  await openPage('chartSeries', 'series-2');
  await pick('seriesType', 'chart-7');
  assert.match(await xml(), /<c:barChart>.*<c:lineChart>/s);
  assert.equal(all(await xml(), 'c:valAx').length, 1);
  await use('seriesSecond');
  assert.equal(all(await xml(), 'c:valAx').length, 2);
  await use('seriesSecond');
  assert.equal(all(await xml(), 'c:valAx').length, 1);
});

test('a line is round, and its points have a form and a size', async () => {
  await chart(10);
  await openPage('chartSeries', 'series-0', 'seriesSmooth');
  const first = async () => all(await xml(), 'c:ser')[0];
  assert.equal(number(await first(), 'c:smooth', 'val'), 1);
  await use('points-diamond');
  await enter('pointSize', '12');
  assert.deepEqual([attribute(await first(), 'c:symbol', 'val'), number(await first(), 'c:size', 'val')], ['diamond', 12]);
  await use('points-none');
  assert.equal(attribute(await first(), 'c:symbol', 'val'), 'none');
  assert.equal(await isOff('pointSize'), true);
});

// ---- what it shares with pictures and shapes ----

test('it has a size and a place like a picture', async () => {
  await chart();
  await enter('drawingWidth', '8');
  near(number(await saved(), 'wp:extent', 'cx') / 360000, 8, 0.02);
  await pick('drawingWrap', 'wrap-square');
  assert.match(await saved(), /<wp:anchor/);
  await use('drawingWords');
  await enter('wordsTitle', 'बिक्री');
  await use('wordsMake');
  assert.equal(attribute(await saved(), 'wp:docPr', 'title'), 'बिक्री');
});

test('it is kept as a picture', async () => {
  await chart();
  await use('drawingSave');
  await phone.wait(300);
  const kept = Object.entries(await phone.files()).find(([name]) => /\.png$/.test(name));
  assert.ok(kept, 'there is no picture');
  const [width, height] = await sizeOf(page, kept[1]);
  assert.ok(width > 1500, `it is ${width} × ${height}`); // sharp when it is printed as large as it is here
  near(width / height, 152 / 89, 0.05);
});

test('its table shows the first rows of many, and the rest when asked', async () => {
  await chart(7);
  await openPage('chartData');
  await page.evaluate(() => { for (let i = 0; i < 130; i++) window.Daftar.changeChartData(window.Asc.editor, 'addRow', 5); });
  await phone.wait(300);
  assert.equal(await page.locator('#menu [data-cell$=":0"]').count(), 100);
  await use('rowsMore');
  assert.equal(await page.locator('#menu [data-cell$=":0"]').count(), 136);
});

test('all that is changed is seen at once, and gone from sight when it is undone', async () => {
  const CHANGES = {
    0: [
      { title: { text: 'नया' } }, { title: { overlay: true } }, { title: null }, { labels: { value: true, series: true, category: false, percent: false, separator: ', ' } }, { legend: 0 }, { legend: 3 }, { legend: 5 },
      ...[{ shown: false }, { title: 'धुरी' }, { major: false }, { minor: true }, { least: 10 }, { most: 80 }, { step: 20 }, { log: 10 }, { backwards: true }, { units: 3 }, { labels: 0 }, { ticks: 3 }, { format: '0.00' }].map((now) => ({ axis: { index: 1, ...now } })),
      ...[{ shown: false }, { title: 'धुरी' }, { major: true }, { backwards: true }, { ticks: 3 }].map((now) => ({ axis: { index: 0, ...now } })),
      { trend: { series: null, now: { kind: 1 } } }, { trend: { series: 1, now: { kind: 1, forward: 2, equation: true } } }, { errors: { series: null, now: { kind: 2, value: 20 } } }, { gap: 20 }, { overlap: 50 }, { kind: { series: 1, now: 7 } }, { second: { series: 0, now: true } },
    ],
    10: [{ smooth: { series: 0, now: true } }, { points: { series: 0, now: { symbol: 9 } } }, { points: { series: 0, now: { size: 20 } } }, { points: { series: 1, now: { symbol: 4 } } }, { barsBetween: true }],
    14: [{ turn: 90 }, { apart: { series: 0, now: 30 } }, { labels: { value: false, series: false, category: true, percent: true, separator: '\n' } }],
    25: [{ hole: 20 }], 3: [{ view: { x: 60 } }, { view: { y: 60 } }, { gap: 20 }],
  };
  const DATA = [['value', [0, 1, 99]], ['value', [0, 1, null]], ['name', [1, 'नाम']], ['category', [0, 'नाम']], ['addRow', 2], ['removeRow', 2], ['addSeries', [0, 'नाम']], ['removeSeries', 1], ['moveSeries', [0, 1]], ['swap']];
  const problems = [];
  for (const [type, changes] of Object.entries(CHANGES)) {
    await chart(type);
    const steps = [...changes.map((change) => ['changeChart', change]), ...(type === '0' ? [...DATA.map((change) => ['changeChartData', ...change]), ['paintChart', 1], ['changeChartStyle', 5], ['changeChartType', 14]] : [])];
    for (const [name, ...values] of steps) {
      const before = await seen();
      await page.evaluate(([name, values]) => { window.Daftar[name](window.Asc.editor, ...values); }, [name, values]);
      await phone.wait(30);
      if (await seen() === before) problems.push(`${name} ${JSON.stringify(values)} is not seen`);
      await undo();
      if (await seen() !== before) problems.push(`${name} ${JSON.stringify(values)} is still seen after it is undone`);
    }
  }
  assert.deepEqual(problems, []);
});

test('the picture of it that is kept is as in print, also in the phone view', async () => {
  await chart();
  const inView = (isPhone) => page.evaluate((isPhone) => window.Daftar.setPhoneView(window.Asc.editor, isPhone), isPhone);
  const compare = (one, other) => page.evaluate(async (all) => {
    const [a, b] = await Promise.all(all.map(async (url) => {
      const image = new Image();
      image.src = url;
      await image.decode();
      const paper = new OffscreenCanvas(456, 267).getContext('2d');
      paper.drawImage(image, 0, 0, 456, 267);
      return paper.getImageData(0, 0, 456, 267).data;
    }));
    return a.reduce((sum, value, i) => sum + Math.abs(value - b[i]), 0) / a.length;
  }, [one, other]);
  const small = await seen();
  await inView(false);
  await phone.wait(300);
  const large = await seen();
  await inView(true);
  const difference = await compare(small, large);
  assert.ok(difference < 1.5, `they differ by ${difference}`);
});

test('every part of it has a name and is large enough for a finger', async () => {
  await chart();
  await openPage('chartData');
  const problems = await page.locator('#menu :is(button, input)').evaluateAll((parts) => parts.flatMap((part) => {
    const { width, height } = part.getBoundingClientRect(), name = part.ariaLabel || part.innerText;
    return [...(name?.trim() ? [] : [`${part.outerHTML.slice(0, 80)} has no name`]), ...(width < 44 || height < 44 ? [`${name} is ${width} × ${height}`] : [])];
  }));
  assert.deepEqual(problems, []);
  assert.equal(await cell(1, 1).getAttribute('aria-label'), 'Gold, USA');
  assert.ok((await partsOf()).length);
  assert.equal(await button('पहले जैसा करें').isVisible(), true);
});

test('every part that only a chart has is tested here', async () => {
  await chart();
  const LIKE_A_PICTURE = ['drawingHeight', 'keepsRatio', 'drawingWhere', 'toFront', 'forward', 'backward', 'toBack', 'drawingsList', 'group', 'ungroup', 'mergeShapes', 'alignLeft', 'alignCentre', 'alignRight', 'alignTop', 'alignMiddle', 'alignBottom', 'evenAcross', 'evenDown'];
  assert.deepEqual((await untested('#menu')).filter((id) => !LIKE_A_PICTURE.includes(id)), []);
});
