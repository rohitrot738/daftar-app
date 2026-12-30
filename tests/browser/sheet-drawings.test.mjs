// The menus "picture", "shape" and "chart" of a sheet, there as long as one is chosen. They are those of a document, but the engine keeps and changes drawings of a sheet
// in another way: so each of its functions is used here once. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, enter, inMenu, message, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { choose, choosePhoto, drawn, file, fillIn, inFile, isOff, isOn, pick, undo, write } from '../support/menu-cell.mjs';
import { listsDrawings } from '../support/drawings-list.mjs';
import { mergesShapes } from '../support/merge.mjs';
import { attribute, chosenBox, near, number } from '../support/menu-word.mjs';
import { sizeOf } from '../support/picture.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('cell');

const EMU = 36000; // in a mm
const COSTS = { A1: 'माह\tख़र्च\tबचत\nजन\t5\t9\nफ़र\t7\t4\nमार्च\t6\t8' };

async function picture() {
  await write('insert');
  await choosePhoto(() => use('picture'));
  await openMenu('picture');
}
/** A sheet with shapes, of which the last is chosen. The menu "shape" is open. */
async function shapes(...presets) {
  await write('insert');
  for (const [i, preset] of presets.entries()) {
    if (i) await openMenu('insert');
    await use('shape', `shape-${preset}`);
    await phone.wait(200);
  }
  await openMenu('shape');
}
/** The same with a box with these words in it, all of them chosen. */
async function box(text) {
  await write('insert');
  await use('textBox');
  await phone.type(text);
  await page.evaluate(() => window.Asc.editor.asc_EditSelectAll());
  await openMenu('shape');
}
async function chart(type = 0) {
  await write('insert', COSTS);
  await choose('A1:C4');
  await use('chart', `chart-${type}`);
  await phone.wait(200);
  await openMenu('chart');
}
const xmlOf = async () => (await drawn()).map(({ xml }) => xml).join('\n');
const chartXml = async () => { const { names, xml } = unzip(await file()); return xml(names.find((name) => /^xl\/charts\/chart\d+\.xml$/.test(name))); };
const all = (xml, tag) => xml.match(new RegExp(`<${tag}[ >].*?</${tag}>`, 'gs')) ?? [];
/** What the list of drawings shows, from the lowest: [[kind, is it chosen?]]. */
const listed = () => page.evaluate(() => window.Daftar.drawings(window.Asc.editor).map(({ kind, isChosen }) => [kind, isChosen]));

test('the menu of what is chosen comes first, and goes when a cell is chosen', async () => {
  for (const [name, make] of Object.entries({ तस्वीर: picture, आकृति: () => shapes('star5'), चार्ट: chart })) {
    await make();
    await page.locator('#menu').getByRole('button', { name: 'मेनू बंद करें' }).tap();
    await tap('menu');
    assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), name);
    await page.evaluate(() => window.Daftar.chooseDrawings(window.Asc.editor, []));
    await phone.wait(100);
    for (const menu of ['picture', 'shape', 'chart']) assert.equal(await page.locator(`[data-menu=${menu}]`).count(), 0, `${name} ${menu}`);
  }
});

test('a finger on a shape chooses it, a finger on a cell the cell', async () => {
  await shapes('rect');
  await page.locator('#menu').getByRole('button', { name: 'मेनू बंद करें' }).tap();
  await phone.wait(200);
  const [left, top, right, bottom] = await chosenBox(), holder = await page.locator('#holder').boundingBox();
  await page.touchscreen.tap(holder.x + 60, holder.y + holder.height - 40);
  await phone.wait(300);
  assert.deepEqual(await listed(), [['shape', false]]);
  await page.touchscreen.tap((left + right) / 2, (top + bottom) / 2);
  await phone.wait(300);
  assert.deepEqual(await listed(), [['shape', true]]);
  await openMenu('shape');
});

// ---- the picture ----

test('another picture comes in its place, and it gets its own size', async () => {
  await picture();
  const [{ width }] = await drawn();
  await choosePhoto(() => use('pictureOther'), 100, 100);
  const zip = unzip(await file()), names = zip.names.filter((name) => name.startsWith('xl/media/'));
  assert.equal(names.length, 1, String(names));
  assert.deepEqual(await sizeOf(page, zip.bytes(names[0])), [100, 100]);
  near((await drawn())[0].width, width, 0.2);
  await use('pictureOwnSize');
  near((await drawn())[0].width, 100 * 25.4 / 96, 0.3);
});

test('it lets the sheet shine through, is cut to a shape, and is fitted into its frame', async () => {
  await picture();
  await enter('pictureFaint', '40');
  assert.equal(number(await xmlOf(), 'a:alphaModFix', 'amt'), 60000);
  await use('pictureCrop', 'pictureShape', 'preset-ellipse');
  assert.equal((await drawn())[0].preset, 'ellipse');
  await openMenuAgain('picture');
  if (await isOn('keepsRatio')) await use('keepsRatio');
  await enter('drawingWidth', '3');
  await enter('drawingHeight', '4');
  await use('pictureCrop', 'cropFill', 'cropEnd');
  assert.ok(number(await xmlOf(), 'a:srcRect', 'l') > 10000);
});

test('it is cut with the finger', async () => {
  await picture();
  await use('pictureCrop', 'cropByHand');
  await message('किनारे');
  await phone.wait(300);
  const [left, top, right, y] = await chosenBox(), x = (left + right) / 2;
  await phone.drag([[x, y]], [[x, y - (y - top) / 4]], [[x, y - (y - top) / 2]], 100);
  await openMenu('picture');
  await use('pictureCrop', 'cropEnd');
  near(number(await xmlOf(), 'a:srcRect', 'b') / 1000, 50, 12);
  await use('cropBack');
  assert.equal(attribute(await xmlOf(), 'a:srcRect', 'b') ?? '0', '0');
});

test('a line and a shadow go around it, it is turned and mirrored', async () => {
  await picture();
  await use('drawingLine', 'lineShown');
  await pick('lineKind', 'line-dash');
  await use('lineColour-FF0000');
  await enter('lineSize', '3');
  await back();
  const line = (await xmlOf()).match(/<a:ln .*?<\/a:ln>/s)[0];
  assert.equal(number(line, 'a:ln', 'w'), 3 * 12700);
  assert.match(line, /val="ff0000"/i);
  assert.match(line, /<a:prstDash val="dash"/);
  await use('drawingShadow');
  await use('shadow-tl');
  assert.equal(number(await xmlOf(), 'a:outerShdw', 'dir'), 45 * 60000);
  await openMenuAgain('picture');
  await use('turnRight', 'mirror');
  const xml = await xmlOf();
  assert.equal(attribute(xml, 'a:xfrm', 'flipH'), '1');
  await enter('drawingAngle', '30');
  near(number(await xmlOf(), 'a:xfrm', 'rot') / 60000, 30, 0.01);
});
async function openMenuAgain(id) {
  while (!await page.locator(`[data-menu="${id}"]`).isVisible()) await back();
  await openMenu(id);
}

test('it is saved on the phone as a picture of its own', async () => {
  await picture();
  await use('drawingSave');
  await message('सेव हो गई');
  const [width, height] = await sizeOf(page, Object.entries(await phone.files()).find(([name]) => name.endsWith('.png'))[1]);
  near(width / height, 1.5, 0.05);
});

test('width and height go together, or alone', async () => {
  await picture();
  if (!await isOn('keepsRatio')) await use('keepsRatio');
  await enter('drawingWidth', '6');
  let [{ width, height }] = await drawn();
  near(width, 60, 0.2);
  near(height, 40, 0.3);
  await use('keepsRatio');
  await enter('drawingHeight', '2.5');
  [{ width, height }] = await drawn();
  near(width, 60, 0.2);
  near(height, 25, 0.2);
  await undo();
  near((await drawn())[0].height, 40, 0.3);
});

// ---- the place on the sheet ----

test('it goes with its cells, grows with them, or stays where it is', async () => {
  await shapes('rect');
  assert.equal(await valueOf('goesWith'), 'साथ खिसके और साथ बढ़े');
  for (const [id, how] of Object.entries({ place: 'oneCell', none: 'absolute', all: 'twoCell' })) {
    await pick('goesWith', `goesWith-${id}`);
    assert.equal((await drawn())[0].goesWith, how);
  }
  // And the engine does what it says. The first kind has cells at both corners: they stay, and a column between them is wider now. The other has a width of its own.
  const whenWider = async (kind) => {
    await shapes('rect');
    await pick('goesWith', `goesWith-${kind}`);
    const [before] = await drawn();
    await page.evaluate((column) => {
      const { editor: api } = window.Asc, view = inside.Asc.editor.wb.getWorksheet();
      window.Daftar.chooseDrawings(api, []);
      view.setSelection(new window.Asc.Range(column, 0, column, 0));
      api.asc_setColumnWidth(40);
    }, before.from[0] + 1);
    return [before, (await drawn())[0]];
  };
  const [before, grown] = await whenWider('all');
  assert.deepEqual([grown.from, grown.to], [before.from, before.to]);
  const [beforeThat, same] = await whenWider('place');
  assert.deepEqual([same.from, same.to], [beforeThat.from, undefined]);
  near(same.width, beforeThat.width, 0.2);
});

test('it is printed or not, and locked or not', async () => {
  await box('अंदर');
  const now = async () => { const [{ prints, isLocked }] = await drawn(); return [prints, isLocked]; };
  assert.deepEqual([await isOn('drawingPrints'), await isOn('drawingLocked')], [true, true]);
  await use('drawingPrints');
  assert.deepEqual(await now(), [false, true]);
  await use('drawingLocked');
  assert.deepEqual(await now(), [false, false]);
  await use('drawingPrints', 'drawingLocked');
  assert.deepEqual(await now(), [true, true]);
  await use('drawingTextLocked');
  assert.equal(await isOn('drawingTextLocked'), false);
  assert.equal(attribute(await xmlOf(), 'xdr:sp', 'fLocksText'), '0');
  await shapes('rect');
  assert.equal(await isOff('drawingTextLocked'), true);
});

test('it says what is to be seen on it', async () => {
  await picture();
  await use('drawingWords');
  await inMenu('wordsTitle').locator('input').fill('दुकान');
  await inMenu('wordsText').locator('input').fill('सामने से ली गई तस्वीर');
  await use('wordsMake');
  const xml = await xmlOf();
  assert.deepEqual([attribute(xml, 'xdr:cNvPr', 'title'), attribute(xml, 'xdr:cNvPr', 'descr')], ['दुकान', 'सामने से ली गई तस्वीर']);
});

// ---- the shape ----

const fill = async () => (await xmlOf()).match(/<\/a:prstGeom>\s*<a:(\w+Fill).*?(?=<a:ln|<a:effectLst|<\/xdr:spPr>)/s);

test('it is filled with a colour, two colours, a pattern, a picture or nothing', async () => {
  await shapes('rect');
  await use('shapeFill', 'fillColour-FF0000');
  await enter('fillFaint', '40');
  const [xml, kind] = await fill();
  assert.equal(kind, 'solidFill');
  assert.match(xml, /val="ff0000"/i);
  assert.equal(number(xml, 'a:alpha', 'val'), 60000);
  await pick('fillKind', 'fill-gradient');
  assert.equal((await fill())[1], 'gradFill');
  await pick('fillKind', 'fill-pattern');
  assert.equal((await fill())[1], 'pattFill');
  await choosePhoto(() => pick('fillKind', 'fill-picture'), 60, 40);
  await phone.wait(200);
  assert.equal((await fill())[1], 'blipFill');
  await use('fillTiled');
  assert.match((await fill())[0], /<a:tile/);
  await pick('fillKind', 'fill-none');
  assert.equal((await fill())[1], 'noFill');
});

test('it gets another form and keeps its text, and its points are moved', async () => {
  await box('अंदर');
  await use('shapeForm', 'preset-heart');
  const xml = await xmlOf();
  assert.match(xml, /prst="heart"/);
  assert.match(xml, /अंदर/);
  await shapes('triangle');
  await use('shapePoints');
  await message('बिंदु');
  await phone.wait(300);
  const [left, y, right] = await chosenBox(), x = (left + right) / 2;
  await phone.drag([[x, y]], [[x + 10, y + 15]], [[x + 20, y + 30]], 100);
  await phone.wait(200);
  assert.match(await xmlOf(), /<a:custGeom>/);
});

test('its text stands in the middle, runs down, keeps away from the edges, and the box grows with it', async () => {
  await box('अंदर');
  await use('shapeMiddle', 'shapeDown');
  assert.deepEqual([await isOn('shapeTop'), await isOn('shapeMiddle'), await isOn('shapeDown')], [false, true, true]);
  const grows = await isOn('shapeGrows');
  await use('shapeGrows', 'shapeMargins');
  await enter('shapeMargin-left', '0.5');
  const body = (await xmlOf()).match(/<a:bodyPr.*?<\/a:bodyPr>/s)[0];
  assert.deepEqual([attribute(body, 'a:bodyPr', 'anchor'), attribute(body, 'a:bodyPr', 'vert')], ['ctr', 'vert']);
  assert.equal(body.includes('<a:spAutoFit'), !grows);
  near(number(body, 'a:bodyPr', 'lIns') / EMU, 5, 0.05);
});

test('its letters get a look, a fill, an outline and a form', async () => {
  await box('Hello');
  const letters = async () => (await xmlOf()).match(/<a:rPr.*?<\/a:rPr>/s)[0];
  await use('letterLook', 'letters-4');
  assert.match(await letters(), /<a:(solid|grad)Fill>/);
  await back();
  await use('letterFill');
  await pick('fillKind', 'fill-gradient');
  assert.match(await letters(), /<a:gradFill/);
  await back();
  await use('letterLine');
  if (!await isOn('lineShown')) await use('lineShown');
  await use('lineColour-0070C0');
  assert.match(await letters(), /<a:ln.*?val="0070c0"/is);
  await back();
  await use('letterForm', 'form-textWave1');
  assert.equal(attribute(await xmlOf(), 'a:prstTxWarp', 'prst'), 'textWave1');
});

// ---- several ----

/** Puts the shapes to these places, [left, top, width, height] in mm from the corner of the sheet. */
const move = (places) => page.evaluate((places) => {
  const { objectRender } = inside.Asc.editor.wb.getWorksheet();
  objectRender.getDrawingObjects().forEach(({ graphicObject: one }, i) => {
    const { xfrm } = one.spPr, [x, y, width, height = 20] = places[i];
    xfrm.setOffX(x); xfrm.setOffY(y); xfrm.setExtX(width); xfrm.setExtY(height); one.checkDrawingBaseCoords();
  });
  objectRender.controller.startRecalculate();
}, places);
test('several are chosen from a list, moved into a line, and spread', async () => {
  await shapes('rect', 'ellipse', 'heart');
  const PLACES = [[5, 10, 20], [30, 40, 25], [70, 90, 15]];
  await move(PLACES);
  await use('drawingsList');
  assert.deepEqual(await listed(), [['shape', false], ['shape', false], ['shape', true]]);
  await use('drawing-1', 'drawing-2');
  assert.deepEqual(await listed(), [['shape', true], ['shape', true], ['shape', true]]);
  await back();
  assert.equal(await valueOf('drawingsList'), '3');
  const places = async () => (await drawn()).map(({ xml, width, height }) => ({ x: number(xml, 'a:off', 'x') / EMU, y: number(xml, 'a:off', 'y') / EMU, width, height }));
  for (const [id, away] of Object.entries({
    alignLeft: ({ x }) => x - 5, alignRight: ({ x, width }) => x + width - 85, alignCentre: ({ x, width }) => x + width / 2 - 45,
    alignTop: ({ y }) => y - 10, alignBottom: ({ y, height }) => y + height - 110, alignMiddle: ({ y, height }) => y + height / 2 - 60,
  })) {
    await use(id);
    for (const place of await places()) near(away(place), 0, 0.4, id);
    await undo();
  }
  await use('evenAcross', 'evenDown');
  const [one, two, three] = await places();
  near(two.x - one.x - one.width, three.x - two.x - two.width, 0.4);
  near(two.y - one.y - one.height, three.y - two.y - two.height, 0.4);
});

mergesShapes({
  rect: 1, ellipse: 2,
  things: async () => (await drawn()).map((one) => ({ ...one, x: number(one.xml, 'a:off', 'x') / EMU, y: number(one.xml, 'a:off', 'y') / EMU })),
  async two(...places) {
    await shapes('rect', 'ellipse');
    await move(places.map(([left, top, ...size]) => [left + 5, top + 5, ...size]));
  },
  async withWords() {
    await box('Hello');
    await openMenu('insert');
    await use('shape', 'shape-ellipse');
    await phone.wait(200);
    await openMenu('shape');
  },
});

listsDrawings({
  first: 1, second: 2, xml: xmlOf, tag: 'xdr:cNvPr',
  async two() {
    await shapes('rect', 'ellipse');
    await move([[5, 5, 40, 20], [50, 30, 40, 20]]);
  },
});

test('two become a group and come apart again', async () => {
  await shapes('rect', 'ellipse');
  assert.deepEqual([await isOff('group'), await isOff('ungroup')], [true, true]);
  await use('drawingsList', 'drawing-1');
  await back();
  await use('group');
  assert.deepEqual((await drawn()).map(({ kind }) => kind), ['grpSp']);
  assert.deepEqual(await listed(), [['group', true]]);
  await use('ungroup');
  assert.deepEqual((await drawn()).map(({ kind }) => kind), ['sp', 'sp']);
});

test('one lies in front of the others or behind them', async () => {
  await shapes('rect', 'ellipse', 'heart');
  const order = async () => (await drawn()).map(({ preset }) => preset);
  assert.deepEqual(await order(), ['rect', 'ellipse', 'heart']);
  for (const [id, now] of Object.entries({ toBack: ['heart', 'rect', 'ellipse'], forward: ['rect', 'heart', 'ellipse'], toFront: ['rect', 'ellipse', 'heart'], backward: ['rect', 'heart', 'ellipse'] })) {
    await use(id);
    assert.deepEqual(await order(), now, id);
  }
});

test('what cannot be done says why', async () => {
  await shapes('rect');
  for (const [id, words] of Object.entries({ alignLeft: 'एक से ज़्यादा', evenAcross: 'तीन', group: 'एक से ज़्यादा', ungroup: 'समूह नहीं', drawingTextLocked: 'टेक्स्ट' })) {
    await inMenu(id).tap({ force: true });
    await message(words);
  }
});

// ---- the chart ----

test('it becomes another kind of chart, with one of the looks and other colours', async () => {
  await chart();
  assert.equal(await valueOf('chartType'), 'कॉलम');
  await pick('chartType', 'chart-10');
  assert.match(await chartXml(), /<c:lineChart>/);
  assert.equal((await drawn()).length, 1);
  await undo();
  const before = await chartXml();
  assert.match(before, /<c:barChart>/);
  await use('chartStyle', 'chartStyle-4');
  assert.notEqual(await chartXml(), before);
  await openMenuAgain('chart');
  await use('chartColours', 'palette-1');
  assert.deepEqual(all(await chartXml(), 'c:ser').map((one) => one.match(/<a:schemeClr\s+val="(\w+)"/)[1]), ['accent1', 'accent3']);
});

test('it follows its cells', async () => {
  await chart();
  await fillIn({ B2: '50' });
  assert.match(await chartXml(), /<c:v>50<\/c:v>/);
});

test('its title, axes, legend, labels and table are set', async () => {
  await chart();
  await use('chartTitle');
  await enter('chartTitleText', 'बिक्री 2026');
  await back();
  await use('chartAxes', 'axis-1');
  await enter('axisTitle', 'रुपये');
  await openMenuAgain('chart');
  await pick('chartLegend', 'legend-top');
  await use('chartLabels', 'labelsShown');
  await back();
  await use('chartTable', 'tableShown');
  assert.match(await page.locator('#menu .note').innerText(), /Word या Excel में दिखती है/);
  const xml = await chartXml(), words = (part) => [...part.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(([, text]) => text).join('');
  assert.equal(words(xml.match(/<c:title>.*?<\/c:title>/s)[0]), 'बिक्री 2026');
  assert.equal(words(all(xml, 'c:valAx')[0]), 'रुपये');
  assert.equal(attribute(all(xml, 'c:legend')[0], 'c:legendPos', 'val'), 't');
  assert.equal(number(all(xml, 'c:dLbls')[0], 'c:showVal', 'val'), 1);
  assert.equal(number(all(xml, 'c:dTable')[0], 'c:showKeys', 'val'), 1);
});

test('trend lines, error bars and the width of the bars are set', async () => {
  await chart();
  await use('chartTrend');
  await pick('trendKind', 'trend-line');
  await back();
  await use('chartErrors');
  await pick('errorKind', 'error-percent');
  await back();
  await use('chartForm');
  await enter('barGap', '40');
  const xml = await chartXml();
  assert.equal(all(xml, 'c:trendline').length, 2);
  assert.equal(all(xml, 'c:errBars').length, 2);
  assert.equal(number(xml, 'c:gapWidth', 'val'), 40);
});

test('its ground, a series and one bar have colours of their own', async () => {
  await chart();
  await use('look-area', 'partFill');
  await pick('fillKind', 'fill-colour');
  await use('fillColour-FFFF00');
  await openMenuAgain('chart');
  await use('chartSeries', 'series-1', 'partFill');
  await use('fillColour-0070C0');
  await openMenuAgain('chart');
  await use('chartSeries', 'series-0', 'seriesPoints', 'point-1', 'partFill', 'fillColour-FF0000');
  const xml = await chartXml(), [first, second] = all(xml, 'c:ser');
  assert.match(xml.match(/<\/c:chart>\s*(<c:spPr.*?<\/c:spPr>)/s)[1], /ffff00/i);
  assert.match(second.match(/<c:spPr.*?<\/c:spPr>/s)[0], /0070c0/i);
  assert.match(all(first, 'c:dPt')[0], /ff0000/i);
});

test('it is a picture on the phone, too', async () => {
  await chart();
  await use('drawingSave');
  await message('सेव हो गई');
});

test('it lies on the sheet like a picture', async () => {
  await chart();
  await pick('goesWith', 'goesWith-place');
  if (await isOn('keepsRatio')) await use('keepsRatio');
  await enter('drawingWidth', '7');
  const [one] = await drawn();
  assert.equal(one.goesWith, 'oneCell');
  near(one.width || 70, 70, 0.3);
  assert.deepEqual((await inFile()).A1, 'माह');
});
