// The menu "shape" of a document, which is there as long as a shape is chosen or the caret is in it, and all that is done with
// several pictures and shapes. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, enter, inMenu, message, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { attribute, chooseAll, chosenBox, file, isOff, isOn, near, number, pick, saved, undo, write } from '../support/menu-word.mjs';
import { listsDrawings } from '../support/drawings-list.mjs';
import { mergesShapes } from '../support/merge.mjs';
import { png, sizeOf } from '../support/picture.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('word');

const EMU = 36000; // in a mm
/** A document with shapes, of which the last is chosen. The menu "shape" is open. */
async function shapes(...presets) {
  await write('insert', 'पाठ');
  for (const [i, preset] of presets.entries()) {
    if (i) await openMenu('insert');
    await use('shape', `shape-${preset}`);
    await phone.wait(200);
  }
  await openMenu('shape');
}
/** The same with a box with these words in it, all of them chosen. */
async function box(text = 'अंदर') {
  await write('insert', 'बाहर');
  await use('textBox');
  await phone.type(text);
  await chooseAll();
  await openMenu('shape');
}
/** The looks of a shape in the saved file: what is between its spPr tags. */
const look = async () => (await saved()).match(/<wps:spPr.*?<\/wps:spPr>/s)[0];
/** What it is filled with: the first of these behind its form. */
const fill = async () => (await look()).match(/<\/a:prstGeom>\s*<a:(\w+Fill).*?(?=<a:ln|<a:effectLst|<\/wps:spPr>)/s);
const body = async () => (await saved()).match(/<wps:bodyPr.*?(?:<\/wps:bodyPr>|\/>)/s)[0];

test('the menu is there while a shape is chosen, or the caret is in it, and it is the first to be seen then', async () => {
  await write('insert', 'पाठ');
  assert.equal(await page.locator('[data-menu=shape]').count(), 0);
  await use('shape', 'shape-star5');
  await phone.wait(200);
  await tap('menu');
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'आकृति');
  await write('home', 'पाठ');
  assert.equal(await page.locator('[data-menu=shape]').count(), 0);
  await openMenu('insert');
  await use('textBox');
  await phone.type('अंदर');
  await openMenu('shape');
  assert.equal(await isOff('shapeMargins'), false);
});

// ---- the shape itself ----

test('it is filled with a colour that lets the page shine through, or with nothing', async () => {
  await shapes('rect');
  await use('shapeFill', 'fillColour-FF0000');
  await enter('fillFaint', '40');
  const [xml, kind] = await fill();
  assert.equal(kind, 'solidFill');
  assert.match(xml, /val="ff0000"/i);
  assert.equal(number(xml, 'a:alpha', 'val'), 60000);
  await back();
  assert.equal(await valueOf('shapeFill'), '#FF0000');
  await use('shapeFill');
  await pick('fillKind', 'fill-none');
  assert.equal((await fill())[1], 'noFill');
  assert.equal(await inMenu('fillFaint').count(), 0);
  await pick('fillKind', 'fill-colour');
  assert.equal((await fill())[1], 'solidFill');
});

test('two colours run into each other, to every side or from the middle', async () => {
  await shapes('rect');
  await use('shapeFill');
  await pick('fillKind', 'fill-gradient');
  await use('fillFirst-FF0000', 'fillLast-FFFF00');
  let [xml, kind] = await fill();
  assert.equal(kind, 'gradFill');
  assert.deepEqual([...xml.matchAll(/<a:gs pos="(\d+)".*?val="(\w+)"/gs)].map(([, place, colour]) => [Number(place), colour.toUpperCase()]), [[0, 'FF0000'], [100000, 'FFFF00']]);
  for (const angle of [0, 45, 90, 135, 180, 225, 270, 315]) {
    await use(`fillWay-${angle}`);
    [xml] = await fill();
    assert.equal(number(xml, 'a:lin', 'ang'), angle * 60000);
    assert.equal(await isOn(`fillWay-${angle}`), true);
  }
  await use('fillWay-middle');
  [xml] = await fill();
  assert.match(xml, /<a:path path="circle"/);
  assert.equal(await isOn('fillWay-middle'), true);
});

test('it is filled with a pattern in two colours', async () => {
  await shapes('rect');
  await use('shapeFill');
  await pick('fillKind', 'fill-pattern');
  const patterns = page.locator('#menu [data-tool^="fillPattern-"]');
  assert.equal(await patterns.count(), 54);
  const seen = (await patterns.evaluateAll((all) => all.map((one) => one.querySelector('img').src))).filter(Boolean); // a picture is made when it is to be seen
  assert.ok(seen.length > 8 && new Set(seen).size > seen.length - 4, `${new Set(seen).size} of ${seen.length} look different`);
  const last = await patterns.last().getAttribute('data-tool');
  await use(last, 'fillColour-FF0000', 'fillBack-FFFF00');
  const [xml, kind] = await fill();
  assert.equal(kind, 'pattFill');
  assert.match(xml, /prst="\w+"/);
  assert.match(xml, /<a:fgClr>.*?val="ff0000".*?<\/a:fgClr>.*<a:bgClr>.*?val="ffff00"/is);
  assert.equal(await isOn(last), true);
});

test('it is filled with a picture, once or as tiles', async () => {
  await shapes('rect');
  await use('shapeFill');
  const choose = async (open, width) => {
    const chooser = page.waitForEvent('filechooser');
    await open();
    await (await chooser).setFiles({ name: 'photo.png', mimeType: 'image/png', buffer: Buffer.from(png(width, 40)) });
    await phone.wait(500);
  };
  await choose(() => pick('fillKind', 'fill-picture'), 60);
  const picture = async () => { const zip = unzip(await file()); return sizeOf(page, zip.bytes(zip.names.find((name) => name.startsWith('word/media/')))); };
  assert.equal((await fill())[1], 'blipFill');
  assert.match((await fill())[0], /<a:stretch/);
  assert.deepEqual(await picture(), [60, 40]);
  assert.equal(await isOn('fillTiled'), false);
  await use('fillTiled');
  assert.match((await fill())[0], /<a:tile/);
  await choose(() => use('fillOther'), 80);
  assert.deepEqual(await picture(), [80, 40]);
  assert.match((await fill())[0], /<a:tile/);
});

test('a line has ends of every kind and size, and nothing to be filled', async () => {
  await shapes('line');
  assert.equal(await isOff('shapeFill'), true);
  await use('drawingLine');
  for (const [id, name] of Object.entries({ triangle: 'triangle', arrow: 'arrow', stealth: 'stealth', diamond: 'diamond', oval: 'oval' })) {
    await pick('lineStart', `lineStart-${id}`);
    await pick('lineEnd', `lineEnd-${id}`);
    const xml = await look();
    assert.deepEqual([attribute(xml, 'a:headEnd', 'type'), attribute(xml, 'a:tailEnd', 'type')], [name, name]);
  }
  for (const [id, size] of Object.entries({ small: 'sm', middle: 'med', large: 'lg' })) {
    await use(`lineStartSize-${id}`, `lineEndSize-${id}`);
    const xml = await look();
    for (const end of ['a:headEnd', 'a:tailEnd']) assert.deepEqual([attribute(xml, end, 'w') ?? 'med', attribute(xml, end, 'len') ?? 'med'], [size, size], `${end} ${id}`);
  }
  await pick('lineStart', 'lineStart-none');
  assert.equal(attribute(await look(), 'a:headEnd', 'type') ?? 'none', 'none');
  assert.equal(attribute(await look(), 'a:tailEnd', 'type'), 'oval');
});

test('it gets another form and keeps its text', async () => {
  await box();
  await use('shapeForm', 'preset-heart');
  const xml = await saved();
  assert.match(xml, /prst="heart"/);
  assert.match(xml, /अंदर/);
  assert.equal(await isOn('preset-heart'), true);
});

test('its points are moved with the finger', async () => {
  await shapes('triangle');
  await use('shapePoints');
  await message('बिंदु');
  await phone.wait(300); // the menu has gone, and the page has its place
  const [left, y, right] = await chosenBox(), x = (left + right) / 2;
  await phone.drag([[x, y]], [[x + 10, y + 15]], [[x + 20, y + 30]], 100);
  await phone.wait(200);
  const xml = await look();
  assert.match(xml, /<a:custGeom>/);
  await undo();
  assert.match(await look(), /prst="triangle"/);
});

// ---- the text in it ----

test('its text stands at the top, in the middle or at the bottom, and runs in three directions', async () => {
  await box();
  for (const [id, name] of Object.entries({ shapeMiddle: 'ctr', shapeBottom: 'b', shapeTop: 't' })) {
    await use(id);
    assert.equal(attribute(await body(), 'wps:bodyPr', 'anchor'), name);
    assert.equal(await isOn(id), true);
  }
  for (const [id, name] of Object.entries({ shapeDown: 'vert', shapeUp: 'vert270', shapeAcross: 'horz' })) {
    await use(id);
    assert.equal(attribute(await body(), 'wps:bodyPr', 'vert') ?? 'horz', name);
    assert.equal(await isOn(id), true);
  }
});

test('it grows with its text, and keeps it away from its edges', async () => {
  await box();
  const grows = await isOn('shapeGrows');
  await use('shapeGrows');
  assert.equal(await isOn('shapeGrows'), !grows);
  assert.equal((await body()).includes('<a:spAutoFit'), !grows);
  await use('shapeMargins');
  for (const [side, name] of Object.entries({ top: 'tIns', bottom: 'bIns', left: 'lIns', right: 'rIns' })) {
    await enter(`shapeMargin-${side}`, '0.5');
    near(number(await body(), 'wps:bodyPr', name) / EMU, 5, 0.05);
  }
});

test('its letters get a look, a fill, an outline and a form', async () => {
  await box('Hello');
  const letters = async () => (await saved()).match(/<w:txbxContent>.*?<\/w:txbxContent>/s)[0];
  await use('letterLook', 'letters-4');
  assert.match(await letters(), /<w14:textFill>/);
  await back();
  await use('letterFill');
  await pick('fillKind', 'fill-gradient');
  await use('fillFirst-FF0000');
  assert.match(await letters(), /<w14:textFill>\s*<w14:gradFill.*?val="ff0000"/is);
  await back();
  await use('letterLine');
  if (!await isOn('lineShown')) await use('lineShown');
  await use('lineColour-0070C0');
  await enter('lineSize', '1.5');
  const outline = (await letters()).match(/<w14:textOutline.*?<\/w14:textOutline>/s)[0];
  assert.equal(number(outline, 'w14:textOutline', 'w14:w'), 1.5 * 12700);
  assert.match(outline, /val="0070c0"/i);
  await back();
  await use('letterForm');
  assert.equal(await isOn('form-textNoShape'), true);
  await use('form-textWave1');
  assert.equal(attribute(await body(), 'a:prstTxWarp', 'prst'), 'textWave1');
  assert.equal(await isOn('form-textWave1'), true);
  assert.match(await letters(), /Hello/);
  await use('form-textNoShape');
  assert.equal(attribute(await body(), 'a:prstTxWarp', 'prst') ?? 'textNoShape', 'textNoShape');
});

// ---- several ----

/** What the list of drawings shows: [[kind, is it chosen?]]. The newest comes first, all belong to the same paragraph. */
const listed = () => page.evaluate(() => window.Daftar.drawings(window.Asc.editor).map(({ kind, isChosen }) => [kind, isChosen]));
const anchors = (xml) => [...xml.matchAll(/<wp:anchor .*?<\/wp:anchor>/gs)].map(([anchor]) => ({
  preset: attribute(anchor, 'a:prstGeom', 'prst'), height: number(anchor, 'wp:anchor', 'relativeHeight'),
  x: Number(anchor.match(/<wp:positionH.*?<wp:posOffset>(-?\d+)</s)?.[1]) / EMU, y: Number(anchor.match(/<wp:positionV.*?<wp:posOffset>(-?\d+)</s)?.[1]) / EMU,
  width: number(anchor, 'wp:extent', 'cx') / EMU, tall: number(anchor, 'wp:extent', 'cy') / EMU,
}));
/** Puts the chosen shape there, in cm from the edges of the page. */
async function putTo(x, y) {
  await use('drawingWhere', 'placeX-page', 'placeY-page');
  await enter('placeX', String(x));
  await enter('placeY', String(y));
  await back();
}
/** Shapes at these places on the page, [preset, left, top, width, height] in cm. The last is chosen, and the menu "shape" is open. */
async function shapesAt(...places) {
  await write('insert', 'पाठ');
  for (const [i, [preset, x, y, width, height]] of places.entries()) {
    if (i) await openMenu('insert');
    await use('shape', `shape-${preset}`);
    await phone.wait(200);
    await openMenu('shape');
    if (await isOn('keepsRatio')) await use('keepsRatio');
    await enter('drawingWidth', String(width));
    await enter('drawingHeight', String(height));
    await putTo(x, y);
  }
}
async function threeShapes() {
  await shapesAt(['rect', 2, 3, 2, 2], ['ellipse', 6, 5, 3, 2], ['heart', 13, 11, 4, 2]);
  await use('drawingsList');
}

test('several are chosen from a list, and are moved into a line', async () => {
  await threeShapes();
  assert.deepEqual(await listed(), [['shape', true], ['shape', false], ['shape', false]]);
  await use('drawing-2', 'drawing-3');
  assert.deepEqual(await listed(), [['shape', true], ['shape', true], ['shape', true]]);
  await use('drawing-1');
  assert.deepEqual(await listed(), [['shape', false], ['shape', true], ['shape', true]]);
  await use('drawing-1');
  await back();
  assert.equal(await valueOf('drawingsList'), '3');
  const LEFT = 20, RIGHT = 170, TOP = 30, BOTTOM = 130; // mm, of all three
  for (const [id, away] of Object.entries({
    alignLeft: ({ x }) => x - LEFT, alignRight: ({ x, width }) => x + width - RIGHT, alignCentre: ({ x, width }) => x + width / 2 - (LEFT + RIGHT) / 2,
    alignTop: ({ y }) => y - TOP, alignBottom: ({ y, tall }) => y + tall - BOTTOM, alignMiddle: ({ y, tall }) => y + tall / 2 - (TOP + BOTTOM) / 2,
  })) {
    await use(id);
    const found = anchors(await saved());
    assert.equal(found.length, 3);
    for (const anchor of found) near(away(anchor), 0, 0.2);
    await undo();
  }
  await use('evenAcross', 'evenDown');
  const [one, two, three] = anchors(await saved()).sort((a, b) => a.x - b.x);
  near(two.x - one.x - one.width, three.x - two.x - two.width, 0.2);
  near(two.y - one.y - one.tall, three.y - two.y - two.tall, 0.2);
});

mergesShapes({
  rect: 2, ellipse: 1, // the newest comes first
  things: async () => { const xml = await saved(); return anchors(xml).map((one, i) => ({ ...one, height: one.tall, xml: xml.match(/<wp:anchor .*?<\/wp:anchor>/gs)[i] })); },
  two: (...places) => shapesAt(...places.map((place, i) => [['rect', 'ellipse'][i], place[0] / 10 + 3, place[1] / 10 + 4, place[2] / 10, place[3] / 10])),
  async withWords() {
    await box('Hello');
    await openMenu('insert');
    await use('shape', 'shape-ellipse');
    await phone.wait(200);
    await openMenu('shape');
  },
});

listsDrawings({ two: () => shapesAt(['rect', 2, 3, 6, 4], ['ellipse', 10, 9, 6, 4]), first: 2, second: 1, xml: saved, tag: 'wp:docPr' });

test('two become a group and come apart again', async () => {
  await shapes('rect', 'ellipse');
  assert.equal(await isOff('group'), true);
  assert.equal(await isOff('ungroup'), true);
  await use('drawingsList', 'drawing-2');
  await back();
  await use('group');
  assert.match(await saved(), /<wpg:wgp>.*prst="rect".*prst="ellipse"/s);
  assert.deepEqual(await listed(), [['group', true]]);
  await use('ungroup');
  assert.doesNotMatch(await saved(), /<wpg:wgp>/);
  assert.equal(anchors(await saved()).length, 2);
});

test('one lies in front of the others or behind them', async () => {
  await shapes('rect', 'ellipse', 'heart');
  const order = async () => anchors(await saved()).sort((a, b) => a.height - b.height).map(({ preset }) => preset);
  assert.deepEqual(await order(), ['rect', 'ellipse', 'heart']);
  await use('toBack');
  assert.deepEqual(await order(), ['heart', 'rect', 'ellipse']);
  await use('forward');
  assert.deepEqual(await order(), ['rect', 'heart', 'ellipse']);
  await use('toFront');
  assert.deepEqual(await order(), ['rect', 'ellipse', 'heart']);
  await use('backward');
  assert.deepEqual(await order(), ['rect', 'heart', 'ellipse']);
});

test('what cannot be done says why', async () => {
  await shapes('rect');
  for (const [id, words] of Object.entries({ alignLeft: 'एक से ज़्यादा', evenAcross: 'तीन', evenDown: 'तीन', group: 'एक से ज़्यादा', ungroup: 'समूह नहीं' })) {
    await inMenu(id).tap({ force: true });
    await message(words);
  }
});

test('every part that only a shape has is tested here', async () => {
  await box();
  const LIKE_A_PICTURE = ['keepsRatio', 'drawingShadow', 'drawingSave', 'turnLeft', 'turnRight', 'mirror', 'upsideDown', 'drawingAngle', 'drawingWrap', 'drawingWords'];
  assert.deepEqual((await untested('#menu')).filter((id) => !LIKE_A_PICTURE.includes(id)), []);
});
