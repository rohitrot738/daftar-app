// The menus "picture", "shape" and "chart" of a presentation, there as long as one is chosen. They are those of a document, but the engine keeps and changes
// what lies on a slide in another way: so each of its functions is used here once. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, choosePhoto, enter, inMenu, message, more, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { drawn, emptySlide, file, isOff, isOn, near, number, attribute, pick, saved, undo, write } from '../support/menu-slide.mjs';
import { listsDrawings } from '../support/drawings-list.mjs';
import { mergesShapes } from '../support/merge.mjs';
import { chosenBox } from '../support/menu-word.mjs';
import { sizeOf } from '../support/picture.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('slide');

const EMU = 36000; // in a mm
const SLIDE = 'slides/slide2';
const inPage = (act, arg) => page.evaluate(act, arg);

async function picture() {
  await emptySlide();
  await choosePhoto(() => tap('picture'));
  await phone.wait(300);
  await openMenu('picture');
}
/** An empty slide with shapes at these places, [left, top, width, height] in mm, of which the last is chosen. The menu "shape" is open. */
async function shapes(places) {
  await emptySlide();
  for (const [preset, place] of Object.entries(places)) await inPage(([preset, [left, top, width, height]]) => {
    const { Asc } = window, { editor: api } = Asc, props = new Asc.asc_CImgProperty(), at = new Asc.CPosition();
    api.AddShapeOnCurrentPage(preset);
    at.put_X(left); at.put_Y(top);
    props.put_Width(width); props.put_Height(height); props.put_Position(at);
    api.ImgApply(props);
  }, [preset, place]);
  await phone.wait(200);
  await openMenu('shape');
}
const RECT = { rect: [40, 30, 60, 40] }, TWO = { rect: [40, 30, 60, 40], ellipse: [70, 50, 60, 40] }, THREE = { rect: [20, 10, 40, 20], ellipse: [70, 40, 50, 20], heart: [160, 90, 30, 20] };
/** A box with these words in it, all of them chosen. */
async function box(text) {
  await shapes({ rect: [40, 30, 120, 40] });
  await button('मेनू बंद करें').tap();
  await phone.wait(300); // the slide moves into the middle again
  const [left, top, right, bottom] = await chosenBox();
  for (let i = 0; i < 2; i++) { // the first one is for the box
    await phone.tap((left + right) / 2, (top + bottom) / 2);
    await phone.wait(400);
  }
  await phone.type(text);
  await inPage(() => window.Asc.editor.asc_EditSelectAll());
  await phone.wait(100);
  await openMenu('shape');
}
async function chart(type = 0) {
  await emptySlide();
  await inPage((type) => window.Asc.editor.asc_addChartDrawingObject(type), type);
  await phone.wait(300);
  await openMenu('chart');
}
const xml = () => saved(SLIDE);
const things = () => drawn(SLIDE);
const look = async () => (await things()).at(-1).xml.match(/<p:spPr.*?<\/p:spPr>/s)[0];
const fill = async () => (await look()).match(/<\/a:(?:prst|cust)Geom>\s*<a:(\w+Fill).*?(?=<a:ln|<a:effectLst|<\/p:spPr>)/s);
const chartXml = async () => { const zip = unzip(await file()); return zip.xml(zip.names.find((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name))); };
const all = (xml, tag) => xml.match(new RegExp(`<${tag}[ >].*?</${tag}>`, 'gs')) ?? [];
/** What the list of drawings shows, from the lowest: [[kind, is it chosen?]]. */
const listed = () => inPage(() => window.Daftar.drawings(window.Asc.editor).map(({ kind, isChosen }) => [kind, isChosen]));
async function openMenuAgain(id) {
  while (!await page.locator(`[data-menu="${id}"]`).isVisible()) await back();
  await openMenu(id);
}

test('the menu of what is chosen comes first, and goes when nothing is chosen', async () => {
  for (const [name, make] of Object.entries({ तस्वीर: picture, आकृति: () => shapes(RECT), चार्ट: chart })) {
    await make();
    await button('मेनू बंद करें').tap();
    await tap('menu');
    assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), name);
    await inPage(() => window.Daftar.chooseDrawings(window.Asc.editor, []));
    await phone.wait(100);
    for (const menu of ['picture', 'shape', 'chart']) assert.equal(await page.locator(`[data-menu=${menu}]`).count(), 0, `${name} ${menu}`);
  }
});

test('while someone writes in a box, its menu is there but does not push itself forward', async () => {
  await write(null, 'शीर्षक');
  await tap('menu');
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'होम');
  assert.equal(await page.locator('[data-menu=shape]').count(), 1);
  await button('मेनू बंद करें').tap();
  await page.keyboard.press('Escape'); // the box as a whole
  await phone.wait(200);
  await tap('menu');
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'आकृति');
});

// ---- the picture ----

test('another picture comes in its place, and it gets its own size', async () => {
  await picture();
  const [{ width }] = await things();
  await choosePhoto(() => use('pictureOther'), 100, 100);
  await phone.wait(300);
  const zip = unzip(await file()), names = zip.names.filter((name) => name.startsWith('ppt/media/'));
  assert.equal(names.length, 1, String(names));
  assert.deepEqual(await sizeOf(page, zip.bytes(names[0])), [100, 100]);
  near((await things())[0].width, width, 0.2);
  await use('pictureOwnSize');
  near((await things())[0].width, 100 * 25.4 / 96, 0.3);
});

test('it lets the slide shine through, is cut to a shape, and is fitted into its frame', async () => {
  await picture();
  await enter('pictureFaint', '40');
  assert.equal(number(await xml(), 'a:alphaModFix', 'amt'), 60000);
  assert.equal(await valueOf('pictureFaint'), '40');
  await use('pictureCrop', 'pictureShape', 'preset-ellipse');
  assert.equal((await things())[0].preset, 'ellipse');
  await openMenuAgain('picture');
  if (await isOn('keepsRatio')) await use('keepsRatio');
  await enter('drawingWidth', '3');
  await enter('drawingHeight', '4');
  await use('pictureCrop', 'cropFill', 'cropEnd');
  assert.ok(number(await xml(), 'a:srcRect', 'l') > 10000);
  await use('cropFit', 'cropEnd');
  assert.ok(!(number(await xml(), 'a:srcRect', 'l') > 10000));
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
  near(number(await xml(), 'a:srcRect', 'b') / 1000, 50, 12);
  await use('cropBack');
  assert.equal(attribute(await xml(), 'a:srcRect', 'b') ?? '0', '0');
});

test('a line and a shadow go around it, it is turned and mirrored', async () => {
  await picture();
  await use('drawingLine', 'lineShown');
  await pick('lineKind', 'line-dash');
  await use('lineColour-FF0000');
  await enter('lineSize', '3');
  await back();
  const line = (await xml()).match(/<a:ln .*?<\/a:ln>/s)[0];
  assert.equal(number(line, 'a:ln', 'w'), 3 * 12700);
  assert.match(line, /val="ff0000"/i);
  assert.match(line, /<a:prstDash val="dash"/);
  await use('drawingShadow', 'shadow-tl');
  assert.equal(number(await xml(), 'a:outerShdw', 'dir'), 45 * 60000);
  await enter('shadowDistance', '10');
  near(number(await xml(), 'a:outerShdw', 'dist') / 12700, 10, 0.1);
  await use('shadow-none');
  assert.doesNotMatch(await xml(), /<a:outerShdw/);
  await openMenuAgain('picture');
  await use('turnRight', 'mirror');
  assert.equal(attribute(await xml(), 'a:xfrm', 'flipH'), '1');
  near((await things())[0].angle, 90, 0.01);
  await enter('drawingAngle', '30');
  near((await things())[0].angle, 30, 0.01);
  assert.equal(await valueOf('drawingAngle'), '30');
  await use('turnLeft', 'upsideDown');
  near((await things())[0].angle, 300, 0.01);
  assert.equal(attribute(await xml(), 'a:xfrm', 'flipV'), '1');
});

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
  let [{ width, height }] = await things();
  near(width, 60, 0.2);
  near(height, 40, 0.3);
  assert.equal(await valueOf('drawingWidth'), '6');
  await use('keepsRatio');
  assert.equal(await isOn('keepsRatio'), false);
  await enter('drawingHeight', '2.5');
  [{ width, height }] = await things();
  near(width, 60, 0.2);
  near(height, 25, 0.2);
  await undo();
  near((await things())[0].height, 40, 0.3);
});

test('it says what is to be seen on it', async () => {
  await picture();
  await use('drawingWords');
  await enter('wordsTitle', 'नक्शा');
  await enter('wordsText', 'दुकान का रास्ता');
  await use('wordsMake');
  const names = (await xml()).match(/<p:pic>.*?(<p:cNvPr[^>]*>)/s)[1];
  assert.deepEqual([attribute(names, 'p:cNvPr', 'title'), attribute(names, 'p:cNvPr', 'descr')], ['नक्शा', 'दुकान का रास्ता']);
  assert.equal(await valueOf('drawingWords'), 'नक्शा');
});

// ---- its place on the slide ----

test('it stands so far from the corner of the slide', async () => {
  await shapes(RECT);
  assert.deepEqual([await valueOf('drawingX'), await valueOf('drawingY')], ['4', '3']);
  await enter('drawingX', '12.5');
  let [{ x, y }] = await things();
  near(x, 125, 0.1);
  near(y, 30, 0.1);
  await more('drawingY').tap();
  [{ x, y }] = await things();
  near(x, 125, 0.1);
  near(y, 32.5, 0.1);
  await enter('drawingX', '-1');
  near((await things())[0].x, -10, 0.1);
  await undo();
  near((await things())[0].x, 125, 0.1);
  await enter('drawingY', '6');
  near((await things())[0].y, 60, 0.1);
});

test('one of a group is moved on the slide too, and the group grows with it', async () => {
  await shapes(TWO);
  await use('drawingsList', 'drawing-1');
  await back();
  await use('group');
  await inPage(() => {
    const presentation = inside.Asc.editor.WordControl.m_oLogicDocument, controller = presentation.GetCurrentController(), [group] = controller.selectedObjects;
    controller.resetSelection();
    controller.selectObject(group, 0);
    group.selectObject(group.spTree[1], 0);
    controller.selection.groupSelection = group;
    presentation.Document_UpdateInterfaceState();
  });
  await phone.wait(100);
  assert.deepEqual([await valueOf('drawingX'), await valueOf('drawingY')], ['7', '5']);
  await enter('drawingX', '10');
  const [group] = await things();
  near(group.x, 40, 0.1);
  near(group.width, 120, 0.1);
  assert.equal(await valueOf('drawingX'), '10');
});

test('one lies in front of the others or behind them', async () => {
  await shapes(THREE);
  const order = async () => (await things()).map(({ preset }) => preset);
  assert.deepEqual(await order(), ['rect', 'ellipse', 'heart']);
  for (const [id, now] of Object.entries({ toBack: ['heart', 'rect', 'ellipse'], forward: ['rect', 'heart', 'ellipse'], toFront: ['rect', 'ellipse', 'heart'], backward: ['rect', 'heart', 'ellipse'] })) {
    await use(id);
    assert.deepEqual(await order(), now, id);
  }
});

// ---- the shape ----

test('it is filled with a colour, two colours, a pattern, a picture or nothing', async () => {
  await shapes(RECT);
  await use('shapeFill', 'fillColour-FF0000');
  await enter('fillFaint', '40');
  const [solid, kind] = await fill();
  assert.equal(kind, 'solidFill');
  assert.match(solid, /val="ff0000"/i);
  assert.equal(number(solid, 'a:alpha', 'val'), 60000);
  await pick('fillKind', 'fill-gradient');
  assert.equal((await fill())[1], 'gradFill');
  await pick('fillKind', 'fill-pattern');
  assert.equal((await fill())[1], 'pattFill');
  await choosePhoto(() => pick('fillKind', 'fill-picture'), 60, 40);
  await phone.wait(300);
  assert.equal((await fill())[1], 'blipFill');
  await use('fillTiled');
  assert.match((await fill())[0], /<a:tile/);
  await pick('fillKind', 'fill-none');
  assert.equal((await fill())[1], 'noFill');
  await back();
  assert.equal(await valueOf('shapeFill'), 'खाली');
});

test('it gets another form and keeps its text, and its points are moved', async () => {
  await box('अंदर');
  await use('shapeForm', 'preset-heart');
  const [heart] = await things();
  assert.equal(heart.preset, 'heart');
  assert.match(heart.xml, /अंदर/);
  await shapes({ triangle: [60, 40, 80, 60] });
  await use('shapePoints');
  await message('बिंदु');
  await phone.wait(300);
  const [left, y, right] = await chosenBox(), x = (left + right) / 2;
  await phone.drag([[x, y]], [[x + 10, y + 15]], [[x + 20, y + 30]], 100);
  await phone.wait(200);
  assert.match(await xml(), /<a:custGeom>/);
});

test('its text stands in the middle, runs down, keeps away from the edges, and the box grows with it', async () => {
  await box('अंदर');
  for (const [ids, tag] of [[['shapeTop', 'shapeMiddle', 'shapeBottom'], 'anchor'], [['shapeUp', 'shapeAcross', 'shapeDown'], 'vert']]) {
    const NAMES = { shapeTop: 't', shapeMiddle: 'ctr', shapeBottom: 'b', shapeUp: 'vert270', shapeAcross: 'horz', shapeDown: 'vert' };
    for (const id of ids) {
      await use(id);
      for (const one of ids) assert.equal(await isOn(one), one === id, `${one} after ${id}`);
      assert.equal(attribute((await things())[0].xml, 'a:bodyPr', tag), NAMES[id]);
    }
  }
  const grows = await isOn('shapeGrows');
  await use('shapeGrows');
  assert.equal(await isOn('shapeGrows'), !grows);
  await use('shapeMargins');
  await enter('shapeMargin-left', '0.5');
  const body = (await things())[0].xml.match(/<a:bodyPr.*?<\/a:bodyPr>/s)[0];
  assert.deepEqual([attribute(body, 'a:bodyPr', 'anchor'), attribute(body, 'a:bodyPr', 'vert')], ['b', 'vert']);
  assert.equal(body.includes('<a:spAutoFit'), !grows);
  near(number(body, 'a:bodyPr', 'lIns') / EMU, 5, 0.05);
});

test('its letters get a look, a fill, an outline and a form', async () => {
  await box('Hello');
  const letters = async () => (await xml()).match(/<a:rPr.*?<\/a:rPr>/s)[0];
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
  assert.equal(attribute(await xml(), 'a:prstTxWarp', 'prst'), 'textWave1');
});

// ---- several ----

test('several are chosen from a list, moved into a line, and spread', async () => {
  await shapes(THREE);
  await use('drawingsList');
  assert.deepEqual(await listed(), [['shape', false], ['shape', false], ['shape', true]]);
  await use('drawing-1', 'drawing-2');
  assert.deepEqual(await listed(), [['shape', true], ['shape', true], ['shape', true]]);
  assert.deepEqual(await phone.tooTight(), []);
  await back();
  assert.equal(await valueOf('drawingsList'), '3');
  for (const [id, away] of Object.entries({
    alignLeft: ({ x }) => x - 20, alignRight: ({ x, width }) => x + width - 190, alignCentre: ({ x, width }) => x + width / 2 - 105,
    alignTop: ({ y }) => y - 10, alignBottom: ({ y, height }) => y + height - 110, alignMiddle: ({ y, height }) => y + height / 2 - 60,
  })) {
    await use(id);
    for (const place of await things()) near(away(place), 0, 0.4, id);
    await undo();
  }
  await use('evenAcross', 'evenDown');
  const [one, two, three] = await things();
  near(two.x - one.x - one.width, three.x - two.x - two.width, 0.4);
  near(two.y - one.y - one.height, three.y - two.y - two.height, 0.4);
});

test('one alone goes to the edges and the middle of the slide, and several do if they are told to', async () => {
  await shapes(RECT);
  const { width: wide, height: high } = await inPage(() => ({ width: window.Asc.editor.get_PresentationWidth() / 36000, height: window.Asc.editor.get_PresentationHeight() / 36000 }));
  assert.equal(await isOn('alignToSlide'), true);
  await inMenu('alignToSlide').tap({ force: true });
  await message('एक से ज़्यादा');
  await use('alignRight', 'alignBottom');
  let [{ x, y, width, height }] = await things();
  near(x + width, wide, 0.2);
  near(y + height, high, 0.2);
  await use('alignCentre', 'alignMiddle');
  [{ x, y, width, height }] = await things();
  near(x + width / 2, wide / 2, 0.2);
  near(y + height / 2, high / 2, 0.2);
  await shapes(THREE);
  await use('drawingsList', 'drawing-1', 'drawing-2');
  await back();
  assert.equal(await isOn('alignToSlide'), false);
  await use('alignToSlide', 'alignLeft');
  for (const { x } of await things()) near(x, 0, 0.2);
  await undo();
  await use('evenAcross');
  const [one, two, three] = await things();
  near(one.x, wide - three.x - three.width, 0.4);
  near(two.x - one.x - one.width, one.x, 0.4);
  await use('alignToSlide');
});

test('it does not matter in which order they were chosen', async () => {
  await shapes(THREE);
  await inPage(() => { const { Daftar, Asc: { editor: api } } = window; Daftar.chooseDrawings(api, []); });
  for (const which of [1, 2, 0]) await inPage((which) => { // as with a finger: one after the other
    const { m_oLogicDocument: presentation } = inside.Asc.editor.WordControl, controller = presentation.GetCurrentController();
    controller.getDrawingObjects()[which].select(controller, 0);
    presentation.Document_UpdateInterfaceState();
  }, which);
  await openMenu('shape');
  await use('evenAcross', 'evenDown');
  const [one, two, three] = await things();
  assert.deepEqual([one, two, three].map(({ preset }) => preset), ['rect', 'ellipse', 'heart']);
  near(one.x, 20, 0.2);
  near(three.x, 160, 0.2);
  near(two.x - one.x - one.width, three.x - two.x - two.width, 0.4);
  near(two.y - one.y - one.height, three.y - two.y - two.height, 0.4);
  await undo();
  await use('alignRight');
  for (const { x, width } of await things()) near(x + width, 190, 0.4);
});

mergesShapes({
  rect: 1, ellipse: 2, things,
  two: (...places) => shapes(Object.fromEntries(places.map(([left, top, ...size], i) => [['rect', 'ellipse'][i], [left + 40, top + 30, ...size]]))),
  async withWords() {
    await box('Hello');
    await inPage(() => window.Asc.editor.AddShapeOnCurrentPage('ellipse'));
    await phone.wait(200);
    await openMenu('shape');
  },
});

listsDrawings({ two: () => shapes({ rect: [40, 20, 60, 40], ellipse: [120, 80, 60, 40] }), first: 1, second: 2, xml, tag: 'p:cNvPr' });

test('two become a group and come apart again', async () => {
  await shapes(TWO);
  assert.deepEqual([await isOff('group'), await isOff('ungroup')], [true, true]);
  await use('drawingsList', 'drawing-1');
  await back();
  await use('group');
  assert.deepEqual((await things()).map(({ kind }) => kind), ['grpSp']);
  assert.deepEqual(await listed(), [['group', true]]);
  await use('ungroup');
  assert.deepEqual((await things()).map(({ kind }) => kind), ['sp', 'sp']);
});

test('what cannot be done says why', async () => {
  await shapes(RECT);
  for (const [id, words] of Object.entries({ evenAcross: 'तीन', group: 'एक से ज़्यादा', ungroup: 'समूह नहीं' })) {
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
  assert.deepEqual((await things()).map(({ kind }) => kind), ['graphicFrame']);
  await undo();
  const before = await chartXml();
  assert.match(before, /<c:barChart>/);
  await use('chartStyle', 'chartStyle-4');
  assert.notEqual(await chartXml(), before);
  await openMenuAgain('chart');
  await use('chartColours', 'palette-1');
  assert.deepEqual(all(await chartXml(), 'c:ser').slice(0, 2).map((one) => one.match(/<a:schemeClr\s+val="(\w+)"/)[1]), ['accent1', 'accent3']);
});

test('its numbers are written in a table', async () => {
  await chart();
  await use('chartData');
  const cell = page.locator('#menu [data-cell="1:1"]');
  await cell.tap();
  await cell.fill('4242');
  await cell.blur();
  await phone.wait(150);
  assert.match(await chartXml(), /<c:v>4242<\/c:v>/);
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
  const made = await chartXml(), words = (part) => [...part.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(([, text]) => text).join('');
  assert.equal(words(made.match(/<c:title>.*?<\/c:title>/s)[0]), 'बिक्री 2026');
  assert.equal(words(all(made, 'c:valAx')[0]), 'रुपये');
  assert.equal(attribute(all(made, 'c:legend')[0], 'c:legendPos', 'val'), 't');
  assert.equal(number(all(made, 'c:dLbls')[0], 'c:showVal', 'val'), 1);
});

test('its ground, a series and one bar have colours of their own', async () => {
  await chart();
  await use('look-area', 'partFill');
  await pick('fillKind', 'fill-colour');
  await use('fillColour-FFFF00');
  await openMenuAgain('chart');
  await use('chartSeries', 'series-1', 'partFill', 'fillColour-0070C0');
  await openMenuAgain('chart');
  await use('chartSeries', 'series-0', 'seriesPoints', 'point-1', 'partFill', 'fillColour-FF0000');
  const made = await chartXml(), [first, second] = all(made, 'c:ser');
  assert.match(made.match(/<\/c:chart>\s*(<c:spPr.*?<\/c:spPr>)/s)[1], /ffff00/i);
  assert.match(second.match(/<c:spPr.*?<\/c:spPr>/s)[0], /0070c0/i);
  assert.match(all(first, 'c:dPt')[0], /ff0000/i);
});

test('its ground, its title and its legend are filled, each for itself', async () => {
  await chart();
  await pick('chartLegend', 'legend-right');
  await use('chartTitle');
  await enter('chartTitleText', 'बिक्री');
  for (const [id, colour] of Object.entries({ 'look-plot': 'FFFF00', 'look-title': '00B0F0', 'look-legend': '92D050' })) {
    await openMenuAgain('chart');
    await use(id, 'partFill');
    await pick('fillKind', 'fill-colour');
    await use(`fillColour-${colour}`);
  }
  const made = await chartXml();
  assert.match(made.match(/(<c:spPr(?:(?!<c:spPr).)*?<\/c:spPr>)\s*<\/c:plotArea>/s)[1], /ffff00/i);
  assert.match(made.match(/<c:title>.*?<\/c:title>/s)[0], /00b0f0/i);
  assert.match(all(made, 'c:legend')[0], /92d050/i);
});

test('it has a table of its numbers, trends, bars for errors, and bars of another width', async () => {
  await chart();
  await use('chartTable', 'tableShown');
  await openMenuAgain('chart');
  await use('chartTrend');
  await pick('trendKind', 'trend-line');
  await openMenuAgain('chart');
  await use('chartErrors');
  await pick('errorKind', 'error-percent');
  await openMenuAgain('chart');
  await use('chartForm');
  await enter('barGap', '40');
  const made = await chartXml(), many = all(made, 'c:ser').length;
  assert.equal(number(all(made, 'c:dTable')[0], 'c:showKeys', 'val'), 1);
  assert.equal(all(made, 'c:trendline').length, many);
  assert.equal(all(made, 'c:errBars').length, many);
  assert.equal(number(made, 'c:gapWidth', 'val'), 40);
});

test('it has a size and a place, and is a picture on the phone, too', async () => {
  await chart();
  if (await isOn('keepsRatio')) await use('keepsRatio');
  await enter('drawingWidth', '10');
  await enter('drawingX', '2');
  const [{ x, width }] = await things();
  near(width, 100, 0.2);
  near(x, 20, 0.2);
  await use('drawingSave');
  await message('सेव हो गई');
});

test('every part of these menus was used', async () => {
  for (const [id, make] of Object.entries({ picture, shape: () => shapes(RECT), chart })) {
    await make();
    assert.deepEqual(await phone.tooTight(), []);
    assert.deepEqual(await untested('#menu'), [], id);
  }
});
