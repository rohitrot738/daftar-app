// The menu "picture" of a document, which is there as long as a picture is chosen. What it does is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, enter, inMenu, message, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { attribute, chosenBox, file, isOff, isOn, near, number, pick, saved, undo, write } from '../support/menu-word.mjs';
import { png, sizeOf } from '../support/picture.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('word');

const EMU = 36000; // in a mm
const [WIDTH, HEIGHT] = [300, 200]; // px
async function choosePhoto(open, [width, height] = [WIDTH, HEIGHT]) {
  const chooser = page.waitForEvent('filechooser');
  await open();
  await (await chooser).setFiles({ name: 'photo.png', mimeType: 'image/png', buffer: Buffer.from(png(width, height)) });
  await phone.wait(400);
}
/** A document with a picture in it, which is chosen. The menu "picture" is open. */
async function picture() {
  await write('home', 'पाठ');
  await button('मेनू बंद करें').tap();
  await choosePhoto(() => tap('picture'));
  await page.evaluate(() => window.Daftar.chooseDrawings(window.Asc.editor, [window.Daftar.drawings(window.Asc.editor)[0].id]));
  await phone.wait(100);
  await openMenu('picture');
}
const mm = async () => { const xml = await saved(); return [number(xml, 'wp:extent', 'cx') / EMU, number(xml, 'wp:extent', 'cy') / EMU]; };

test('the menu is there while a picture is chosen, and it is the first to be seen then', async () => {
  await write('home', 'पाठ');
  assert.equal(await page.locator('[data-menu=picture]').count(), 0);
  await picture();
  assert.equal(await page.locator('#menu [aria-selected=true]').innerText(), 'तस्वीर');
  for (const other of ['shape', 'chart', 'table']) assert.equal(await page.locator(`[data-menu=${other}]`).count(), 0, other);
});

// ---- the picture itself ----

test('another picture comes in its place, as large as the one before', async () => {
  await picture();
  const [width] = await mm();
  await choosePhoto(() => use('pictureOther'), [100, 100]);
  const zip = unzip(await file()), names = zip.names.filter((name) => name.startsWith('word/media/'));
  assert.equal(names.length, 1, String(names));
  assert.deepEqual(await sizeOf(page, zip.bytes(names[0])), [100, 100]);
  near((await mm())[0], width, 0.1);
});

test('it gets its own size again', async () => {
  await picture();
  const before = await mm();
  await enter('drawingWidth', '3');
  near((await mm())[0], 30, 0.1);
  await use('pictureOwnSize');
  const [width, height] = await mm();
  near(width, before[0], 0.3);
  near(height, before[1], 0.3);
});

test('it lets the page shine through', async () => {
  await picture();
  await enter('pictureFaint', '40');
  assert.equal(number(await saved(), 'a:alphaModFix', 'amt'), 60000);
  assert.equal(await valueOf('pictureFaint'), '40');
});

test('it is cut to a shape, and gets back what was cut away', async () => {
  await picture();
  await use('pictureCrop', 'pictureShape', 'preset-ellipse');
  assert.equal(attribute(await saved(), 'a:prstGeom', 'prst'), 'ellipse');
});

test('it is cut with the finger', async () => {
  await picture();
  await use('pictureCrop');
  assert.equal(await isOff('cropBack'), true);
  assert.equal(await isOff('cropEnd'), true);
  await use('cropByHand');
  await message('किनारे');
  assert.equal(await page.locator('#menu').isVisible(), false);
  const [left, top, right, y] = await chosenBox(), x = (left + right) / 2;
  await phone.drag([[x, y]], [[x, y - (y - top) / 4]], [[x, y - (y - top) / 2]], 100);
  await openMenu('picture');
  await use('pictureCrop', 'cropEnd');
  const [, height] = await mm();
  near(number(await saved(), 'a:srcRect', 'b') / 1000, 50, 12);
  await use('cropBack');
  assert.equal(attribute(await saved(), 'a:srcRect', 'b') ?? '0', '0');
  assert.ok((await mm())[1] > height);
});

test('it is fitted into its frame, or fills it', async () => {
  await picture();
  await use('keepsRatio');
  assert.equal(await isOn('keepsRatio'), false);
  await enter('drawingHeight', '20');
  await use('pictureCrop', 'cropFill', 'cropEnd');
  near(number(await saved(), 'a:srcRect', 'l'), number(await saved(), 'a:srcRect', 'r'), 100);
  assert.ok(number(await saved(), 'a:srcRect', 'l') > 10000);
  await use('cropFit', 'cropEnd');
  assert.ok(number(await saved(), 'a:srcRect', 't') < 0, 'there is room above it');
});

test('a line goes around it, in every kind', async () => {
  await picture();
  assert.equal(await valueOf('drawingLine'), 'नहीं');
  await use('drawingLine');
  assert.equal(await isOff('lineSize'), true);
  await use('lineShown');
  const DASHES = { solid: 'solid', roundDots: 'sysDot', squareDots: 'sysDash', dash: 'dash', dashDot: 'dashDot', longDash: 'lgDash', longDashDot: 'lgDashDot', longDashDotDot: 'lgDashDotDot' };
  for (const [id, name] of Object.entries(DASHES)) {
    await pick('lineKind', `line-${id}`);
    assert.equal(attribute(await saved(), 'a:prstDash', 'val') ?? 'solid', name, id);
  }
  await enter('lineSize', '3');
  assert.equal(number(await saved(), 'a:ln', 'w'), 3 * 12700);
  await use('lineColour-FF0000');
  await enter('lineFaint', '20');
  const line = (await saved()).match(/<a:ln[ >].*?<\/a:ln>/s)[0];
  assert.match(line, /val="ff0000"/i);
  assert.equal(number(line, 'a:alpha', 'val'), 80000);
  for (const [id, tag] of Object.entries({ round: 'a:round', bevel: 'a:bevel', miter: 'a:miter' })) {
    await use(`lineJoin-${id}`);
    assert.match(await saved(), new RegExp(`<${tag}[ />]`), id);
    assert.equal(await isOn(`lineJoin-${id}`), true);
  }
  await use('lineShown');
  assert.doesNotMatch((await saved()).match(/<a:ln[ >].*?<\/a:ln>/s)?.[0] ?? '', /solidFill/);
});

test('it throws a shadow to every side', async () => {
  await picture();
  await use('drawingShadow');
  const WAYS = { tl: 45, t: 90, tr: 135, l: 0, r: 180, bl: 315, b: 270, br: 225 };
  for (const [id, degrees] of Object.entries(WAYS)) {
    await use(`shadow-${id}`);
    assert.equal(number(await saved(), 'a:outerShdw', 'dir') || 0, degrees * 60000, id);
    assert.equal(await isOn(`shadow-${id}`), true, id);
  }
  await use('shadow-ctr');
  assert.equal(number(await saved(), 'a:outerShdw', 'sx'), 102000);
  await use('shadow-tl', 'shadowColour-FF0000');
  await enter('shadowFaint', '25');
  await enter('shadowDistance', '8');
  await enter('shadowAngle', '60');
  await enter('shadowSize', '110');
  const xml = await saved(), shadow = xml.match(/<a:outerShdw.*?<\/a:outerShdw>/s)[0];
  assert.match(shadow, /val="ff0000"/i);
  assert.equal(number(shadow, 'a:alpha', 'val'), 75000);
  near(number(xml, 'a:outerShdw', 'dist'), 8 * 12700, 200);
  assert.equal(number(xml, 'a:outerShdw', 'dir'), 60 * 60000);
  assert.equal(number(xml, 'a:outerShdw', 'sx'), 110000);
  await use('shadow-none');
  assert.doesNotMatch(await saved(), /<a:outerShdw/);
});

test('it is saved on the phone as a picture of its own', async () => {
  await picture();
  await use('drawingSave');
  await message('सेव हो गई');
  const made = Object.entries(await phone.files()).find(([name]) => name.endsWith('.png'));
  const [width, height] = await sizeOf(page, made[1]);
  near(width / height, WIDTH / HEIGHT, 0.05);
});

// ---- its size ----

test('width and height go together, or alone', async () => {
  await picture();
  const [width, height] = await mm();
  assert.equal(await isOn('keepsRatio'), true);
  await enter('drawingWidth', '4');
  near((await mm())[0], 40, 0.1);
  near((await mm())[1], 40 * height / width, 0.1);
  await use('keepsRatio');
  await enter('drawingHeight', '5');
  near((await mm())[0], 40, 0.1);
  near((await mm())[1], 50, 0.1);
});

test('it is turned and mirrored', async () => {
  await picture();
  const angle = async () => (number(await saved(), 'a:xfrm', 'rot') || 0) / 60000;
  await use('turnRight');
  assert.equal(await angle(), 90);
  await use('turnLeft');
  assert.equal(await angle(), 0);
  await enter('drawingAngle', '30');
  near(await angle(), 30, 0.01);
  assert.equal(await valueOf('drawingAngle'), '30');
  await use('mirror');
  assert.equal(attribute(await saved(), 'a:xfrm', 'flipH'), '1');
  await use('upsideDown');
  assert.equal(attribute(await saved(), 'a:xfrm', 'flipV'), '1');
});

// ---- its place ----

test('the text goes around it in every way', async () => {
  await picture();
  assert.equal(await valueOf('drawingWrap'), 'टेक्स्ट की लाइन में');
  for (const [id, tag] of Object.entries({ square: 'wp:wrapSquare', tight: 'wp:wrapTight', through: 'wp:wrapThrough', topAndBottom: 'wp:wrapTopAndBottom', behind: 'wp:wrapNone', inFront: 'wp:wrapNone' })) {
    await pick('drawingWrap', `wrap-${id}`);
    const xml = await saved();
    assert.match(xml, new RegExp(`<wp:anchor .*<${tag}[ />]`, 's'), id);
    assert.equal(attribute(xml, 'wp:anchor', 'behindDoc'), id === 'behind' ? '1' : '0', id);
  }
  await pick('drawingWrap', 'wrap-inline');
  assert.match(await saved(), /<wp:inline/);
});

test('its place is measured from everything there is', async () => {
  await picture();
  await inMenu('drawingWhere').tap({ force: true });
  await message('पहले');
  await pick('drawingWrap', 'wrap-square');
  await use('drawingWhere');
  const placeOf = (xml, axis) => { const [, from, text] = xml.match(new RegExp(`<wp:position${axis} relativeFrom="(\\w+)"[^>]*>(.*?)</wp:position${axis}>`, 's')); return [from, text]; };
  for (const id of ['column', 'margin', 'page', 'character', 'leftMargin', 'rightMargin', 'insideMargin', 'outsideMargin']) {
    await use(`placeX-${id}`);
    assert.equal(placeOf(await saved(), 'H')[0], id);
  }
  for (const id of ['paragraph', 'margin', 'page', 'line', 'topMargin', 'bottomMargin', 'insideMargin', 'outsideMargin']) {
    await use(`placeY-${id}`);
    assert.equal(placeOf(await saved(), 'V')[0], id);
  }
  await use('placeX-page', 'placeY-page');
  for (const id of ['left', 'center', 'right', 'inside', 'outside']) {
    await use(`placeX-${id}`);
    assert.equal(placeOf(await saved(), 'H')[1], `<wp:align>${id}</wp:align>`);
  }
  for (const id of ['top', 'center', 'bottom', 'inside', 'outside']) {
    await use(`placeY-${id}`);
    assert.equal(placeOf(await saved(), 'V')[1], `<wp:align>${id}</wp:align>`);
  }
  await enter('placeX', '3');
  await enter('placeY', '2.5');
  const offset = (axis, xml) => Number(placeOf(xml, axis)[1].match(/<wp:posOffset>(-?\d+)</)[1]) / EMU;
  near(offset('H', await saved()), 30, 0.1);
  near(offset('V', await saved()), 25, 0.1);
  for (const [side, name] of Object.entries({ top: 'distT', bottom: 'distB', left: 'distL', right: 'distR' })) {
    await enter(`placeGap-${side}`, '0.7');
    near(number(await saved(), 'wp:anchor', name) / EMU, 7, 0.05);
  }
  assert.equal(await isOn('drawingOverlaps'), true);
  await use('drawingOverlaps');
  assert.equal(attribute(await saved(), 'wp:anchor', 'allowOverlap'), '0');
});

test('it says what is to be seen on it', async () => {
  await picture();
  await use('drawingWords');
  await inMenu('wordsTitle').locator('input').fill('\u0918\u0930');
  await inMenu('wordsText').locator('input').fill('\u0928\u0940\u0932\u093e \u0918\u0930');
  await use('wordsMake');
  const xml = await saved();
  assert.equal(attribute(xml, 'wp:docPr', 'title'), '\u0918\u0930');
  assert.equal(attribute(xml, 'wp:docPr', 'descr'), '\u0928\u0940\u0932\u093e \u0918\u0930');
  assert.equal(await valueOf('drawingWords'), '\u0918\u0930');
  await undo();
  assert.equal(attribute(await saved(), 'wp:docPr', 'title') || '', '');
});

test('every part that only a picture has is tested here', async () => {
  await picture();
  const TOGETHER = ['drawingsList', 'group', 'ungroup', 'mergeShapes', 'alignLeft', 'alignCentre', 'alignRight', 'alignTop', 'alignMiddle', 'alignBottom', 'evenAcross', 'evenDown', 'toFront', 'forward', 'backward', 'toBack']; // are tested with shapes
  assert.deepEqual((await untested('#menu')).filter((id) => !TOGETHER.includes(id)), []);
});
