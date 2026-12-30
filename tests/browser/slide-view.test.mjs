// The menus "view" and "master" of a presentation, its sections, and all slides small. What they do is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, enter, fill, inMenu, oneEditor, openMenu, page, phone, tap, untested, use, valueOf } from '../support/app.mjs';
import { attribute, drawingsOn, file, isOff, isOn, near, saved, slides, slidesOf, undo, write } from '../support/menu-slide.mjs';
import { unzip } from '../support/office.mjs';

oneEditor('slide');

/** Slides with a title each. The last one is the open one. */
async function deck(menu, ...titles) {
  await write(null, titles[0]);
  for (const title of titles.slice(1)) {
    await tap('addSlide');
    await phone.wait();
    await phone.type(title);
  }
  await openMenu(menu);
}
const goTo = (place) => page.evaluate((place) => window.Asc.editor.goToPage(place), place);
const chosen = () => page.evaluate(() => window.Daftar.slides(window.Asc.editor).flatMap((slide, i) => (slide.isChosen ? [i] : [])));
const textOf = (xml) => [...xml.matchAll(/<a:t>([^<]*)/g)].map(([, text]) => text).join('');
const titles = async () => (await slides()).map(({ xml }) => textOf(xml));

// ---- sections ----

/** Of the saved file: [name, ...titles of its slides] */
async function sections() {
  const bytes = await file(), xml = unzip(bytes).xml('ppt/presentation.xml'), names = slidesOf(bytes).map(({ xml }) => textOf(xml));
  const ids = [...xml.matchAll(/<p:sldId\s[^>]*?\bid="(\d+)"/g)].map(([, id]) => id);
  return [...xml.matchAll(/<p14:section name="([^"]*)".*?<\/p14:section>/gs)].map(([all, name]) => [name, ...[...all.matchAll(/<p14:sldId id="(\d+)"/g)].map(([, id]) => names[ids.indexOf(id)])]);
}
async function newSection(name) {
  await use('sectionNew');
  await fill('sectionNewName', name);
  await use('sectionMake');
}

test('sections: new ones from the open slide on, another name, and slides that come later', async () => {
  await deck('home', 'एक', 'दो', 'तीन', 'चार');
  await goTo(1);
  await use('sections');
  await newSection('बीच');
  assert.deepEqual(await sections(), [['शुरू की स्लाइडें', 'एक'], ['बीच', 'दो', 'तीन', 'चार']]);
  await goTo(3);
  await newSection('अंत & "और"');
  await use('section-1');
  await enter('sectionName', 'शुरू');
  await back();
  assert.deepEqual(await sections(), [['शुरू', 'एक'], ['बीच', 'दो', 'तीन'], ['अंत &amp; &quot;और&quot;', 'चार']]);
  await use('section-2');
  await use('sectionGo');
  assert.deepEqual(await chosen(), [1]);
  await use('sectionChoose');
  assert.deepEqual(await chosen(), [1, 2]);
  await back();
  await goTo(1);
  await tap('copySlide');
  assert.deepEqual(await sections(), [['शुरू', 'एक'], ['बीच', 'दो', 'दो', 'तीन'], ['अंत &amp; &quot;और&quot;', 'चार']]);
  await undo();
});

test('a whole section goes to another place, or away, with its slides or without', async () => {
  await deck('home', 'एक', 'दो', 'तीन', 'चार');
  await goTo(2);
  await use('sections');
  await newSection('बाद में');
  await use('section-2');
  assert.equal(await isOff('sectionLater'), true);
  await use('sectionEarlier');
  assert.deepEqual(await sections(), [['बाद में', 'तीन', 'चार'], ['शुरू की स्लाइडें', 'एक', 'दो']]);
  await undo();
  assert.deepEqual(await sections(), [['शुरू की स्लाइडें', 'एक', 'दो'], ['बाद में', 'तीन', 'चार']]);
  await back();
  await use('section-1', 'sectionLater');
  assert.deepEqual(await titles(), ['तीन', 'चार', 'एक', 'दो']);
  await undo();
  await back();
  await use('section-2', 'sectionRemoveSlides');
  assert.deepEqual(await sections(), [['शुरू की स्लाइडें', 'एक', 'दो']]);
  await undo();
  assert.deepEqual(await titles(), ['एक', 'दो', 'तीन', 'चार']);
  await use('section-2', 'sectionRemove');
  assert.deepEqual(await sections(), [['शुरू की स्लाइडें', 'एक', 'दो', 'तीन', 'चार']]);
  await use('sectionsRemove');
  assert.deepEqual(await sections(), []);
  assert.deepEqual(await titles(), ['एक', 'दो', 'तीन', 'चार']);
});

// ---- all slides small ----

const small = (i) => page.locator(`.sorter .slide[data-slide="${i}"]`);
const isLifted = () => page.locator('.sorter .lifted').waitFor(); // later than usual while the pictures are being painted
/** Not before the sheet has come to rest: it comes from below. */
async function middleOf(element) {
  await page.waitForFunction(() => document.querySelector('.sorter').closest('dialog').getAnimations().length === 0);
  const { x, y, width, height } = await element.boundingBox();
  return [x + width / 2, y + height / 2, width, height];
}

test('all slides small: to one of them, and one to another place', async () => {
  await deck('view', 'एक', 'दो', 'तीन');
  await use('slidesSmall');
  await page.locator('.sorter .slide img[src]').nth(2).waitFor();
  assert.equal(await small(2).getAttribute('aria-current'), 'true');
  await small(1).tap();
  await page.locator('.sorter').waitFor({ state: 'detached' });
  assert.deepEqual(await chosen(), [1]);
  await openMenu('view');
  await use('slidesSmall');
  const [x, y] = await middleOf(small(2)), [toX, toY, width] = await middleOf(small(0));
  await phone.drag([[x, y]], isLifted, [[(x + toX) / 2, (y + toY) / 2]], [[toX - width / 4, toY]], 200);
  await phone.wait();
  assert.deepEqual(await chosen(), [0]);
  await page.getByRole('button', { name: 'बंद करें' }).last().tap();
  assert.deepEqual(await titles(), ['तीन', 'एक', 'दो']);
  await undo();
  assert.deepEqual(await titles(), ['एक', 'दो', 'तीन']);
});

test('a slide that is let go at once lies where the finger was last', async () => {
  await deck('view', 'एक', 'दो', 'तीन');
  await use('slidesSmall');
  const [x, y] = await middleOf(small(2)), [toX, toY, width] = await middleOf(small(0));
  await phone.drag([[x, y]], isLifted, [[toX - width / 4, toY]]);
  await phone.wait();
  assert.deepEqual(await chosen(), [0]);
  await small(1).tap(); // and the next tap is one again
  await page.locator('.sorter').waitFor({ state: 'detached' });
  assert.deepEqual(await chosen(), [1]);
});

test('a slide that is let go between two others goes to the nearest one, and at its own place it stays', async () => {
  await deck('view', 'एक', 'दो', 'तीन');
  await use('slidesSmall');
  const [x, y] = await middleOf(small(2)), [toX, toY, width, height] = await middleOf(small(0));
  await phone.drag([[x, y]], isLifted, [[toX, toY]], [[x + 5, y + 5]], 200);
  await phone.wait();
  assert.deepEqual(await chosen(), [2]);
  await phone.drag([[x, y]], isLifted, [[toX - width / 4, toY + height / 2 + 3]], 200);
  await phone.wait();
  assert.deepEqual(await chosen(), [0]);
  await page.getByRole('button', { name: 'बंद करें' }).last().tap();
  assert.deepEqual(await titles(), ['तीन', 'एक', 'दो']);
});

test('sections fold among the small slides', async () => {
  await deck('home', 'एक', 'दो', 'तीन');
  await goTo(1);
  await use('sections');
  await newSection('बाकी');
  await back();
  await openMenu('view');
  await use('slidesSmall');
  await page.locator('.sorter [data-section="2"]').tap();
  assert.equal(await page.locator('.sorter .slide').count(), 1);
  await page.locator('.sorter [data-section="2"]').tap();
  assert.equal(await page.locator('.sorter .slide').count(), 3);
  await back();
});

// ---- how it is shown ----

test('only the text of the slides, and to one of them', async () => {
  await deck('view', 'एक 🏠', 'दो');
  await use('slideOutline');
  assert.match(await inMenu('outline-1').innerText(), /एक 🏠/);
  await use('outline-1');
  assert.deepEqual(await chosen(), [0]);
  assert.equal(await isOn('outline-1'), true);
});

test('how large the slide is', async () => {
  await deck('view', 'एक');
  await use('zoom100');
  assert.equal(await valueOf('zoom'), '100');
  await enter('zoom', '150');
  assert.equal(await page.evaluate(() => window.Daftar.zoom(window.Asc.editor)), 150);
  await use('zoomSlide');
  const whole = Number(await valueOf('zoom'));
  assert.ok(whole < 100, String(whole));
  await use('zoomSlideWidth');
  assert.ok(Number(await valueOf('zoom')) >= whole);
  await use('zoomSlide');
});

test('notes below the slide, written there', async () => {
  await deck('view', 'एक');
  await use('notesPane');
  assert.equal(await isOn('notesPane'), true);
  await back();
  await phone.wait(); // the slide and its notes get the room of the menu
  const { x, y, width } = await page.locator('#id_panel_notes').boundingBox();
  await phone.tap(x + width / 2, y + 20);
  await page.waitForFunction(() => window.Daftar.isInNotes(window.Asc.editor));
  await phone.type('यह धीरे बोलना है');
  assert.match((await slides())[0].notes, /यह धीरे बोलना है/);
  await openMenu('view');
  await use('notesPane');
  assert.equal(await isOn('notesPane'), false);
});

test('the grid, the ruler, and lines that help', async () => {
  await deck('view', 'एक');
  for (const id of ['ruler', 'slideGrid', 'snapGrid', 'snapThings']) {
    const was = await isOn(id);
    await use(id);
    assert.equal(await isOn(id), !was, id);
    await use(id);
  }
  await enter('gridStep', '0.5');
  assert.equal(await valueOf('gridStep'), '0.5');
  await use('guides', 'guidesRemove');
  await use('guideUpright', 'guideAcross');
  assert.equal(await isOn('guidesShown'), true);
  await use('guidesShown');
  assert.equal(await isOn('guidesShown'), false);
  await use('guide-1');
  await enter('guidePlace', '5');
  assert.equal(await valueOf('guidePlace'), '5');
  const guides = () => page.evaluate(() => window.Daftar.guides(window.Asc.editor).map(({ isUpright, place }) => [isUpright, place]));
  near((await guides())[0][1], 50, 0.1);
  await use('guideRemove');
  assert.deepEqual((await guides()).map(([isUpright]) => isUpright), [false]);
});

// ---- masters and layouts ----

const parts = async (folder) => { const { names, xml } = unzip(await file()); return names.filter((name) => new RegExp(`ppt/${folder}/[^/]*\\.xml$`).test(name)).map(xml); };
const nameIn = (xml) => attribute(xml, 'p:cSld', 'name');

test('the master and its layouts: names, a new one, places on it, and back', async () => {
  await deck('view', 'एक');
  await use('viewMaster');
  assert.equal(await page.locator('[data-menu="slideShow"]').count(), 0);
  await openMenu('master');
  await use('masterList');
  const count = await page.locator('#menu [data-tool^="master-"]').count();
  await use('master-1');
  await back();
  assert.equal(await isOff('layoutTitle'), true);
  await use('layoutNew');
  await enter('masterName', 'मेरा लेआउट');
  await use('layoutTitle', 'layoutFooter');
  for (const id of ['emptyBox-picture', 'placeUpright']) {
    await use('addPlace', id);
    await openMenu('master'); // the first one is chosen now, and has a menu of its own
  }
  const mine = (await parts('slideLayouts')).find((xml) => nameIn(xml) === 'मेरा लेआउट');
  assert.ok(mine);
  const boxes = drawingsOn(mine).map(({ xml }) => xml.match(/<p:ph[^>]*>/)?.[0]);
  assert.ok(boxes.some((box) => /type="pic"/.test(box)) && boxes.some((box) => /orient="vert"/.test(box)), boxes.join());
  assert.equal(new Set(boxes.map((box) => box.match(/idx="(\d+)"/)?.[1] ?? '0')).size, boxes.length, 'each has a number of its own');
  assert.equal(boxes.some((box) => /type="(title|ftr|dt|sldNum)"/.test(box)), await isOn('layoutTitle') || await isOn('layoutFooter'));
  await use('masterCopy');
  assert.equal((await parts('slideLayouts')).filter((xml) => /मेरा लेआउट/.test(nameIn(xml))).length, 2);
  await use('masterRemove');
  await use('masterNew');
  assert.equal((await parts('slideMasters')).length, 2);
  await use('masterRemove');
  assert.equal((await parts('slideMasters')).length, 1);
  await use('masterClose');
  assert.equal(await page.locator('[data-menu="master"]').count(), 0);
  await openMenu('view');
  assert.equal(await isOn('viewSlides'), true);
  assert.deepEqual(await titles(), ['एक']);
  assert.ok(count > 5);
});

test('while the master is open, what is about slides has to wait', async () => {
  await deck('view', 'एक');
  await use('viewMaster');
  await openMenu('home');
  assert.equal(await isOff('newSlide'), true);
  await openMenu('insert');
  assert.equal(await inMenu('addVideo').count(), 0);
  await openMenu('view');
  assert.equal(await isOff('slidesSmall'), true);
  await use('viewSlides');
  await openMenu('slideShow');
});

test('nothing in the menus is without a test', async () => {
  await deck('view', 'एक');
  assert.deepEqual(await untested('#menu'), []);
  await use('viewMaster');
  await openMenu('master');
  assert.deepEqual(await untested('#menu'), []);
  await use('masterClose');
  assert.ok(await saved());
});
