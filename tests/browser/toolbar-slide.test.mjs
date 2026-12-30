// The buttons under a presentation, the list of its slides and the slide show. All tests work in the
// same one, and each begins with one empty title slide. What a button did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { FILE, at, back, button, caret, everyToolHasATest, isOn, lookAtMenus, middle, oneEditor, openMenu, page, phone, save, start, tap, tool, use } from '../support/app.mjs';
import { pictures, slideText, tableText, textWith, unzip } from '../support/office.mjs';
import { png } from '../support/picture.mjs';

oneEditor('slide');

/** One empty title slide, or with a title and the caret behind it. */
async function slide1(title) {
  await page.evaluate(() => {
    const api = window.Asc.editor;
    for (let count = api.getCountPages(); count > 0; count--) { api.goToPage(0); api.DeleteSlide(); }
    api.AddSlide();
  });
  await phone.wait();
  if (title === undefined) return;
  await start.slide();
  await phone.wait(200);
  await phone.type(title);
  await phone.wait(200);
}
const file = async () => { await save('slide'); return (await phone.files())[FILE.slide]; };
const inFile = async () => slideText(await file());
const slide = async (number = 1) => unzip(await file()).xml(`ppt/slides/slide${number}.xml`);
const titles = async () => (await inFile()).map(([title]) => title);
const chooseLine = async () => { await page.keyboard.press('Home'); await page.keyboard.press('Shift+End'); await phone.wait(100); };
const isOff = async (id) => await tool(id).getAttribute('aria-disabled') === 'true';
const now = () => page.evaluate(() => window.Asc.editor.getCurrentPage());
const list = () => page.locator('#id_panel_thumbnails');
/** Taps on a slide in the list below the open one. */
async function openSlide(number) {
  const { x, y } = await list().boundingBox();
  await phone.tap(x + 60 + (number - 1) * 121, y + 50);
  await phone.wait();
}
/** Taps on the slide, beside all boxes. */
const tapBeside = async () => { await phone.tap(...await at(-190, 200)); await phone.wait(); };
/** Taps on one of the four buttons in the empty box of a slide with a title and a text: how far it is from their middle. */
async function tapInBox(across, down) {
  const view = await page.locator('#id_main_view').boundingBox();
  await phone.tap(view.x + view.width / 2 + across, view.y + view.height / 2 + 22 + down);
}

test('a slide is added after the open one, copied and deleted, also the only one', async () => {
  await slide1('एक');
  await tap('copySlide');
  assert.deepEqual(await titles(), ['एक', 'एक']);
  assert.equal(await now(), 1);
  await openSlide(1);
  await tap('addSlide');
  await phone.wait();
  assert.equal(await now(), 1);
  assert.deepEqual(await titles(), ['एक', '', 'एक']);
  await tap('deleteSlide');
  assert.deepEqual(await titles(), ['एक', 'एक']);
  await tap('deleteSlide', 'deleteSlide');
  assert.deepEqual(await titles(), []);
  await tap('addSlide');
  assert.deepEqual(await titles(), ['']);
});

test('without a slide there is nothing to copy, delete or show, and the button says so', async () => {
  await slide1();
  await tap('deleteSlide');
  for (const id of ['copySlide', 'deleteSlide', 'show']) {
    assert.equal(await isOff(id), true, id);
    await tool(id).scrollIntoViewIfNeeded();
    await phone.tap(...await middle(tool(id)));
    assert.equal(await page.locator('.toast').innerText(), 'पहले स्लाइड जोड़ें।');
  }
  await tap('addSlide');
  assert.equal(await isOff('copySlide'), false);
});

for (const [id, mark] of [['bold', 'b="1"'], ['italic', 'i="1"'], ['underline', 'u="sng"']])
  test(`${id} is for what is typed next, until the second tap`, async () => {
    await slide1('सादा ');
    await tap(id);
    assert.equal(await isOn(id), true);
    await phone.type('खास');
    await tap(id);
    assert.equal(await isOn(id), false);
    await phone.type(' फिर');
    assert.equal(textWith(await slide(), new RegExp(`<a:rPr [^>]*${mark}`)), 'खास');
  });

test('the size of the chosen text', async () => {
  await slide1('छोटा');
  await chooseLine();
  assert.equal(await tool('size').innerText(), '60');
  await tap('size');
  assert.equal(await isOn('size-60'), true);
  await tap('size-24');
  assert.equal(await tool('size').innerText(), '24');
  assert.match(await slide(), /<a:rPr [^>]*sz="2400"/);
});

test('the colour of the chosen text, and back to the one of the design', async () => {
  await slide1('लाल');
  await chooseLine();
  await tap('colour');
  assert.equal(await isOn('colour-auto'), true);
  await tap('colour-FF0000');
  assert.equal(await isOn('colour-FF0000'), true);
  assert.match(await slide(), /<a:rPr[^>]*><a:solidFill><a:srgbClr val="FF0000"/);
  await tap('colour-auto');
  assert.equal(await isOn('colour-auto'), true);
  assert.match(await slide(), /<a:rPr[^>]*><a:solidFill><a:schemeClr val="tx1"(\/>|><\/a:schemeClr>)/);
});

test('where the lines stand', async () => {
  await slide1('बीच');
  await tap('align');
  assert.equal(await isOn('center'), true, 'a title stands in the middle');
  for (const [id, value] of [['right', 'r'], ['left', 'l'], ['center', 'ctr']]) {
    await tap(id);
    assert.equal(await isOn(id), true);
    assert.equal((await slide()).match(/<a:pPr [^>]*algn="(\w+)"/)?.[1], value);
  }
  assert.equal(await tool('justify').count(), 0);
});

test('bullets, and the end of a list', async () => {
  const kind = async () => (await slide()).match(/<a:bu(Char|None)\b/)?.[1];
  await slide1('सूची');
  assert.equal(await isOn('bullets'), false);
  await tap('bullets');
  assert.equal(await isOn('bullets'), true);
  assert.equal(await kind(), 'Char');
  await tap('bullets');
  assert.equal(await isOn('bullets'), false);
  assert.notEqual(await kind(), 'Char');
});

test('a picture from the phone, on a slide and in an empty box', async () => {
  const choose = async (action) => {
    const chooser = page.waitForEvent('filechooser');
    await action();
    await (await chooser).setFiles({ name: 'फ़ोटो.png', mimeType: 'image/png', buffer: png(300, 200) });
    await phone.wait(800);
  };
  await slide1();
  await choose(() => tap('picture'));
  let saved = await file();
  assert.equal(pictures(saved).length, 1);
  assert.match(unzip(saved).xml('ppt/slides/slide1.xml'), /<p:pic>/);
  await tapBeside();
  await tap('addSlide');
  await phone.wait();
  await choose(() => tapInBox(-25, 25));
  saved = unzip(await file()).xml('ppt/slides/slide2.xml');
  assert.match(saved, /<p:pic>.*<p:ph [^>]*idx="1"/s);
});

test('a table: written in, longer, wider, and away again', async () => {
  const cells = async () => tableText(await slide());
  await slide1();
  await tap('table');
  await phone.wait(500);
  const first = await caret();
  await phone.tap(first.x + 4, first.y + first.height / 2);
  await phone.type('क');
  assert.deepEqual(await cells(), [['क', '', ''], ['', '', ''], ['', '', '']]);
  await tap('table', 'rowBelow');
  await phone.type('ख');
  await tap('columnRight');
  await phone.type('ग');
  assert.deepEqual(await cells(), [['क', '', '', ''], ['ख', 'ग', '', ''], ['', '', '', ''], ['', '', '', '']]);
  await tap('deleteRow');
  await phone.type('घ');
  assert.deepEqual(await cells(), [['क', '', '', ''], ['', 'घ', '', ''], ['', '', '', '']]);
  await tap('deleteColumn');
  await phone.type('च');
  assert.deepEqual(await cells(), [['क', '', ''], ['', 'च', ''], ['', '', '']]);
  await tap('deleteTable');
  assert.deepEqual(await cells(), []);
  assert.equal(await page.locator('#panel').isVisible(), false);
});

test('a table in an empty box', async () => {
  await slide1();
  await tap('addSlide');
  await phone.wait();
  await tapInBox(-25, -25);
  await phone.wait(500);
  await phone.type('क');
  const xml = await slide(2);
  assert.deepEqual(tableText(xml), [['क', '', ''], ['', '', ''], ['', '', '']]);
  assert.match(xml, /<p:graphicFrame>.*?<p:ph [^>]*idx="1"/s);
});

test('the buttons for text are off until a text is chosen, and say what to do', async () => {
  await slide1('मोटा');
  await tap('bold');
  assert.equal(await isOff('bold'), false);
  await tapBeside();
  for (const id of ['bold', 'italic', 'underline', 'size', 'colour', 'bullets', 'align']) {
    assert.equal(await isOff(id), true, id);
    assert.notEqual(await isOn(id), true, id);
    await tool(id).scrollIntoViewIfNeeded();
    await phone.tap(...await middle(tool(id)));
    assert.equal(await page.locator('.toast').innerText(), 'पहले टेक्स्ट पर टैप करें।');
  }
  assert.equal(await page.locator('#panel').isVisible(), false);
});

test('a panel closes with a tap in the text', async () => {
  await slide1('पैनल');
  await tap('size');
  const { x, y, width, height } = await page.locator('#id_main_view').boundingBox();
  await phone.tap(x + width / 2, y + height / 2 - 35);
  await phone.wait(500);
  assert.equal(await page.locator('#panel').isVisible(), false);
  assert.equal(await isOff('size'), false);
});

test('a panel goes away with the text that it was for', async () => {
  await slide1('गायब');
  await tap('size');
  await page.evaluate(() => window.Asc.editor.DeleteSlide());
  await phone.wait();
  assert.equal(await page.locator('#panel').isVisible(), false);
});

test('all menus open in a presentation without slides, and it gets one', async () => {
  await slide1();
  await page.evaluate(() => window.Asc.editor.DeleteSlide());
  await phone.wait();
  await lookAtMenus();
  await openMenu('home');
  await use('newSlide', 'layout-1');
  await phone.wait(300);
  assert.equal(await page.evaluate(() => window.Daftar.slides(window.Asc.editor).length), 1);
  await button('मेनू बंद करें').tap();
});

test('the list of the slides: open, away with its button, and while the keyboard is there', async () => {
  const { width, height } = page.viewportSize();
  await slide1('सूची');
  assert.deepEqual([await list().isVisible(), await isOn('slides')], [true, true]);
  await tap('slides');
  assert.deepEqual([await list().isVisible(), await isOn('slides')], [false, false]);
  await tap('slides');
  assert.deepEqual([await list().isVisible(), await isOn('slides')], [true, true]);
  await page.setViewportSize({ width, height: height - 300 }); // the keyboard opens
  await phone.wait();
  assert.deepEqual([await list().isVisible(), await isOn('slides')], [false, false]);
  await page.setViewportSize({ width, height });
  await phone.wait();
  assert.deepEqual([await list().isVisible(), await isOn('slides')], [true, true]);
  await page.setViewportSize({ width: height, height: width }); // the phone lies on its side
  await phone.wait();
  const box = await list().boundingBox(), holder = await page.locator('#holder').boundingBox();
  assert.deepEqual([Math.round(box.width), Math.round(box.height)], [124, Math.round(holder.height)]);
  await page.setViewportSize({ width, height });
  await phone.wait();
  assert.equal(Math.round((await list().boundingBox()).height), 92);
});

test('without the list the buttons are for the open slide, too', async () => {
  await slide1('पहली');
  await tap('addSlide'); // while writing: the keyboard is there, and the list is not
  await phone.wait(100);
  await phone.type('दूसरी');
  await tap('deleteSlide');
  await phone.wait(100);
  assert.deepEqual(await titles(), ['पहली']);
  await tap('slides');
  if (await isOn('slides')) await tap('slides');
  await tap('addSlide');
  await tap('copySlide');
  await tap('addSlide');
  assert.equal(await now(), 3);
  await page.evaluate(() => window.Asc.editor.goToPage(1));
  await tap('deleteSlide');
  await tap('deleteSlide');
  assert.deepEqual(await titles(), ['पहली', '']);
  await button('पहले जैसा करें').tap();
  await phone.wait(100);
  assert.equal((await inFile()).length, 3);
  await tap('deleteSlide');
  assert.deepEqual(await titles(), ['पहली', '']);
  await tap('slides');
});

test('the button for the list puts the keyboard away when that takes the room', async () => {
  const { width, height } = page.viewportSize();
  await slide1('सूची');
  await page.setViewportSize({ width, height: height - 300 });
  await phone.wait();
  assert.equal(await page.evaluate(() => document.activeElement.id), 'area_id');
  await tap('slides');
  assert.deepEqual([await list().isVisible(), await isOn('slides')], [true, true]);
  assert.notEqual(await page.evaluate(() => document.activeElement.id), 'area_id');
  await page.setViewportSize({ width, height });
  await phone.wait();
  assert.equal(await list().isVisible(), true);
});

test('the keyboard is there only while there is a text to write in', async () => {
  const isThere = () => page.evaluate(() => document.activeElement.id === 'area_id');
  await slide1('एक');
  assert.equal(await isThere(), true);
  await tap('copySlide');
  assert.equal(await isThere(), false, 'nothing is chosen on the copy');
  await start.slide();
  await phone.wait(300);
  assert.equal(await isThere(), true);
  await tapBeside();
  assert.equal(await isThere(), false);
  await tap('addSlide');
  assert.equal(await isThere(), false);
});

test('a slide that is added while writing takes the next words as its title', async () => {
  await slide1('एक');
  await tap('addSlide');
  assert.equal(await isOff('bold'), false, 'the caret is in the title');
  await phone.type('दो');
  assert.deepEqual(await titles(), ['एक', 'दो']);
});

test('the slide show begins with the open slide: tap, swipe, and the back key ends it', async () => {
  await page.evaluate(() => window.Asc.editor.asc_registerCallback('asc_onDemonstrationSlideChanged', (number) => { window.shown = number; }));
  const shown = async () => { await phone.wait(500); return page.evaluate(() => window.shown); };
  const show = () => page.locator('#show');
  await slide1('एक');
  await tap('copySlide', 'copySlide');
  await openSlide(2);
  await tap('show');
  assert.equal(await shown(), 1);
  assert.equal(await page.evaluate(() => window.daftarScreen), 'landscape');
  assert.deepEqual(await show().boundingBox(), { x: 0, y: 0, ...page.viewportSize() });
  assert.match(await page.getByRole('dialog').innerText(), /वापस/);
  await phone.drag([[100, 400]], [[200, 400]], [[300, 400]]);
  assert.equal(await shown(), 0);
  await phone.drag([[300, 400]], [[200, 400]], [[100, 400]]);
  assert.equal(await shown(), 1);
  await phone.tap(200, 400);
  assert.equal(await shown(), 2);
  await page.keyboard.press('ArrowLeft'); // a remote control
  assert.equal(await shown(), 1);
  assert.equal(await back(), true);
  await phone.wait();
  assert.equal(await show().count(), 0);
  assert.equal(await page.evaluate(() => window.daftarScreen), null);
  assert.equal(await now(), 1);
  assert.deepEqual(await titles(), ['एक', 'एक', 'एक']);
});

test('after the last slide one more tap ends the show', async () => {
  await slide1('एक');
  await tap('show');
  await phone.wait(500);
  await phone.tap(200, 400);
  await phone.wait(500);
  assert.equal(await page.locator('#show').count(), 1, 'the page that says that it is over');
  await phone.tap(200, 400);
  await phone.wait(500);
  assert.equal(await page.locator('#show').count(), 0);
  assert.equal(await page.evaluate(() => window.daftarScreen), null);
});

test('the show leaves the text and the keyboard alone', async () => {
  await slide1();
  await start.slide();
  await phone.wait(200);
  await phone.compose('आधा');
  await tap('show');
  await phone.wait(500);
  await back();
  await phone.wait();
  assert.notEqual(await page.evaluate(() => document.activeElement.id), 'area_id', 'no keyboard after the show');
  assert.deepEqual(await titles(), ['आधा']);
  await button('सेव').waitFor();
});

test('every button has a name and a test', async () => {
  await slide1();
  await tap('table');
  await everyToolHasATest();
});
