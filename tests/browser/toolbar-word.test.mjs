// The buttons under a document. All tests work in the same one, and each begins with an empty page.
// What a button did is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { FILE, at, back, everyToolHasATest, isHome, isOn, middle, oneEditor, page, phone, save, start, tap, tool } from '../support/app.mjs';
import { paragraphs, pictures, tableText, textWith, unzip } from '../support/office.mjs';
import { photo, png, sizeOf } from '../support/picture.mjs';

oneEditor('word');

/** An empty page, with text on it, and the caret behind that. */
async function page1(...lines) {
  await start.word();
  await page.evaluate(() => {
    const api = window.Asc.editor;
    api.asc_EditSelectAll();
    api.asc_Remove();
    api.ClearFormating();
    api.put_ListType(0, -1);
  });
  await phone.wait(200);
  for (const [i, line] of lines.entries()) {
    if (i) await page.keyboard.press('Enter');
    await phone.type(line);
  }
  await phone.wait(200);
}
const file = async () => { await save('word'); return (await phone.files())[FILE.word]; };
const inFile = async () => paragraphs(await file());
const document = async () => unzip(await file()).xml('word/document.xml');
const chooseLine = async () => { await page.keyboard.press('Home'); await page.keyboard.press('Shift+End'); await phone.wait(100); };
const isOpen = () => page.locator('#panel').isVisible();

for (const [id, mark] of [['bold', 'b'], ['italic', 'i'], ['underline', 'u']])
  test(`${id} is for what is typed next, until the second tap`, async () => {
    await page1('सादा ');
    await tap(id);
    assert.equal(await isOn(id), true);
    await phone.type('खास');
    await tap(id);
    assert.equal(await isOn(id), false);
    await phone.type(' फिर');
    const [{ xml }] = await inFile();
    for (const tag of id === 'underline' ? [mark] : [mark, `${mark}Cs`]) // Word looks at the second one for Hindi
      assert.equal(textWith(xml, new RegExp(`<w:${tag}( w:val="(?!0|false|none)[^"]*")? ?/>`)), 'खास', tag);
  });

test('the buttons show what is at the caret', async () => {
  await page1('सादा ');
  await tap('bold');
  await phone.type('मोटा');
  await page.keyboard.press('Home');
  await phone.wait(200);
  assert.equal(await isOn('bold'), false);
  await page.keyboard.press('End');
  await phone.wait(200);
  assert.equal(await isOn('bold'), true);
});

test('the size of the chosen text', async () => {
  await page1('बड़ा');
  await chooseLine();
  assert.equal(await tool('size').innerText(), '11');
  await tap('size', 'size-24');
  assert.equal(await tool('size').innerText(), '24');
  assert.equal(await isOn('size-24'), true);
  const [{ xml }] = await inFile();
  assert.match(xml, /<w:sz w:val="48"[ /]*><w:szCs w:val="48"/);
});

test('the colour of the chosen text, and back to the usual one', async () => {
  await page1('लाल');
  await chooseLine();
  await tap('colour', 'colour-FF0000');
  assert.equal(await isOn('colour-FF0000'), true);
  assert.match((await inFile())[0].xml, /<w:color w:val="ff0000"/i);
  await tap('colour-auto');
  assert.equal(await isOn('colour-auto'), true);
  assert.doesNotMatch((await inFile())[0].xml, /<w:color w:val="ff0000"/i);
});

test('headings', async () => {
  await page1('शीर्षक', 'सादा');
  assert.equal(await tool('style').innerText(), 'सामान्य');
  await tap('style', 'heading2');
  assert.equal(await tool('style').innerText(), 'शीर्षक 2');
  await tap('heading3', 'normal', 'heading1');
  await page.keyboard.press('Enter');
  await phone.type('नीचे');
  await page.keyboard.press('ArrowUp');
  assert.deepEqual((await inFile()).map(({ style }) => style), [undefined, 'Heading 1', undefined]);
});

test('where the lines stand', async () => {
  await page1('बीच');
  await tap('align');
  for (const [id, value] of [['center', 'center'], ['right', 'right'], ['justify', 'both'], ['left', 'left']]) {
    await tap(id);
    assert.equal(await isOn(id), true);
    assert.equal((await document()).match(/<w:jc w:val="(\w+)"/)?.[1] ?? 'left', value);
  }
  await tap('right', 'right'); // the second tap takes it off
  assert.equal(await isOn('left'), true);
});

test('lists, and the end of a list', async () => {
  await page1('एक', 'दो');
  await tap('bullets');
  assert.equal(await isOn('bullets'), true);
  await page.keyboard.press('Enter');
  await phone.type('तीन');
  await tap('numbers');
  assert.deepEqual([await isOn('bullets'), await isOn('numbers')], [false, true]);
  assert.deepEqual((await inFile()).map(({ list }) => list), [undefined, 'bullet', 'decimal']);
  await tap('numbers');
  assert.equal(await isOn('numbers'), false);
  await page.keyboard.press('ArrowUp');
  await phone.wait(200);
  assert.equal(await isOn('bullets'), true);
  await tap('bullets');
  assert.deepEqual((await inFile()).map(({ list }) => list), [undefined, undefined, undefined]);
});

test('a paragraph moves in and out', async () => {
  const left = async () => Number((await document()).match(/<w:ind [^>]*w:left="(\d+)"/)?.[1] ?? 0);
  await page1('अंदर');
  await tap('indent', 'indent');
  assert.ok(Math.abs(await left() - 1417) < 3, `${await left()}`);
  await tap('outdent', 'outdent');
  assert.equal(await left(), 0);
});

test('a picture from the phone', async () => {
  await page1('तस्वीर');
  const chooser = page.waitForEvent('filechooser');
  await tap('picture');
  await (await chooser).setFiles({ name: 'फ़ोटो.png', mimeType: 'image/png', buffer: png(300, 200) });
  await phone.wait(800);
  const saved = await file();
  assert.equal(pictures(saved).length, 1);
  assert.match(unzip(saved).xml('word/document.xml'), /<wp:extent/);
});

test('a photo is turned the right way up and made smaller, and does not tell where it was taken', async () => {
  const camera = await photo(page, 3000, 2000);
  assert.deepEqual(await sizeOf(page, camera), [2000, 3000]);
  await page1('फ़ोटो');
  const chooser = page.waitForEvent('filechooser');
  await tap('picture');
  await (await chooser).setFiles({ name: 'IMG_1.jpg', mimeType: 'image/jpeg', buffer: camera });
  await phone.wait(1500);
  const saved = await file(), [picture] = pictures(saved).map(unzip(saved).bytes);
  assert.deepEqual(await sizeOf(page, picture), [1365, 2048]);
  assert.equal(Buffer.from(picture).includes('Exif'), false);
});

test('a table: the caret goes into what is new, and stays where it was when something is deleted', async () => {
  const cells = async () => tableText(await document());
  await page1('ऊपर');
  assert.equal(await tool('table').getAttribute('aria-expanded'), null);
  await tap('table');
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
  await tap('deleteRow', 'deleteRow'); // the last one: the caret stays in the table
  await phone.type('छ');
  assert.deepEqual(await cells(), [['क', 'छ', '']]);
  await tap('deleteTable');
  assert.deepEqual(await cells(), []);
  assert.equal(await isOpen(), false);
});

test('the page as it is printed, and back', async () => {
  await page1('पन्ना');
  const height = async () => { await phone.wait(500); return (await page.locator('#id_target_cursor').boundingBox()).height; };
  const big = await height();
  await tap('page');
  assert.equal(await isOn('page'), true);
  assert.ok(await height() < big * 0.6);
  await tap('page');
  assert.equal(await isOn('page'), false);
  assert.equal(await height(), big);
});

test('a panel closes with its button, with another one, with a tap on the page, and with the back key', async () => {
  await page1('पैनल');
  await tap('size');
  assert.deepEqual([await isOpen(), await tool('size').getAttribute('aria-expanded')], [true, 'true']);
  await tap('size');
  assert.deepEqual([await isOpen(), await tool('size').getAttribute('aria-expanded')], [false, 'false']);
  await tap('size', 'colour');
  assert.equal(await tool('size-24').count(), 0);
  await tap('bold');
  assert.equal(await isOpen(), false);
  await tap('bold', 'size');
  await phone.tap(...await at(0, 160));
  await phone.wait(500);
  assert.equal(await isOpen(), false);
  await tap('size');
  assert.equal(await back(), true);
  assert.equal(await isOpen(), false);
  await assert.rejects(Promise.race([isHome(), phone.wait(500).then(() => { throw new Error('still here'); })]), /still here/);
});

test('the buttons do not take the keyboard away, and what is half typed is not lost', async () => {
  await page1();
  await phone.compose('आधा');
  await tap('bold', 'size', 'size-12');
  await phone.type(' पूरा');
  assert.equal(await page.evaluate(() => document.activeElement.id), 'area_id');
  assert.equal((await inFile())[0].text, 'आधा पूरा');
});

test('a long press says what a button is for', async () => {
  await tool('bold').scrollIntoViewIfNeeded();
  const before = await isOn('bold');
  const { x, y, width, height } = await tool('bold').boundingBox();
  const device = await page.context().newCDPSession(page);
  await device.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: x + width / 2, y: y + height / 2 }] });
  await phone.wait(900);
  await device.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
  assert.equal(await page.locator('.toast').innerText(), 'मोटा');
  assert.equal(await isOn('bold'), before);
});

test('a tap stays a tap when a busy phone tells late that the finger has gone', async () => {
  await page1();
  await phone.lateTap(...await middle(tool('size')));
  assert.equal(await isOpen(), true);
  await tap('size');
});

test('every button has a name and a test', async () => {
  await page1();
  await tap('table');
  const reading = ['write'], letters = ['letterEnd', 'letterBefore', 'letterWhich', 'letterAfter'], drawing = ['drawEnd', 'pen1', 'pen2', 'pen3', 'pencil', 'highlighter', 'inkEraser', 'penLook'];
  await everyToolHasATest([...reading, ...letters, ...drawing]); // see menu-view, menu-mailings and menu-draw.test.mjs
});
