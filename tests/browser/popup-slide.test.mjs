// The menu beside the chosen text, picture or table of a slide, or where a finger rests on it. All
// tests work in the same presentation, and each begins with one empty title slide.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
  FILE, at, caret, choose, clipboard, everyChoiceHasATest, hasKeyboard, isBeside, message, newestFile, offers, offersNothing, oneEditor, page, phone, putOnClipboard,
  restart, save, startNew, tap, tapTwice, watchKeyboard,
} from '../support/app.mjs';
import { pictures, slideText, tableText, textWith, unzip } from '../support/office.mjs';
import { bytesOf, dataUrl, findPicture, hasShape, jpegUrl, png } from '../support/picture.mjs';

oneEditor('slide');

const CARET = ['पेस्ट', 'शब्द चुनें', 'सब चुनें'];
const TEXT = ['काटें', 'कॉपी', 'पेस्ट', 'सब चुनें'];
const OBJECT = ['काटें', 'कॉपी', 'पेस्ट', 'हटाएँ'];

/** A place on the slide, in CSS pixels from its middle. */
async function onSlide(x, y) {
  const view = await page.locator('#id_main_view').boundingBox();
  return [view.x + view.width / 2 + x, view.y + view.height / 2 + y];
}
const TITLE = [0, -35], BESIDE = [-190, -95];
async function slide1(title) {
  await page.evaluate(() => {
    const api = window.Asc.editor;
    for (let count = api.getCountPages(); count > 0; count--) { api.goToPage(0); api.DeleteSlide(); }
    api.AddSlide();
  });
  await phone.wait(600);
  if (title === undefined) return;
  await phone.doubleTap(...await onSlide(...TITLE));
  await phone.wait(200);
  await phone.type(title);
  await phone.wait(600);
}
/** Where the only line of the title is on the screen. The caret goes to its end. */
async function titleLine() {
  await page.keyboard.press('Home');
  const start = await caret();
  await page.keyboard.press('End');
  const end = await caret();
  return { left: start.x, right: end.x, top: end.y, bottom: end.y + end.height };
}
const file = async () => { await save('slide'); return (await phone.files())[FILE.slide]; };
/** The texts of each slide, without the empty boxes. */
const inFile = async () => slideText(await file()).map((texts) => texts.filter(Boolean));
const slideXml = async () => unzip(await file()).xml('ppt/slides/slide1.xml');
const chosenText = () => page.evaluate(() => window.Asc.editor.asc_GetSelectedText());

test('two taps on a word choose it, and a finger that stays does too', async () => {
  await slide1('मेरा दोस्त आया');
  const line = await titleLine(), word = [(line.left + line.right) / 2, (line.top + line.bottom) / 2];
  for (const way of ['doubleTap', 'hold']) {
    await phone[way](...word);
    assert.deepEqual(await offers(), TEXT, way);
    assert.equal(await chosenText(), 'दोस्त', way);
    await isBeside(line);
    assert.equal(await hasKeyboard(), true);
    await phone.wait(600);
    await phone.hold(...word);
    assert.deepEqual(await offers(), TEXT);
    assert.equal(await chosenText(), 'दोस्त', 'what is chosen stays chosen under a finger that rests');
    await phone.wait(600);
    await phone.tap(line.right + 8, word[1]);
    assert.ok(await offersNothing(), way);
    await phone.wait(600);
  }
});

test('two taps choose the word under them, though the keyboard comes with the first one and moves the slide', async () => {
  await slide1('मेरा दोस्त आया');
  const before = await titleLine();
  await phone.wait(600);
  await phone.doubleTap((before.left + before.right) / 2, (before.top + before.bottom) / 2, async () => {
    await phone.setKeyboard(true);
    await phone.wait(100);
  });
  assert.deepEqual(await offers(), TEXT);
  assert.equal(await chosenText(), 'दोस्त');
  const now = await titleLine();
  assert.ok(now.bottom < before.top, `${before.top} → ${now.top}`);
  await phone.setKeyboard(false);
  await phone.wait(600);
});

test('the keyboard stays, whatever a finger does in the text', async () => {
  await slide1('मेरा दोस्त आया');
  const line = await titleLine(), word = [(line.left + line.right) / 2, (line.top + line.bottom) / 2];
  for (const way of ['tap', 'doubleTap', 'hold']) {
    const hasStayed = await watchKeyboard();
    await phone[way](...word);
    await phone.wait(600);
    assert.ok(await hasStayed(), way);
  }
});

test('a tap stays a tap when a busy phone tells late that the finger has gone', async () => {
  await slide1('मेरा दोस्त आया');
  const line = await titleLine(), word = [(line.left + line.right) / 2, (line.top + line.bottom) / 2];
  await phone.lateTap(...word);
  assert.ok(await offersNothing());
  assert.equal(await chosenText(), '');
  await phone.tap(...word);
  await phone.wait(90);
  await phone.lateTap(...word);
  assert.deepEqual(await offers(), TEXT, 'the second one of two');
  assert.equal(await chosenText(), 'दोस्त');
});

test('a tap at the caret brings the menu, for the word there and for everything', async () => {
  await slide1('मेरा दोस्त आया');
  const line = await titleLine();
  await tapTwice((line.left + line.right) / 2, (line.top + line.bottom) / 2);
  assert.deepEqual(await offers(), CARET);
  await choose('selectWord');
  assert.deepEqual(await offers(), TEXT);
  assert.equal(await chosenText(), 'दोस्त');
  await choose('selectAll');
  assert.deepEqual(await offers(), TEXT.slice(0, 3));
  await choose('cut');
  assert.equal((await clipboard()).trim(), 'मेरा दोस्त आया');
  assert.deepEqual(await inFile(), [[]]);
});

test('a finger that stays beside the text of a title chooses no word', async () => {
  await slide1('चाय');
  await phone.hold(...await onSlide(-110, TITLE[1]));
  assert.deepEqual(await offers(), CARET);
  await phone.type('गरम ');
  assert.deepEqual(await inFile(), [['गरम चाय']]);
});

test('a finger that stays on an empty title puts the caret there, and paste fills it', async () => {
  await slide1();
  await putOnClipboard({ 'text/plain': 'नमस्ते', 'text/html': '<p>सादा <b>मोटा</b></p>' });
  await phone.hold(...await onSlide(...TITLE));
  assert.deepEqual(await offers(), ['पेस्ट']);
  assert.equal(await hasKeyboard(), true);
  await choose('paste');
  await phone.wait(400);
  assert.deepEqual(await inFile(), [['सादा मोटा']]);
  assert.equal(textWith(await slideXml(), /<a:rPr [^>]*\bb="1"/), 'मोटा');
});

test('beside all boxes the menu comes where the finger is', async () => {
  await slide1('शीर्षक');
  const [x, y] = await onSlide(...BESIDE);
  await phone.tap(x, y);
  assert.ok(await offersNothing());
  await phone.tap(x, y);
  assert.deepEqual(await offers(), ['पेस्ट', 'सब चुनें']);
  await isBeside({ left: x, right: x, top: y, bottom: y });
  await choose('selectAll');
  assert.deepEqual(await offers(), OBJECT);
  await choose('delete');
  await phone.hold(x, y);
  await offers();
  assert.deepEqual(await inFile(), [[]]);
});

test('a picture: one tap chooses it, and it goes to another slide', async () => {
  await slide1('शीर्षक');
  await putOnClipboard({ 'text/html': `<img src="${dataUrl(png(320, 180))}">` });
  await phone.hold(...await onSlide(...BESIDE));
  await offers();
  await choose('paste');
  await phone.wait(500);
  await phone.tap(...await onSlide(...BESIDE));
  await phone.wait(600);
  const box = await findPicture(page);
  await phone.tap((box.left + box.right) / 2, (box.top + box.bottom) / 2);
  assert.deepEqual(await offers(), OBJECT);
  await isBeside(box);
  hasShape(box, 320, 180);
  assert.equal(await hasKeyboard(), false);
  await choose('cut');
  assert.equal(await findPicture(page), null);
  await tap('addSlide');
  await phone.wait(600);
  await phone.hold(...await onSlide(...BESIDE));
  await offers();
  await choose('paste');
  await phone.wait(500);
  const saved = await file();
  assert.equal(pictures(saved).length, 1);
  assert.match(unzip(saved).xml('ppt/slides/slide2.xml'), /<p:pic>/);
  assert.doesNotMatch(unzip(saved).xml('ppt/slides/slide1.xml'), /<p:pic>/);
});

test('the text in a table', async () => {
  await slide1();
  await page.evaluate(() => window.Asc.editor.put_Table(2, 2));
  await phone.wait(500);
  const first = await caret();
  await phone.tap(first.x + 4, first.y + first.height / 2);
  await phone.type('चाय');
  const { x, y, height } = await caret();
  await phone.hold(x - 8, y + height / 2);
  assert.deepEqual(await offers(), TEXT);
  assert.equal(await chosenText(), 'चाय');
  await isBeside({ left: x - 40, right: x, top: y, bottom: y + height });
  await choose('copy');
  await message('कॉपी हो गया');
  await page.keyboard.press('Tab');
  const next = await caret();
  await phone.wait(600);
  await phone.hold(next.x + 4, next.y + next.height / 2);
  assert.deepEqual(await offers(), ['पेस्ट']);
  await choose('paste');
  assert.deepEqual(tableText(await slideXml()), [['चाय', 'चाय'], ['', '']]);
});

test('the list of the slides has no menu, and does not open one for the slide', async () => {
  await slide1('मेरा दोस्त आया');
  const line = await titleLine(), { x, y } = await page.locator('#id_panel_thumbnails').boundingBox();
  await phone.doubleTap((line.left + line.right) / 2, (line.top + line.bottom) / 2);
  await offers();
  await phone.hold(x + 60, y + 50);
  assert.ok(await offersNothing());
  await phone.wait(600);
  await tapTwice(x + 60, y + 50);
  assert.ok(await offersNothing());
});

test('every button of the menu has a test', everyChoiceHasATest);

test('a picture that was moved and copied goes into another presentation as it was, also when the app was closed meanwhile', async () => {
  await slide1('शीर्षक');
  const photo = await jpegUrl(page, 320, 180);
  await putOnClipboard({ 'text/html': `<img src="${photo}">` });
  const paste = async () => {
    await phone.hold(...await onSlide(...BESIDE));
    await offers();
    await choose('paste');
    await phone.wait(500);
  };
  const choosePicture = async () => {
    await phone.tap(...await onSlide(...BESIDE));
    await phone.wait(600);
    await phone.tap(...await onSlide(0, 0));
    assert.deepEqual(await offers(), OBJECT);
  };
  await paste();
  await choosePicture();
  await choose('cut');
  await paste();
  await choosePicture();
  await choose('copy');
  await message('कॉपी हो गया');
  await restart();
  await startNew('slide');
  await paste();
  assert.ok(await findPicture(page));
  await tap('addSlide');
  await phone.wait(600);
  await paste();
  assert.ok(await findPicture(page));
  await save('slide');
  const saved = await newestFile();
  assert.deepEqual(pictures(saved).map((name) => unzip(saved).bytes(name)), [bytesOf(photo)]); // two of it, but one in the file
});
