// The menu beside what is chosen in a document: when it comes, where it is, and what its buttons do.
// All tests work in the same document, and each begins with an empty page.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
  FILE, at, back, button, caret, choose, clipboard, everyChoiceHasATest, fill, isBeside, isHome, menu, message, newestFile, offers, offersNothing, oneEditor, page, phone, putOnClipboard,
  restart, save, start, startNew, tap, tapTwice, use, watchKeyboard, withoutClipboard,
} from '../support/app.mjs';
import { cells, paragraphs, pictures, textWith, unzip } from '../support/office.mjs';
import { bytesOf, dataUrl, findPicture, jpegUrl, png } from '../support/picture.mjs';

oneEditor('word');

const CARET = ['पेस्ट', 'शब्द चुनें', 'सब चुनें'];
const TEXT = ['काटें', 'कॉपी', 'पेस्ट', 'सब चुनें', 'टिप्पणी'];
const OBJECT = ['काटें', 'कॉपी', 'पेस्ट', 'हटाएँ'];

const chosenText = () => page.evaluate(() => window.Asc.editor.asc_GetSelectedText());

/** Where the chosen text is on the screen. */
async function chosenBox() {
  const corners = await page.evaluate(() => window.Asc.editor.asc_GetSelectionBounds()), holder = await page.locator('#holder').boundingBox();
  const xs = corners.map(([x]) => holder.x + x), ys = corners.map(([, y]) => holder.y + y);
  return { left: Math.min(...xs), right: Math.max(...xs), top: Math.min(...ys), bottom: Math.max(...ys) };
}

async function emptyPage() {
  await start.word();
  await page.evaluate(() => {
    const api = window.Asc.editor;
    api.asc_EditSelectAll();
    api.asc_Remove();
    api.ClearFormating();
    api.put_ListType(0, -1);
  });
  await phone.wait(600); // the next tap is not the second one of two
}
/**
 * Some empty lines, and one with three words. The caret is behind them.
 * @returns {Promise<number[]>} the middle of the second word on the screen
 */
async function threeWords({ lines = 6 } = {}) {
  await emptyPage();
  for (let i = 0; i < lines; i++) await page.keyboard.press('Enter');
  await phone.type('मेरा ');
  const from = await caret();
  await phone.type('दोस्त');
  const to = await caret();
  await phone.type(' आया');
  await phone.wait(100);
  return [(from.x + to.x) / 2, to.y + to.height / 2];
}
/** → where the picture is on the screen */
async function tapPicture() {
  const { left, right, top, bottom } = await findPicture(page);
  await phone.tap((left + right) / 2, (top + bottom) / 2);
  return { left, right, top, bottom };
}
const inFile = async () => { await save('word'); return newestFile(); }; // one of the tests begins another document
const lastLine = async () => paragraphs(await inFile()).at(-1).text;

test('two taps on a word choose it, and the menu is above it', async () => {
  await phone.doubleTap(...await threeWords());
  assert.deepEqual(await offers(), TEXT);
  assert.equal(await chosenText(), 'दोस्त');
  assert.equal(await isBeside(await chosenBox()), 'above');
});

test('in the first line there is only room below', async () => {
  await phone.doubleTap(...await threeWords({ lines: 0 }));
  await offers();
  assert.equal(await isBeside(await chosenBox()), 'below');
});

test('a finger that stays chooses the word under it', async () => {
  await phone.hold(...await threeWords());
  assert.deepEqual(await offers(), TEXT);
  assert.equal(await chosenText(), 'दोस्त');
  await isBeside(await chosenBox());
  await phone.type('भाई');
  assert.equal(await lastLine(), 'मेरा भाई आया');
});

test('the keyboard stays, whatever a finger does in the text', async () => {
  const word = await threeWords(), [x, y] = word;
  for (const way of ['tap', 'doubleTap', 'hold', 'scroll']) {
    const hasStayed = await watchKeyboard();
    await (way === 'scroll' ? phone.drag([[x, y + 200]], [[x, y + 150]], [[x, y + 100]]) : phone[way](...word));
    await phone.wait(600);
    assert.ok(await hasStayed(), way);
  }
});

test('a tap stays a tap when a busy phone tells late that the finger has gone', async () => {
  const word = await threeWords();
  await phone.lateTap(...word);
  assert.ok(await offersNothing());
  assert.equal(await chosenText(), '');
  await phone.tap(...word);
  await phone.wait(90);
  await phone.lateTap(...word);
  assert.deepEqual(await offers(), TEXT, 'the second one of two');
  assert.equal(await chosenText(), 'दोस्त');
});

test('a finger that stays does so also when a busy phone tells late that it has come', async () => {
  await phone.lateTap(...await threeWords(), { stay: 600, heard: 50 });
  assert.deepEqual(await offers(), TEXT);
  assert.equal(await chosenText(), 'दोस्त');
});

test('a finger that stays on chosen text keeps all of it', async () => {
  const word = await threeWords();
  await page.evaluate(() => window.Asc.editor.asc_EditSelectAll());
  await phone.hold(...word);
  assert.deepEqual(await offers(), TEXT);
  assert.match(await chosenText(), /मेरा दोस्त आया/);
});

test('a finger may rest on a handle before it moves it, and the menu comes for what is chosen then', async () => {
  await phone.doubleTap(...await threeWords());
  await offers();
  const { right, bottom } = await chosenBox();
  await phone.drag([[right + 1, bottom + 5]], 700, [[right + 20, bottom + 5]], [[right + 60, bottom + 3]]);
  assert.deepEqual(await offers(), TEXT);
  assert.equal((await chosenText()).trim(), 'दोस्त आया');
  await isBeside(await chosenBox());
});

test('a tap only moves the caret, a tap at the caret brings the menu, and the next one takes it away', async () => {
  const [x, y] = await threeWords();
  await phone.tap(x, y);
  assert.ok(await offersNothing());
  await phone.tap(x + 40, y);
  assert.ok(await offersNothing(), 'another place nearby');
  await tapTwice(x, y);
  assert.deepEqual(await offers(), CARET);
  const { x: left, y: top, height } = await caret();
  await isBeside({ left, right: left + 1, top, bottom: top + height });
  await phone.wait(300);
  await phone.tap(x, y);
  assert.ok(await offersNothing());
});

test('cut takes a word away, paste puts it somewhere else', async () => {
  const [x, y] = await threeWords();
  await phone.doubleTap(x, y);
  await offers();
  await choose('cut');
  assert.ok(await offersNothing());
  assert.equal(await clipboard(), 'दोस्त');
  assert.equal(await lastLine(), 'मेरा  आया');
  await tapTwice(x + 200, y); // behind the last word
  await offers();
  await choose('paste');
  assert.equal(await lastLine(), 'मेरा  आयादोस्त');
});

test('copy leaves the text where it is, and says that it has copied', async () => {
  await phone.doubleTap(...await threeWords());
  await offers();
  await choose('copy');
  await message('कॉपी हो गया');
  assert.ok(await offersNothing());
  assert.equal(await clipboard(), 'दोस्त');
  assert.equal(await lastLine(), 'मेरा दोस्त आया');
});

test('what the phone does not take stays in the file', async () => {
  const word = await threeWords();
  await withoutClipboard(async () => {
    for (const id of ['cut', 'copy']) {
      await phone.doubleTap(...word);
      await offers();
      await choose(id);
      await message('कॉपी नहीं हुआ');
      assert.equal(await lastLine(), 'मेरा दोस्त आया', id);
      await phone.wait(600);
    }
  });
});

test('paste says when there is nothing to paste', async () => {
  const word = await threeWords();
  await putOnClipboard({ 'text/plain': '' });
  await phone.hold(...word);
  await offers();
  await choose('paste');
  await message('पेस्ट करने के लिए कुछ नहीं है');
  assert.equal(await lastLine(), 'मेरा दोस्त आया');
});

test('the word at the caret, and everything', async () => {
  await tapTwice(...await threeWords());
  await offers();
  await choose('selectWord');
  assert.deepEqual(await offers(), TEXT);
  assert.equal(await chosenText(), 'दोस्त');
  await isBeside(await chosenBox());
  await choose('selectAll');
  assert.deepEqual(await offers(), TEXT.filter((name) => name !== 'सब चुनें'));
  assert.match(await chosenText(), /मेरा दोस्त आया/);
});

test('on an empty page there is nothing to choose', async () => {
  await emptyPage();
  await putOnClipboard({ 'text/plain': 'पहली बात' });
  await phone.hold(...await at(0, 160));
  assert.deepEqual(await offers(), ['पेस्ट']);
  await choose('paste');
  assert.equal(await lastLine(), 'पहली बात');
});

test('the menu goes away with the next thing: a letter, a button, a tap elsewhere, the back key', async () => {
  const word = await threeWords();
  for (const [name, way] of Object.entries({
    'a button of the bar': () => tap('bold'),
    'the top bar': () => button('पहले जैसा करें').tap(),
    'a tap elsewhere': async () => phone.tap(...await at(0, 400)),
    'the back key': back,
    'a letter': () => phone.type('क'),
  })) {
    await phone.wait(600);
    await phone.doubleTap(...word);
    await offers();
    await way();
    assert.ok(await offersNothing(), name);
    assert.ok(page.url().includes('/editor/'), name);
  }
});

test('a finger that stays beside the text chooses no word, so paste takes nothing away', async () => {
  await emptyPage();
  await phone.type('मेरा');
  const { x, y, height } = await caret();
  for (const [place, word] of [[[x + 60, y + height / 2], ' दोस्त'], [await at(0, 420), ' आया']]) {
    await putOnClipboard({ 'text/plain': word });
    await phone.hold(...place);
    assert.deepEqual(await offers(), CARET);
    await choose('paste');
    await phone.wait(600);
  }
  assert.equal(await lastLine(), 'मेरा दोस्त आया');
});

test('a letter that comes before the menu keeps it away', async () => {
  await phone.doubleTap(...await threeWords());
  await phone.type('भाई');
  assert.ok(await offersNothing());
  assert.equal(await lastLine(), 'मेरा भाई आया');
});

test('after scrolling the menu is beside the text again', async () => {
  await threeWords({ lines: 40 });
  await phone.drag([[200, 500]], [[200, 480]], [[200, 420]], [[200, 330]]);
  await phone.wait(900);
  const { x, y, height } = await caret();
  await phone.doubleTap(x - 10, y + height / 2);
  await offers();
  const before = await menu().boundingBox();
  await phone.drag([[200, 250]], [[200, 270]], [[200, 300]], [[200, 330]], 400); // without a swing
  assert.deepEqual(await offers(), TEXT);
  await isBeside(await chosenBox());
  const after = await menu().boundingBox();
  assert.ok(after.y > before.y + 40, `${before.y} → ${after.y}`);
  await page.evaluate(() => window.Asc.editor.zoom(100)); // far away from the last line
  for (let i = 0; i < 3; i++) await phone.drag([[200, 200]], [[200, 230]], [[200, 330]], [[200, 500]]);
  await phone.wait(1500);
  assert.ok(await offersNothing(), 'the text is out of sight');
  await page.evaluate(() => window.Asc.editor.zoomFitToWidth());
});

test('the menu follows the text when the keyboard takes its room', async () => {
  await phone.doubleTap(...await threeWords({ lines: 14 }));
  await offers();
  await phone.setKeyboard(true);
  await phone.wait(500);
  assert.deepEqual(await offers(), TEXT);
  await isBeside(await chosenBox());
  await phone.setKeyboard(false);
  await phone.wait(500);
});

test('the menu comes also when the keyboard takes its room just before', async () => {
  const word = await threeWords({ lines: 14 });
  await phone.doubleTap(...word);
  await phone.setKeyboard(true);
  assert.deepEqual(await offers(), TEXT);
  await isBeside(await chosenBox());
  await phone.setKeyboard(false);
  await phone.wait(600);
});

test('a picture: one tap chooses it, and it is copied, cut, pasted and deleted', async () => {
  await emptyPage();
  await phone.type('ऊपर');
  await putOnClipboard({ 'text/html': `<p><img src="${dataUrl(png(200, 120))}"></p>` });
  await phone.wait(600);
  const paste = async () => {
    await phone.hold(...await at(0, 420)); // the empty part of the page: the caret goes behind everything
    await offers();
    await choose('paste');
    await phone.wait(500);
  };
  const count = async () => pictures(await inFile()).length;
  await paste();
  assert.equal(await count(), 1);
  const box = await tapPicture();
  assert.deepEqual(await offers(), OBJECT);
  await isBeside(box);
  await choose('cut');
  assert.equal(await findPicture(page), null);
  await paste();
  await tapPicture();
  await offers();
  await choose('delete');
  assert.equal(await findPicture(page), null);
  assert.equal(paragraphs(await inFile()).map(({ text }) => text).join(''), 'ऊपर');
});

test('a web page keeps its bold words and its list, runs no script and asks nobody', async () => {
  await emptyPage();
  const asked = [], hear = (request) => /^(blob|data):/.test(request.url()) || asked.push(request.url());
  await putOnClipboard({ 'text/plain': 'x', 'text/html': `<body onload="top.hacked = 1"><script>top.hacked = 2</script><p>सादा <b>मोटा</b></p>
    <ul><li>पहला</li><li>दूसरा</li></ul><img src="missing.png" onerror="top.hacked = 3"><img src="https://example.com/spy.png"></body>` });
  await phone.hold(...await at(0, 160));
  await offers();
  page.on('request', hear);
  await choose('paste');
  await message('तस्वीरें साथ नहीं आईं');
  await phone.wait(700);
  page.off('request', hear);
  const lines = paragraphs(await inFile());
  assert.equal(textWith(lines.map(({ xml }) => xml).join(''), /<w:b ?\/>/), 'मोटा');
  assert.deepEqual(lines.filter(({ xml }) => xml.includes('<w:numPr>')).map(({ text }) => text), ['पहला', 'दूसरा']);
  assert.equal(await page.evaluate(() => window.hacked), undefined);
  assert.deepEqual(asked, []);
});

test('a picture that was cut goes into another document as it was, also when the app was closed meanwhile', async () => {
  await emptyPage();
  const photo = await jpegUrl(page, 200, 120);
  await putOnClipboard({ 'text/html': `<p><img src="${photo}"></p>` });
  await phone.hold(...await at(0, 300));
  await offers();
  await choose('paste');
  await phone.wait(500);
  await tapPicture();
  assert.deepEqual(await offers(), OBJECT);
  await choose('cut');
  await restart();
  await startNew('word');
  await phone.hold(...await at(0, 300));
  await offers();
  await choose('paste');
  await phone.wait(500);
  await phone.hold(...await at(0, 420));
  await offers();
  await choose('paste'); // twice, but it is in the file only once
  await phone.wait(500);
  await save('word');
  const file = await newestFile(), [name, ...more] = pictures(file);
  assert.deepEqual(unzip(file).bytes(name), bytesOf(photo));
  assert.deepEqual(more, []);
});

test('a comment is written on what is chosen', async () => {
  await phone.doubleTap(...await threeWords());
  await offers();
  await choose('comment');
  await fill('commentText', 'कौन सा?');
  await use('commentMake');
  assert.equal(await page.locator('#menu').isVisible(), false, 'the menu was not open before');
  const { xml } = unzip(await inFile()), text = xml('word/document.xml');
  assert.match(xml('word/comments.xml'), /कौन सा\?/);
  assert.match(text.slice(text.indexOf('<w:commentRangeStart'), text.indexOf('<w:commentRangeEnd')), /दोस्त/);
});

test('copied in the document, pasted in a sheet', async () => {
  await emptyPage();
  await tap('table');
  for (const word of ['चाय', 'दस', '', 'दूध', 'बीस']) {
    await phone.type(word);
    await page.keyboard.press('Tab');
  }
  await page.evaluate(() => window.Asc.editor.selectTable());
  await phone.wait(600);
  const { left, top } = await chosenBox();
  await phone.hold(left + 30, top + 12);
  await offers();
  await choose('copy');
  await message('कॉपी हो गया');
  await save('word');
  await back();
  await isHome();
  await startNew('cell');
  await phone.hold(...await at(-150, 28));
  await menu().waitFor();
  await choose('paste');
  await phone.wait(500);
  await save('cell');
  assert.deepEqual(cells((await phone.files())[FILE.cell]), { A1: 'चाय', B1: 'दस', A2: 'दूध', B2: 'बीस' });
});

test('every button of the menu has a test', everyChoiceHasATest);
