// The menu beside the chosen cells, the text of an open cell or a picture in a sheet. All tests work
// in the same sheet, and each begins with empty cells.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
  FILE, at, back, button, choose, clipboard, everyChoiceHasATest, hasKeyboard, isBeside, message, newestFile, offers, offersNothing, oneEditor, page, phone, putOnClipboard,
  restart, save, startNew, tapTwice, watchKeyboard, withoutClipboard,
} from '../support/app.mjs';
import { cellLook, cells, pictures, unzip } from '../support/office.mjs';
import { bytesOf, dataUrl, findPicture, hasShape, jpegUrl, png } from '../support/picture.mjs';

oneEditor('cell');

const CARET = ['पेस्ट', 'शब्द चुनें', 'सब चुनें'];
const TEXT = ['काटें', 'कॉपी', 'पेस्ट', 'सब चुनें'];
const CELLS = ['काटें', 'कॉपी', 'पेस्ट', 'मिटाएँ'];
const OBJECT = ['काटें', 'कॉपी', 'पेस्ट', 'हटाएँ'];

const select = async (range) => { await page.evaluate((range) => window.Asc.editor.asc_findCell(range), range); await phone.wait(600); };
const chosen = () => page.evaluate(() => window.Asc.editor.asc_getActiveRangeStr(0)?.replaceAll('$', ''));
const formula = () => page.locator('#formula');
/** The middle of a cell on the screen. */
const middleOf = (cell) => at(-148 + (cell.charCodeAt(0) - 65) * 64, 19 + (Number(cell.slice(1)) - 0.5) * 18.7);
/** Where the first chosen cell is on the screen, as the engine tells the desktop's interface. */
async function chosenBox() {
  const [x, y, width, height] = await page.evaluate(() => {
    const cell = window.Asc.editor.asc_getActiveCellCoord();
    return [cell.asc_getX(), cell.asc_getY(), cell.asc_getWidth(), cell.asc_getHeight()];
  });
  const holder = await page.locator('#holder').boundingBox();
  return { left: holder.x + x, right: holder.x + x + width, top: holder.y + y, bottom: holder.y + y + height };
}
/** Empty cells, then these values. A1 is chosen after that. */
async function sheet1(values = {}) {
  await page.evaluate(() => {
    const { editor: api, c_oAscCleanOptions: clean } = window.Asc;
    api.asc_closeCellEditor(true);
    api.asc_findCell('A1:J40');
    api.asc_emptyCells(clean.All);
  });
  for (const [cell, value] of Object.entries(values)) {
    await phone.doubleTap(...await middleOf(cell));
    await phone.wait(200);
    await phone.type(String(value));
    await button('ठीक है').tap();
  }
  await select('A1');
}
const file = async () => { await save('cell'); return (await phone.files())[FILE.cell]; };
const inFile = async () => cells(await file());

test('a tap chooses a cell, a tap on the chosen one brings the menu, and the next one takes it away', async () => {
  await sheet1({ B8: 'चाय' });
  await phone.tap(...await middleOf('B8'));
  assert.ok(await offersNothing());
  assert.equal(await chosen(), 'B8');
  await phone.tap(...await middleOf('B8'));
  assert.deepEqual(await offers(), CELLS);
  assert.equal(await isBeside(await chosenBox()), 'above');
  assert.equal(await hasKeyboard(), false);
  await phone.wait(600);
  await phone.tap(...await middleOf('B8'));
  assert.ok(await offersNothing());
});

test('two taps still open the cell, without the menu', async () => {
  await sheet1({ B8: 'चाय' });
  await select('B8');
  await phone.doubleTap(...await middleOf('B8'));
  assert.ok(await offersNothing());
  assert.equal(await button('ठीक है').isVisible(), true);
});

test('a finger that stays chooses the cell under it, and keeps chosen cells together', async () => {
  await sheet1({ A1: 'चाय', B1: 'दस', A2: 'दूध', B2: 'बीस' });
  const [x, y] = await middleOf('C9'); // far enough from B2, else the menu lies over it
  for (const [across, cell] of [[0, 'C9'], [42, 'D9']]) { // the second one right beside the chosen cell
    await phone.hold(x + across, y);
    assert.deepEqual(await offers(), CELLS);
    assert.equal(await chosen(), cell);
    assert.equal(await hasKeyboard(), false);
  }
  await select('A1:B2');
  await phone.hold(...await middleOf('B2'));
  assert.deepEqual(await offers(), CELLS);
  assert.equal(await chosen(), 'A1:B2');
  assert.equal(await isBeside(await chosenBox()), 'below');
  await choose('copy');
  await message('कॉपी हो गया');
  assert.equal((await clipboard()).trim(), 'चाय\tदस\nदूध\tबीस');
});

test('cut cells move when they are pasted, and a formula goes on counting them', async () => {
  await sheet1({ A1: 5, A2: 7, A3: '=SUM(A1:A2)' });
  await select('A1:A2');
  await phone.hold(...await middleOf('A2'));
  await offers();
  await choose('cut');
  await phone.hold(...await middleOf('C6'));
  await offers();
  await choose('paste');
  assert.deepEqual(await inFile(), { C6: 5, C7: 7, A3: '=SUM(C6:C7)' });
});

test('a copied formula counts what is beside its new place', async () => {
  await sheet1({ A1: 5, A2: 7, B1: 1, B2: 2, A3: '=SUM(A1:A2)' });
  await tapTwice(...await middleOf('A3'));
  await offers();
  await choose('copy');
  await phone.hold(...await middleOf('B3'));
  await offers();
  await choose('paste');
  assert.equal((await inFile()).B3, '=SUM(B1:B2)');
});

test('what the phone does not take stays in the sheet, and nothing moves later', async () => {
  await sheet1({ A1: 'पुराना', A3: 'चाय' });
  await phone.tap(...await middleOf('A1')); // is chosen already
  await offers();
  await choose('copy');
  await withoutClipboard(async () => {
    await phone.hold(...await middleOf('A3'));
    await offers();
    await choose('cut');
    await message('कॉपी नहीं हुआ');
  });
  await phone.hold(...await middleOf('C5'));
  await offers();
  await choose('paste');
  assert.deepEqual(await inFile(), { A1: 'पुराना', A3: 'चाय', C5: 'पुराना' });
});

test('clear empties the cells and leaves their look', async () => {
  await sheet1({ A1: 'चाय', B1: 'दस', C1: 'यहाँ' });
  await select('A1:B1');
  await page.locator('[data-tool="bold"]').tap();
  await phone.hold(...await middleOf('A1'));
  await offers();
  await choose('clear');
  assert.ok(await offersNothing());
  const saved = await file();
  assert.deepEqual(cells(saved), { C1: 'यहाँ' });
  assert.match(cellLook(saved, 'A1').font, /<b\/>/);
});

test('in an open cell the menu is for its text', async () => {
  await sheet1();
  await phone.doubleTap(...await middleOf('A8'));
  await phone.wait();
  await phone.type('मेरा दोस्त आया');
  const { x, y, width, height } = await page.locator('#ce-cursor').boundingBox();
  const word = [x - 50, y + height / 2];
  await phone.hold(...word);
  assert.deepEqual(await offers(), TEXT);
  await isBeside({ left: x - 100, right: x + width, top: y, bottom: y + height });
  assert.equal(await hasKeyboard(), true);
  await choose('copy');
  assert.equal(await clipboard(), 'दोस्त');
  await phone.wait(600);
  await tapTwice(x - 2, y + height / 2); // behind the last word
  assert.deepEqual(await offers(), CARET);
  await choose('paste');
  await button('ठीक है').tap();
  assert.equal((await inFile()).A8, 'मेरा दोस्त आयादोस्त');
});

test('the keyboard stays, whatever a finger does in the text of an open cell or of a box', async () => {
  const work = async (x, y) => {
    for (const way of ['tap', 'doubleTap', 'hold']) {
      const hasStayed = await watchKeyboard();
      await phone[way](x, y);
      await phone.wait(600);
      assert.ok(await hasStayed(), way);
    }
  };
  await sheet1();
  await phone.doubleTap(...await middleOf('A8'));
  await phone.wait();
  await phone.type('मेरा दोस्त आया');
  const { x, y, height } = await page.locator('#ce-cursor').boundingBox();
  await work(x - 50, y + height / 2);
  await button('बदलाव छोड़ें').tap();
  await page.evaluate(() => window.Asc.editor.asc_addTextArt(0));
  await phone.wait(600);
  const [left, top, right, bottom] = await page.evaluate(() => window.Daftar.selection(window.Asc.editor).box);
  await phone.doubleTap(...await at((left + right) / 2 - 206, (top + bottom) / 2));
  await phone.wait(600);
  await work(...await at((left + right) / 2 - 206, (top + bottom) / 2));
  await page.locator('#undo').tap();
});

test('a tap stays a tap when a busy phone tells late that the finger has gone', async () => {
  await sheet1();
  await phone.tap(...await middleOf('B2'));
  await phone.lateTap(...await middleOf('C2'));
  assert.ok(await offersNothing());
  await phone.doubleTap(...await middleOf('A8'));
  await phone.wait();
  await phone.type('मेरा दोस्त आया');
  const { x, y, height } = await page.locator('#ce-cursor').boundingBox(), word = [x - 50, y + height / 2];
  await phone.lateTap(...word);
  assert.ok(await offersNothing());
  await phone.tap(...word);
  await phone.wait(90);
  await phone.lateTap(...word);
  assert.deepEqual(await offers(), TEXT, 'the second one of two');
  await phone.type('भाई');
  await button('ठीक है').tap();
  assert.equal((await inFile()).A8, 'मेरा भाई आया');
});

test('a finger that stays beside the text of an open cell chooses no word', async () => {
  await sheet1();
  await phone.doubleTap(...await middleOf('A8'));
  await phone.wait();
  await phone.type('दो');
  const { x, y, height } = await page.locator('#ce-cursor').boundingBox();
  await phone.hold(x + 25, y + height / 2);
  assert.deepEqual(await offers(), CARET);
  await phone.type(' कप');
  await button('ठीक है').tap();
  assert.equal((await inFile()).A8, 'दो कप');
});

test('the word at the caret of an open cell, and all of its text', async () => {
  await sheet1();
  await phone.doubleTap(...await middleOf('A8'));
  await phone.wait();
  await phone.type('मेरा दोस्त आया');
  const { x, y, height } = await page.locator('#ce-cursor').boundingBox();
  await tapTwice(x - 50, y + height / 2);
  await offers();
  await choose('selectWord');
  assert.deepEqual(await offers(), TEXT);
  await choose('selectAll');
  assert.deepEqual(await offers(), TEXT.slice(0, 3));
  await choose('cut');
  assert.equal(await clipboard(), 'मेरा दोस्त आया');
  await phone.type('खाली');
  await button('ठीक है').tap();
  assert.deepEqual(await inFile(), { A8: 'खाली' });
});

test('the line above the cells has the menu of the phone, and takes what it pastes', async () => {
  await sheet1();
  await putOnClipboard({ 'text/plain': 'चाय पानी', 'text/html': '<b>चाय</b> पानी' });
  await formula().tap();
  const { x, y, width, height } = await formula().boundingBox();
  await phone.hold(x + width / 2, y + height / 2);
  assert.ok(await offersNothing());
  await page.keyboard.press('Control+v');
  await phone.wait();
  assert.equal(await formula().inputValue(), 'चाय पानी');
  await button('ठीक है').tap();
  assert.deepEqual(await inFile(), { A1: 'चाय पानी' });
});

test('beside a whole column, and after its edge was moved', async () => {
  await sheet1({ B1: 'दस' });
  await tapTwice(...await at(-80, 9));
  assert.deepEqual(await offers(), CELLS);
  assert.equal(await chosen(), 'B:B');
  await back();
  await select('B3');
  const { right, bottom } = await chosenBox();
  await phone.drag([[right, bottom]], [[right + 15, bottom + 10]], [[right + 40, bottom + 30]], [[right + 50, bottom + 50]]);
  assert.deepEqual(await offers(), CELLS);
  assert.equal(await chosen(), 'B3:C6');
});

test('a picture on the sheet: one tap chooses it, and it is cut, pasted and deleted', async () => {
  await sheet1({ A1: 'चाय' });
  await putOnClipboard({ 'text/html': `<img src="${dataUrl(png(160, 100))}">` });
  const paste = async (cell) => {
    await phone.hold(...await middleOf(cell));
    await offers();
    await choose('paste');
    await phone.wait(500);
  };
  const tapPicture = async () => {
    const box = await findPicture(page);
    await phone.tap((box.left + box.right) / 2, (box.top + box.bottom) / 2);
    return box;
  };
  await paste('B8');
  assert.equal(pictures(await file()).length, 1);
  await phone.tap(...await middleOf('E2'));
  const box = await tapPicture();
  assert.deepEqual(await offers(), OBJECT);
  await isBeside(box);
  hasShape(box, 160, 100);
  await choose('cut');
  assert.equal(await findPicture(page), null);
  await paste('A5');
  await phone.tap(...await middleOf('E2'));
  await tapPicture();
  await offers();
  await choose('delete');
  assert.equal(await findPicture(page), null);
  assert.deepEqual(await inFile(), { A1: 'चाय' });
});

test('every button of the menu has a test', everyChoiceHasATest);

test('a picture that was moved and copied goes into another sheet as it was, also when the app was closed meanwhile', async () => {
  await sheet1();
  const photo = await jpegUrl(page, 160, 100);
  await putOnClipboard({ 'text/html': `<img src="${photo}">` });
  const paste = async (cell) => {
    await phone.hold(...await middleOf(cell));
    await offers();
    await choose('paste');
    await phone.wait(500);
  };
  const choosePicture = async () => {
    await phone.tap(...await middleOf('E2'));
    await phone.tap(...await middleOf('B9'));
    assert.deepEqual(await offers(), OBJECT);
  };
  await paste('B8');
  await choosePicture();
  await choose('cut');
  await paste('B8');
  await choosePicture();
  await choose('copy');
  await message('कॉपी हो गया');
  await restart();
  await startNew('cell');
  for (const cell of ['A5', 'A15']) {
    await paste(cell);
    assert.ok((await findPicture(page)).bottom > (await middleOf(cell))[1], cell);
  }
  await save('cell');
  const saved = await newestFile();
  assert.deepEqual(pictures(saved).map((name) => unzip(saved).bytes(name)), [bytesOf(photo)]); // two of it, but one in the file
});
