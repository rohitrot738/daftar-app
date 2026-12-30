import assert from 'node:assert/strict';
import { afterEach, beforeEach, test } from 'node:test';
import { cells, pictures, unzip } from '../support/office.mjs';
import { openEditor } from '../support/editor.mjs';

let editor, page;
beforeEach(async () => {
  editor = await openEditor('cell');
  page = editor.page;
});
afterEach(async () => {
  assert.deepEqual(editor.problems, []);
  await editor.close();
});

const run = (code, ...args) => page.evaluate(code, ...args);
const select = (address) => run((address) => window.engine.api.asc_findCell(address), address);
/** What a cell shows. */
async function shown(address) {
  await select(address);
  return (await run(() => window.engine.copy(false))).text;
}
/** The middle of a cell of the blank sheet: A1 is place(0, 1). */
const place = (column, row) => [58 + 64 * column, 40 + 19 + 18.7 * (row - 0.5)];
/** Types into a cell by double tap, as a finger does. */
async function fill(column, row, text) {
  await editor.doubleTap(...place(column, row));
  await editor.wait();
  await editor.type(text);
  await page.keyboard.press('Enter');
  await editor.wait(150);
}

test('Hindi, numbers and a formula by finger', async () => {
  await fill(0, 1, 'नमस्ते');
  await fill(0, 2, '25');
  await fill(0, 3, '17');
  await fill(0, 4, '=SUM(A2:A3)');
  assert.equal(await shown('A1'), 'नमस्ते');
  assert.equal(await shown('A4'), '42');
  assert.deepEqual(cells(await editor.save()), { A1: 'नमस्ते', A2: 25, A3: 17, A4: '=SUM(A2:A3)' });
});

test('one cell after the other with Enter', async () => {
  await editor.doubleTap(...place(0, 1));
  await editor.wait();
  for (const text of ['25', 'दाल', '1700']) {
    await editor.type(text);
    await page.keyboard.press('Enter');
    await editor.wait(150);
  }
  for (const text of ['30', '\n', 'चावल', '\n']) await editor.insert(text);
  await editor.wait();
  assert.deepEqual(cells(await editor.save()), { A1: 25, A2: 'दाल', A3: 1700, A4: 30, A5: 'चावल' });
});

test('nothing is lost of what is typed while the font of a sign is still loading', async () => {
  await page.route('**/fonts/*', async (route) => {
    await editor.wait(400);
    await route.continue();
  });
  const asked = page.waitForRequest('**/fonts/*');
  await editor.doubleTap(...place(0, 1));
  await editor.wait();
  await editor.compose('ठीक ✓');
  await asked;
  await editor.insert('ठीक ✓');
  await editor.insert('\n');
  await editor.type('हाँ');
  await editor.wait(700);
  await page.keyboard.press('Enter');
  await editor.wait();
  assert.deepEqual(cells(await editor.save()), { A1: 'ठीक ✓', A2: 'हाँ' });
});

test('a tap on another cell finishes the one being edited', async () => {
  await editor.doubleTap(...place(0, 1));
  await editor.wait();
  await editor.type('दाल');
  await editor.tap(...place(1, 1));
  await editor.wait();
  assert.equal(await run(() => window.engine.api.asc_getActiveRangeStr(0)), '$B$1');
  await editor.type('90');
  await editor.tap(...place(1, 3));
  await editor.wait();
  assert.deepEqual(cells(await editor.save()), { A1: 'दाल', B1: 90 });
});

test('a formula copied one column over follows its cells', async () => {
  await fill(0, 1, '1');
  await fill(1, 1, '20');
  await fill(1, 2, '22');
  await fill(0, 3, '=SUM(A1:A2)');
  await select('A3');
  const copied = await run(() => window.engine.copy(false));
  await select('B3');
  await run(({ text, html }) => window.engine.paste(text, html), copied);
  await editor.wait();
  assert.equal(await shown('B3'), '42');
  assert.equal(cells(await editor.save()).B3, '=SUM(B1:B2)');
});

test('a table of plain text fills several cells', async () => {
  await select('A1');
  await run(() => window.engine.paste('क\tख\n1\t2', ''));
  await editor.wait();
  assert.deepEqual(cells(await editor.save()), { A1: 'क', B1: 'ख', A2: 1, B2: 2 });
});

test('every change is reported', async () => {
  await run(() => { window.calls = 0; window.engine.onChange(() => ++window.calls); });
  for (const change of [() => fill(0, 1, '1'), () => fill(0, 2, '2'), () => run(() => window.engine.api.asc_setCellBold(true)),
    () => run(() => window.engine.api.asc_insertWorksheet(['दूसरी'])), () => run(() => window.engine.api.asc_Undo())]) {
    const before = await run(() => window.calls);
    await change();
    await editor.wait();
    assert.ok(await run(() => window.calls) > before, String(change));
  }
});

test('undo after a save counts as unsaved again', async () => {
  const changed = () => run(() => window.engine.isModified());
  assert.equal(await changed(), false);
  await fill(0, 1, '5');
  assert.equal(await changed(), true);
  await run(() => window.engine.markSaved());
  assert.equal(await changed(), false);
  await run(() => window.engine.api.asc_Undo());
  assert.equal(await changed(), true);
});

test('text still being typed is part of what is saved', async () => {
  await editor.doubleTap(...place(0, 1));
  await editor.wait();
  await editor.type('अधूरा');
  assert.equal(await run(() => window.engine.finishTyping()), true);
  assert.deepEqual(cells(await editor.save()), { A1: 'अधूरा' });
});

test('the word at the caret can be selected', async () => {
  await editor.doubleTap(...place(0, 1));
  await editor.wait();
  await editor.type('मेरा भारत');
  await run(() => window.engine.selectWord());
  assert.equal((await run(() => window.engine.copy(false))).text, 'भारत');
});

test('a tap chooses the cell under the finger, also right beside the chosen one', async () => {
  const [x, y] = place(1, 5);
  for (const [across, down, cell] of [[42, 0, 'C5'], [20, 19, 'B6'], [42, 19, 'C6'], [-42, -19, 'A4']]) {
    await editor.tap(x, y);
    await editor.wait(600);
    await editor.tap(x + across, y + down);
    await editor.wait(600);
    assert.equal(await run(() => window.engine.api.asc_getActiveRangeStr(0).replaceAll('$', '')), cell);
  }
});

test('a finger that moves over chosen cells scrolls, and the cells stay where they are', async () => {
  const top = () => run(() => window.engine.api.asc_getActiveCellCoord().asc_getY());
  const swipe = async ([x, y], way) => { await editor.drag([[x, y]], ...[20, 60, 100, 140].map((far) => [[x, y + way * far]])); await editor.wait(800); };
  await fill(0, 1, '5');
  await fill(0, 2, '7');
  await select('A1:A2');
  await editor.wait(600);
  await swipe(place(0, 2), 1);
  await select('A20:B21');
  await editor.wait(600);
  const before = await top();
  await swipe(place(0, 21), -1);
  assert.ok(await top() < before - 80, `${before} → ${await top()}`);
  assert.deepEqual(cells(await editor.save()), { A1: 5, A2: 7 });
});

test('a double tap opens a cell, even when the finger trembles', async () => {
  const [x, y] = place(1, 2);
  for (const start of [x, x + 2]) {
    await editor.drag([[start, y]], [[start + 5, y + 4]]);
    await editor.wait(90);
  }
  await editor.wait();
  await editor.type('चाय');
  await run(() => window.engine.finishTyping());
  assert.deepEqual(cells(await editor.save()), { B2: 'चाय' });
});

test('a double tap opens a cell where the browser does not tell of it, as older ones do not', async () => {
  await run(() => window.addEventListener('dblclick', (event) => event.stopPropagation(), true));
  await fill(0, 1, 'चाय');
  await editor.tap(...place(1, 2));
  await editor.wait(700);
  await editor.tap(...place(1, 2)); // these two are not a double tap
  await editor.tap(...place(2, 3)); // nor are these
  await editor.wait();
  assert.equal(await run(() => window.engine.selection()?.kind), 'cells');
  await editor.type('दूध');
  await run(() => window.engine.finishTyping());
  assert.deepEqual(cells(await editor.save()), { A1: 'चाय', C3: 'दूध' });
});

test('a double tap opens a cell when the page is busy and hears of it late', async () => {
  await run(() => window.addEventListener('dblclick', (event) => event.stopPropagation(), true));
  await fill(1, 2, 'चाय');
  await editor.lateDoubleTap(...place(1, 2));
  await editor.wait();
  await editor.type(' दूध');
  await run(() => window.engine.finishTyping());
  assert.deepEqual(cells(await editor.save()), { B2: 'चाय दूध' });
});

test('where the browser tells of a double tap late, the cell that is open stays open', async () => {
  await editor.doubleTap(...place(0, 1));
  await editor.wait();
  await editor.compose('चा');
  await run(([clientX, clientY]) => document.elementFromPoint(clientX, clientY - 40).dispatchEvent(new MouseEvent('dblclick', { bubbles: true, clientX, clientY, detail: 2 })), place(0, 4));
  await editor.wait();
  await editor.compose('चाय');
  await editor.insert('चाय');
  await run(() => window.engine.finishTyping());
  assert.deepEqual(cells(await editor.save()), { A1: 'चाय' });
});

test('a formula begun right after a double tap, before the engine has opened the cell', async () => {
  await fill(0, 1, 'चाय'); // after a first cell the keyboard stays open
  await run(() => {
    const type = () => document.execCommand('insertText', false, '=1+2');
    let taps = 0;
    window.addEventListener('touchend', () => { if (++taps === 2) setTimeout(type, 40); }, true); // the engine takes 100 ms
  });
  await editor.doubleTap(...place(1, 2));
  await editor.wait();
  await run(() => window.engine.finishTyping());
  assert.deepEqual(cells(await editor.save()), { A1: 'चाय', B2: '=1+2' });
});

test('the caret can be seen, and a double tap on a word chooses it without the space', async () => {
  await editor.doubleTap(...place(0, 1));
  await editor.wait();
  await editor.type('मेरा भारत महान');
  const caret = await run(() => { const { left, top, height } = document.getElementById('ce-cursor').getBoundingClientRect(); return { left, middle: top + height / 2 }; });
  assert.ok(caret.left > 100 && Math.abs(caret.middle - place(0, 1)[1]) < 3, JSON.stringify(caret));
  await editor.doubleTap(caret.left - 55, caret.middle);
  await editor.wait();
  await editor.type('देश');
  await run(() => window.engine.finishTyping());
  assert.deepEqual(cells(await editor.save()), { A1: 'मेरा देश महान' });
});

test('a double tap on a number in a cell chooses all of it', async () => {
  await editor.doubleTap(...place(0, 1));
  await editor.wait();
  await editor.type('12.75');
  await editor.doubleTap(40, place(0, 1)[1]);
  await editor.wait();
  assert.equal((await run(() => window.engine.copy(false)))?.text, '12.75');
});

test('the chosen cell stays in view when the keyboard halves the screen', async () => {
  await editor.doubleTap(...place(0, 35));
  await editor.wait();
  await page.setViewportSize({ width: 412, height: 460 });
  await editor.wait(600);
  await editor.insert('77');
  const caret = await run(() => {
    const boxes = [...document.querySelectorAll('#ce-canvas-outer, #ce-canvas')].map((element) => element.getBoundingClientRect()).filter((box) => box.height);
    return boxes.length ? boxes[0].bottom : null;
  });
  assert.ok(caret !== null && caret <= 460, `the cell being edited ends at ${caret}`);
});

test('a box with open text stays in view when the keyboard comes, however far away the chosen cell is', async () => {
  const isInSight = async () => { await editor.wait(600); return (await run(() => window.engine.selection())).box[3] >= 0; };
  for (let i = 0; i < 12 && (i < 4 || await isInSight()); i++) await editor.drag([[200, 700]], [[200, 680]], [[200, 400]], [[200, 200]]); // a busy computer glides less far
  assert.equal(await isInSight(), false);
  await run(() => { window.engine.api.asc_addTextArt(0); window.engine.focusText(); });
  await editor.wait(600);
  await page.keyboard.press('End');
  const bottom = async () => {
    await editor.wait(500);
    const { kind, box } = await run(() => window.engine.selection());
    assert.equal(kind, 'caret');
    return box[3];
  };
  const before = await bottom();
  assert.ok(before > 300, `${before}`);
  for (const [height, visible] of [[460, 420], [before, before - 40]]) { // the first one leaves it in view
    await page.setViewportSize({ width: 412, height: Math.round(height) });
    const after = await bottom();
    assert.ok(after > 0 && after <= visible, `${after} of ${visible}`);
  }
});

test('rows are as high as the file says, not as high as on this screen', async () => {
  const heights = async () => unzip(await editor.save()).xml('xl/worksheets/sheet1.xml').match(/defaultRowHeight="[^"]*"|<row [^>]*>/g);
  assert.deepEqual(await heights(), ['defaultRowHeight="15"']);
  await fill(0, 1, 'नमस्ते');
  await select('A3');
  await run(() => window.engine.api.asc_setCellFontSize(30));
  await fill(0, 2, '25');
  const [usual, first, second, big] = await heights();
  assert.deepEqual([usual, first, second], ['defaultRowHeight="15"', '<row r="1">', '<row r="2">']);
  assert.match(big, /<row r="3".* ht="(3[5-9]|4\d)(\.\d+)?"/);
});

test('what bytes() returns opens again with the same content, picture included', async () => {
  await fill(0, 1, 'हिंदी');
  await editor.addPicture();
  await editor.wait(500);
  assert.ok(await editor.picture());
  const again = await openEditor('cell', await editor.content());
  await again.wait(500);
  assert.ok(await again.picture());
  const saved = await again.save();
  assert.deepEqual(cells(saved), { A1: 'हिंदी' });
  assert.equal(pictures(saved).length, 1);
  assert.deepEqual(again.problems, []);
  await again.close();
});

test('a chart can be copied, and the copy taken back', async () => {
  await run(async () => { await window.engine.paste('माह\tख़र्च\nजन\t5\nफ़र\t7\n', ''); });
  await editor.wait();
  const charts = async () => unzip(await editor.save()).names.filter((name) => /^xl\/charts\/chart\d+\.xml$/.test(name)).length;
  await run(() => { const { api } = window.engine; api.asc_findCell('A1:B3'); api.asc_addChartSpace(api.asc_getChartData(0)[0]); });
  assert.equal(await charts(), 1);
  await run(async () => {
    const { text, html, pictures } = window.engine.copy(false);
    await window.engine.paste(text, html, pictures);
  });
  await editor.wait(500);
  assert.equal(await charts(), 2);
  await run(() => window.engine.undo());
  assert.equal(await charts(), 1);
});
