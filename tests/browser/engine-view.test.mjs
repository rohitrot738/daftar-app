// The phone view of a document: letters that can be read, and lines that end at the edge of the
// screen. Whatever is done in it, the file must be the same as if it was done on the printed page.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { openEditor } from '../support/editor.mjs';
import { tableText, unzip } from '../support/office.mjs';
import { dataUrl, png } from '../support/picture.mjs';

const BIG = dataUrl(png(1600, 800));
const LONG = 'यह पंक्ति फ़ोन की चौड़ाई से बहुत लंबी है और नीचे चलती रहती है। '.repeat(5);
const run = (editor, code, ...args) => editor.page.evaluate(code, ...args);
const paste = async (editor, text, html = '') => { await run(editor, ([text, html]) => window.engine.paste(text, html), [text, html]); await editor.wait(500); };
const call = async (editor, name, ...args) => { await run(editor, ([name, args]) => window.engine.api[name](...args), [name, args]); await editor.wait(150); };
const press = async (editor, ...keys) => { for (const key of keys) await editor.page.keyboard.press(key); await editor.wait(100); };

/** Opens a document, blank or given, and puts the caret into its first line. */
async function open(phoneView, file) {
  const editor = await openEditor('word', file, { phoneView });
  await editor.tap(200, 90);
  await editor.wait();
  return editor;
}

async function close(...editors) {
  for (const editor of editors) {
    assert.deepEqual(editor.problems, []);
    await editor.close();
  }
}

test('letters are big enough to read, and lines end at the edge of the screen, also after the phone is turned', async () => {
  const editor = await open(true);
  await paste(editor, LONG);
  const lineEnd = async () => { await press(editor, 'Control+Home', 'End'); return (await editor.caret()).x; };
  assert.ok((await editor.caret()).height > 15, `the caret is ${(await editor.caret()).height} px high`);
  const upright = await lineEnd();
  assert.ok(upright > 0.75 * 412 && upright < 412, `the line ends at ${upright}`);
  await editor.page.setViewportSize({ width: 839, height: 412 });
  await editor.wait(600);
  const lying = await lineEnd();
  assert.ok(lying > 0.75 * 839 && lying < 839, `the line ends at ${lying}`);
  assert.ok((await editor.caret()).height > 15);
  await close(editor);
});

test('the view can be changed at any time and is no change of the document', async () => {
  const editor = await open(false);
  const height = async () => (await editor.caret()).height;
  const view = async (on) => { await run(editor, (on) => window.engine.setPhoneView(on), on); await editor.wait(500); };
  await editor.type('नमस्ते');
  await run(editor, () => window.engine.markSaved());
  const small = await height();
  assert.ok(small < 10, `the caret is ${small} px high on the page`);
  await view(true);
  assert.ok(await height() > 15);
  assert.equal(await run(editor, () => window.engine.isModified()), false);
  await editor.type(' भारत');
  await view(false);
  assert.equal(await height(), small);
  assert.equal(await editor.text(), 'नमस्ते भारत');
  await close(editor);
});

test('what was on the screen is there again after the view changes', async () => {
  const editor = await open(true);
  await paste(editor, Array.from({ length: 60 }, (_, i) => `पंक्ति ${i + 1}`).join('\n'));
  for (const on of [false, true]) {
    await run(editor, (on) => window.engine.setPhoneView(on), on);
    await editor.wait(500);
    const { y } = await editor.caret();
    assert.ok(y > 40 && y < 839, `the caret is at ${y}`);
  }
  await close(editor);
});

// ---- the same file ----

const WIDTH = /(<w:(?:gridCol|tcW|tblW|tblInd|wBefore|wAfter|ind)\b[^>]*? w:(?:w|left|firstLine|hanging)="|<(?:wp:extent|a:ext) cx="|(?<=<(?:wp:extent|a:ext) cx="\d+" )cy=")(-?\d+)/g;

const RANDOM = / w14:(?:paraId|textId)="\w+"|<w:nsid w:val="\w+"|(?<=<pic:cNvPr )id="\d+"/g;

/** The parts of a file that show what is in it: their text without random names, and all their widths. */
function content(file) {
  const { names, xml } = unzip(file);
  const parts = names.filter((name) => /^word\/[^/]+\.xml$/.test(name)).sort();
  const text = parts.map((name) => `${name}\n${xml(name)}`).join('\n').replace(RANDOM, '');
  return { text: text.replace(WIDTH, '$1#').replace(/></g, '>\n<'), widths: [...text.matchAll(WIDTH)].map(([, name, width]) => [name, Number(width)]) };
}

/** Does the same on the printed page and in the phone view. → the two results */
const both = (action, file) => Promise.all([false, true].map(async (phoneView) => {
  const editor = await open(phoneView, file);
  const result = await action(editor);
  await close(editor);
  return result;
}));

/** Does the same in both views and compares the files. → the file */
async function sameFile(edit, file) {
  const [page, phone] = await both(async (editor) => { await edit(editor); return editor.save(); }, file);
  const [expected, actual] = [page, phone].map(content);
  assert.equal(actual.text, expected.text);
  for (const [i, [name, width]] of expected.widths.entries()) {
    assert.ok(Math.abs(actual.widths[i][1] - width) <= Math.abs(width) / 100 + 2, `${name}${actual.widths[i][1]} instead of ${width}`);
  }
  return page;
}

const columns = (file) => [...unzip(file).xml('word/document.xml').matchAll(/<w:gridCol[^>]* w:w="(\d+)"/g)].map(([, width]) => Number(width));

test('a file with everything is not changed by looking at it', async () => {
  const x2t = await loadX2t();
  await sameFile(() => {}, toEditor(x2t, readFileSync(new URL('../fixtures/sample.docx', import.meta.url)), 'word'));
});

test('text, headings, indents and lists', () => sameFile(async (editor) => {
  await editor.type('शीर्षक');
  await call(editor, 'put_Style', 'Heading 1');
  await press(editor, 'Enter');
  await editor.type('अंदर');
  await call(editor, 'IncreaseIndent');
  await press(editor, 'Enter');
  await editor.type('सूची');
  await call(editor, 'put_ListType', 0, 0);
  await press(editor, 'Enter');
  await editor.type('नीचे');
  await call(editor, 'IncreaseIndent');
}));

test('a new table, also inside a table', async () => {
  const saved = await sameFile(async (editor) => {
    await call(editor, 'put_Table', 3, 2);
    await press(editor, 'Tab');
    await call(editor, 'put_Table', 2, 1);
  });
  const [a, b, c] = columns(saved);
  assert.ok(a === b && b === c && a > 3000, `${columns(saved)}`);
});

test('columns are added and removed', () => sameFile(async (editor) => {
  await call(editor, 'put_Table', 3, 2);
  await call(editor, 'addColumnRight', 1);
  await editor.type('एक');
  await call(editor, 'addColumnLeft', 1);
  await press(editor, 'Tab', 'Tab');
  await call(editor, 'remColumn');
  await call(editor, 'addRowBelow', 1);
}));

test('columns of a table inside a table', () => sameFile(async (editor) => {
  await call(editor, 'put_Table', 2, 1);
  await call(editor, 'put_Table', 2, 1);
  await call(editor, 'addColumnRight', 1);
}));

test('cells are merged, split and made equal', () => sameFile(async (editor) => {
  await call(editor, 'put_Table', 4, 2);
  await press(editor, 'Tab');
  await call(editor, 'SplitCell', 3, 1);
  await call(editor, 'selectRow');
  await call(editor, 'MergeCells');
  await press(editor, 'ArrowDown');
  await call(editor, 'addColumnRight', 1);
  await call(editor, 'selectTable');
  await call(editor, 'asc_DistributeTableCells', true);
}));

test('a part of a table is copied, into the text and into another table', () => sameFile(async (editor) => {
  const copied = async (part) => { await call(editor, part); return run(editor, () => window.engine.copy(false)); };
  await call(editor, 'put_Table', 3, 2);
  await editor.type('एक');
  await press(editor, 'Tab');
  await editor.type('दो');
  const cell = await copied('selectCell'), row = await copied('selectRow');
  await press(editor, 'Control+End');
  await editor.type('नीचे');
  await press(editor, 'Enter');
  await paste(editor, cell.text, cell.html);
  await press(editor, 'Control+Home', 'Tab', 'Tab');
  await paste(editor, row.text, row.html); // two of its cells find no place and make new columns
}));

test('tables and pictures of a web page', () => sameFile(async (editor) => {
  await paste(editor, 'x', `<table><tr><td width="100">एक</td><td width="300">दो</td></tr></table><p><img src="${BIG}" width="1600" height="800"></p>
    <table border="1" style="width: 100%"><tr><td style="width: 20%">तीन</td><td>चार</td></tr></table>`);
  await editor.wait(500);
}));

test('a big picture', async () => {
  const saved = await sameFile(async (editor) => {
    await run(editor, async (picture) => window.engine.addPicture(await (await fetch(picture)).blob()), BIG);
    await editor.wait(700);
  });
  const [, width, height] = unzip(saved).xml('word/document.xml').match(/<wp:extent cx="(\d+)" cy="(\d+)"/);
  assert.ok(Math.abs(width / height - 2) < 0.02 && width > 5_000_000, `${width} × ${height}`);
});

test('what is copied for other apps has the widths of the page', async () => {
  const [page, phone] = await both(async (editor) => {
    await editor.type('अंदर');
    await call(editor, 'IncreaseIndent');
    await press(editor, 'Enter');
    await call(editor, 'put_Table', 3, 1);
    await editor.type('एक');
    await call(editor, 'asc_EditSelectAll');
    const { html } = await run(editor, () => window.engine.copy(false));
    return html.replace(/ class="docData;[^"]*"/, '');
  });
  const NUMBER = /-?\d+(?:\.\d+)?/g;
  assert.equal(phone.replace(NUMBER, '#'), page.replace(NUMBER, '#'));
  const actual = phone.match(NUMBER).map(Number);
  for (const [i, number] of page.match(NUMBER).map(Number).entries()) assert.ok(Math.abs(actual[i] - number) <= Math.abs(number) / 100 + 1, `${actual[i]} instead of ${number}: ${phone}`);
});

test('a finger on the borders of a table does not move them', async () => {
  for (const phoneView of [true, false]) {
    const editor = await open(phoneView);
    await call(editor, 'put_Table', 3, 2);
    const before = columns(await editor.save());
    const { y } = await editor.caret();
    await press(editor, 'Tab');
    const border = (await editor.caret()).x - 4;
    for (const place of [y + 5, y - 17]) { // on the border itself, and where the engine shows a handle for it
      await editor.tap(border, place);
      await editor.wait(300);
      await editor.drag([[border, place]], [[border - 20, place]], [[border - 40, place]]);
      await editor.wait(300);
    }
    assert.deepEqual(columns(await editor.save()), before, phoneView ? 'in big letters' : 'as printed');
    await close(editor);
  }
});

test('a tap above or beside a table goes into the nearest cell, so the next letter takes nothing away', async () => {
  const editor = await open(true);
  await call(editor, 'put_Table', 2, 2);
  const { x, y, height } = await editor.caret();
  for (const word of ['एक', 'दो', 'तीन', 'चार']) {
    await editor.type(word);
    if (word !== 'चार') await press(editor, 'Tab');
  }
  for (const [across, down] of [[30, -5], [30, 0], [-3, height / 2], [-12, height / 2]]) {
    await editor.tap(x + across, y + down);
    await editor.wait(600);
    await editor.insert('x');
  }
  const [one, ...others] = tableText(unzip(await editor.save()).xml('word/document.xml')).flat();
  assert.deepEqual([one.replaceAll('x', ''), one.length, ...others], ['एक', 6, 'दो', 'तीन', 'चार']);
  await close(editor);
});

test('a picture gets the size that is pulled out of it', async () => {
  const editor = await open(true);
  const size = async () => unzip(await editor.save()).xml('word/document.xml').match(/<wp:extent cx="(\d+)" cy="(\d+)"/).slice(1).map(Number);
  await editor.addPicture(png(1600, 800));
  await editor.wait(700);
  const before = await size(), { left, top, right, bottom } = await editor.picture();
  await editor.drag([[right, bottom]], [[right - 30, bottom - 15]], [[(left + right) / 2, (top + bottom) / 2]]);
  await editor.wait(500);
  const after = await size(), shown = await editor.picture();
  for (const i of [0, 1]) assert.ok(Math.abs(after[i] / before[i] - 0.5) < 0.04, `${after} after ${before}`);
  assert.ok(Math.abs((shown.right - shown.left) / (right - left) - 0.5) < 0.04, `${JSON.stringify(shown)}`);
  await close(editor);
});
