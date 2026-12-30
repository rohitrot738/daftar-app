import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { afterEach, beforeEach, test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { paragraphs, pictures, unzip, wordText } from '../support/office.mjs';
import { openEditor } from '../support/editor.mjs';
import { dataUrl, jpegUrl, png } from '../support/picture.mjs';

let editor, page;
beforeEach(async () => {
  editor = await openEditor('word');
  page = editor.page;
  await editor.tap(150, 200);
  await editor.wait();
});
afterEach(async () => {
  assert.deepEqual(editor.problems, []);
  await editor.close();
});

const run = (code, ...args) => page.evaluate(code, ...args);
// Leaves the caret where it is, which editor.text() does not.
const written = async () => paragraphs(await editor.save()).map(({ text }) => text).join('\n');

test('Hindi and English typed as a phone keyboard sends them', async () => {
  await editor.type('नमस्ते क्षत्रिय श्रीमान् ज्ञान की प्रार्थना Hello');
  assert.equal(await editor.text(), 'नमस्ते क्षत्रिय श्रीमान् ज्ञान की प्रार्थना Hello');
});

test('Enter sent as text starts a paragraph', async () => {
  for (const text of ['One', '\n', 'two']) await editor.insert(text);
  assert.equal(await editor.text(), 'One\r\ntwo');
});

test('the keyboard removes text that was there before', async () => {
  await editor.type('पहला वाक्य ');
  await page.keyboard.press('Enter');
  await editor.type('दो');
  await page.keyboard.press('Home');
  await editor.remove(1); // the paragraph
  await editor.remove(1); // the space
  assert.equal(await written(), 'पहला वाक्यदो');
  await editor.remove(3);
  assert.equal(await written(), 'पहला वादो');
});

test('the keyboard removes what is in front of the caret, wherever a finger put it', async () => {
  const { x: start } = await editor.caret();
  await editor.type('नमस्ते भारत');
  const { x: end, y, height } = await editor.caret();
  await editor.tap(start - 3, y + height / 2);
  await editor.wait(500);
  await editor.remove(1); // there is nothing
  await editor.tap(end + 30, y + height / 2);
  await editor.wait(500);
  await editor.remove(1);
  assert.equal(await written(), 'नमस्ते भार');
});

test('the keyboard removes signs that became others', async () => {
  await editor.type('एक द');
  await editor.insert(' "');
  assert.equal(await written(), 'एक द “');
  await editor.remove(1);
  assert.equal(await written(), 'एक द ');
});

test('bold, italic, size and colour apply to Hindi', async () => {
  await run(() => {
    const { api } = window.engine, colour = new Asc.asc_CColor();
    colour.put_r(192); colour.put_g(0); colour.put_b(0);
    api.put_TextPrBold(true); api.put_TextPrItalic(true); api.put_TextPrFontSize(24); api.put_TextColor(colour);
  });
  await editor.type('नमस्ते');
  const [hindi] = unzip(await editor.save()).xml('word/document.xml').match(/<w:r>(?:(?!<\/w:r>).)*नमस्ते.*?<\/w:r>/s);
  for (const part of ['<w:bCs', '<w:iCs', '<w:szCs w:val="48"', '<w:color w:val="c00000"']) assert.ok(hindi.includes(part), `${part} in ${hindi}`);
});

test('a heading is given to the whole paragraph, even when only a word of it is chosen', async () => {
  const file = readFileSync(new URL('../fixtures/sample.docx', import.meta.url)); // its styles are those of Word
  const word = await openEditor('word', toEditor(await loadX2t(), file, 'word'));
  await word.tap(150, 200);
  await word.page.keyboard.press('Control+Home');
  await word.page.keyboard.press('ArrowDown');
  await word.page.evaluate(() => { window.engine.selectWord(); window.engine.api.put_Style('Heading 1'); });
  await word.wait();
  const [, { text, style, xml }] = paragraphs(await word.save());
  assert.match(text, /^यह एक परीक्षण/);
  assert.equal(style, 'Heading 1');
  assert.doesNotMatch(xml, /<w:rStyle/);
  await word.close();
});

test('a list button changes only the chosen paragraphs, in one step', async () => {
  const list = async (...type) => { await run((type) => window.engine.api.put_ListType(...type), type); await editor.wait(); };
  const lists = async () => paragraphs(await editor.save()).map(({ list }) => list);
  await run(() => window.engine.paste('एक\nदो\nतीन', ''));
  await editor.wait();
  await run(() => window.engine.api.asc_EditSelectAll());
  await list(0, 0);
  assert.deepEqual(await lists(), ['bullet', 'bullet', 'bullet']);
  await page.keyboard.press('Control+End');
  await list(0, -1); // the usual way to end a list
  assert.deepEqual(await lists(), ['bullet', 'bullet', undefined]);
  await run(() => window.engine.undo());
  assert.deepEqual(await lists(), ['bullet', 'bullet', 'bullet']);
  await page.keyboard.press('ArrowUp');
  await list(1, 0);
  assert.deepEqual(await lists(), ['bullet', 'decimal', 'bullet']);
  await page.keyboard.press('ArrowDown');
  await list(1, 0);
  const [first, second, third] = paragraphs(await editor.save());
  assert.equal(third.listId, second.listId);
  assert.notEqual(third.listId, first.listId);
});

test('the caret stays in view when the keyboard halves the screen', async () => {
  await run(() => window.engine.paste(Array.from({ length: 30 }, (_, i) => `पंक्ति ${i + 1}`).join('\n'), ''));
  await editor.tap(120, 700);
  await editor.wait();
  const caret = () => run(() => document.getElementById('id_target_cursor').getBoundingClientRect().bottom);
  assert.ok(await caret() > 460, 'the caret is in the lower half');
  await page.setViewportSize({ width: 412, height: 460 });
  await editor.wait(600);
  assert.ok(await caret() <= 460, `the caret is at ${await caret()}`);
  assert.ok(await caret() > 40);
});

test('every change is reported', async () => {
  await run(() => { window.calls = 0; window.engine.onChange(() => ++window.calls); });
  for (const change of [() => editor.type('अ'), () => editor.type('ब'), () => run(() => window.engine.api.put_AddPageBreak()), () => run(() => window.engine.api.Undo())]) {
    const before = await run(() => window.calls);
    await change();
    await editor.wait();
    assert.ok(await run(() => window.calls) > before, String(change));
  }
});

test('undo after a save counts as unsaved again', async () => {
  const changed = () => run(() => window.engine.isModified());
  await run(() => { window.calls = []; window.engine.onChange((modified) => window.calls.push(modified)); });
  assert.equal(await changed(), false);
  await editor.type('अ');
  assert.equal(await changed(), true);
  await run(() => window.engine.markSaved());
  assert.equal(await changed(), false);
  await run(() => window.engine.api.Undo());
  assert.equal(await changed(), true);
  await run(() => window.engine.markSaved());
  await run(() => window.engine.markUnsaved());
  assert.equal(await changed(), true);
  assert.deepEqual((await run(() => window.calls)).filter((value, i, all) => value !== all[i - 1]), [true, false, true, false, true]);
});

test('copy, cut and paste, plain and with formatting', async () => {
  const copy = (cut) => run((cut) => window.engine.copy(cut), cut);
  const paste = async (text, html = '') => { await run(([text, html]) => window.engine.paste(text, html), [text, html]); await editor.wait(400); };
  assert.equal(await copy(false), null, 'nothing is selected');
  await paste('पहला\nदूसरा');
  assert.equal(await editor.text(), 'पहला\r\nदूसरा');
  const copied = await copy(false);
  assert.match(copied.text, /पहला\s+दूसरा/);
  assert.match(copied.html, /दूसरा/);
  await copy(true);
  assert.equal(await editor.text(), '');
  await paste('x', '<p>वेब से <b>मोटा</b></p><ul><li>एक</li><li>दो</li></ul>');
  assert.match(await editor.text(), /वेब से मोटा\r\n.*एक\r\n.*दो$/s);
});

test('bold words of a web page stay bold, the rest looks like the text at the caret', async () => {
  await run(() => window.engine.paste('x', '<p>वेब से <b>मोटा</b></p>'));
  await editor.wait(400);
  const xml = unzip(await editor.save()).xml('word/document.xml');
  const [plain, bold] = ['वेब', 'मोटा'].map((word) => xml.match(new RegExp(`<w:r>(?:(?!</w:r>).)*${word}`, 's'))[0]);
  assert.match(bold, /<w:b ?\/>.*<w:bCs ?\/>/s);
  assert.doesNotMatch(plain, /<w:b ?\/>/);
  assert.match(plain, /w:cs="Calibri"/);
  assert.match(plain, /<w:sz w:val="22"/);
});

test('pictures of a web page come in a form that every Office program shows, and the missing ones are counted', async () => {
  const missing = await run(async () => {
    const image = (src) => `<p><img width="40" height="30" src="${src}"></p>`;
    const webp = Object.assign(document.createElement('canvas'), { width: 40, height: 30 }).toDataURL('image/webp');
    const svg = `data:image/svg+xml,${encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="40" height="30"/>')}`;
    const gif = 'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';
    const broken = 'data:image/png;base64,AAAA', outside = 'https://example.com/spy.png', beside = 'missing.png';
    return window.engine.paste('x', [broken, webp, outside, svg, beside, gif].map(image).join(''));
  });
  await editor.wait(500);
  assert.equal(missing, 3);
  const file = await editor.save();
  const starts = pictures(file).map((name) => Buffer.from(unzip(file).bytes(name).slice(0, 4)).toString('latin1'));
  assert.deepEqual(starts.sort(), ['GIF8', '\x89PNG', '\x89PNG']);
});

test('after a paste that failed the next letters arrive', async () => {
  const isRefused = await run((html) => {
    const create = URL.createObjectURL;
    let calls = 0; // the first one only looks at the picture
    URL.createObjectURL = (blob) => { if (calls++) throw new Error('no room'); return create.call(URL, blob); };
    return window.engine.paste('', html).then(() => false, () => true).finally(() => { URL.createObjectURL = create; });
  }, `<img src="${await jpegUrl(page, 8, 6)}">`);
  assert.equal(isRefused, true);
  await editor.type('नमस्ते');
  assert.equal(await editor.text(), 'नमस्ते');
});

test('no two pictures have the same number: the engine would take added1.png for another version of added1.jpg', async () => {
  const pictures = [dataUrl(png(4, 4)), await jpegUrl(page, 4, 4), dataUrl(png(6, 4))];
  await run((pictures) => window.engine.paste('x', pictures.map((address) => `<img src="${address}">`).join('')), pictures);
  await editor.wait(400);
  const names = Object.keys(await run(() => window.engine.media()));
  assert.equal(names.length, 3);
  assert.equal(new Set(names.map((name) => name.split('.')[0])).size, 3, String(names));
});

test('a picture of a web page keeps its shape, whatever the page says about its size', async () => {
  const picture = dataUrl(png(64, 32));
  await run(([picture]) => window.engine.paste('x', ['', 'width="100%"', 'width="32"', 'style="height: 48px; width: auto"', 'width="40" height="40"']
    .map((size) => `<p><img ${size} src="${picture}"></p>`).join('')), [picture]);
  await editor.wait(500);
  const sizes = [...unzip(await editor.save()).xml('word/document.xml').matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g)];
  const pixels = (length) => Math.round(length / 9525);
  assert.deepEqual(sizes.map(([, width, height]) => [pixels(width), pixels(height)]), [[64, 32], [64, 32], [32, 16], [96, 48], [40, 40]]);
});

test('the place of the caret is known as soon as it has moved', async () => {
  await editor.type('नमस्ते भारत');
  await editor.wait(300);
  const [before, now, later] = await editor.placesAroundHome();
  assert.ok(later < before - 20, `${before} → ${later}`);
  assert.equal(now, later);
});

test('the word at the caret can be selected', async () => {
  await editor.type('मेरा भारत महान');
  await run(() => window.engine.selectWord());
  assert.equal((await run(() => window.engine.copy(false))).text.trim(), 'महान');
});

test('a double tap chooses a word without the space, even when the finger trembles', async () => {
  await editor.type('मेरा ');
  const { x: left } = await editor.caret();
  await editor.type('भारत');
  const { x: right, y: top, height } = await editor.caret(), y = top + height / 2;
  await editor.type(' महान');
  for (const x of [(left + right) / 2 - 2, (left + right) / 2]) {
    await editor.drag([[x, y]], [[x + 5, y + 4]]);
    await editor.wait(90);
  }
  await editor.wait();
  await editor.type('देश');
  assert.equal(await editor.text(), 'मेरा देश महान');
});

test('a double tap chooses a word when the page is busy and hears of it late', async () => {
  await editor.type('मेरा भारत');
  const { x, y, height } = await editor.caret();
  await editor.lateDoubleTap(x - 10, y + height / 2);
  await editor.type('देश');
  assert.equal(await editor.text(), 'मेरा देश');
});

test('a handle of the chosen text follows a finger that moves it, a tap beside a handle is only for the caret', async () => {
  const chosen = () => run(() => window.engine.api.asc_GetSelectedText());
  const chooseWord = async () => {
    await run(() => window.engine.selectWord());
    await editor.wait(600);
    assert.equal(await chosen(), 'दोस्त');
    return run(() => window.engine.selection().box.map((side, i) => side + (i % 2 ? document.getElementById('holder').offsetTop : 0)));
  };
  await editor.type('मेरा दोस्त आया');
  for (let i = 0; i < 6; i++) await page.keyboard.press('ArrowLeft');
  const [, top, right, bottom] = await chooseWord();
  await editor.tap(right - 3, (top + bottom) / 2);
  await editor.wait(600);
  assert.equal(await chosen(), '');
  await chooseWord();
  await editor.drag([[right + 1, bottom + 4]], [[right + 15, bottom + 4]], [[right + 50, bottom + 2]]);
  assert.equal((await chosen()).trimEnd(), 'दोस्त आया');
});

test('two taps beside the text choose no word, so typing takes nothing away', async () => {
  await editor.type('मेरा भारत');
  const { x, y, height } = await page.locator('#id_target_cursor').boundingBox();
  for (const [place, word] of [[[x + 60, y + height / 2], ' है'], [[260, 420], ' महान']]) {
    await editor.doubleTap(...place);
    await editor.wait(600);
    await editor.type(word);
  }
  assert.equal(await editor.text(), 'मेरा भारत है महान');
});

test('two taps on the empty part of the page add nothing', async () => {
  await editor.doubleTap(260, 420);
  await editor.wait();
  await editor.type('नमस्ते');
  const saved = await editor.save();
  assert.deepEqual(wordText(saved), ['नमस्ते']);
  assert.doesNotMatch(unzip(saved).xml('word/document.xml'), /<w:tab ?\/>/);
});

test('a picture is in the saved file', async () => {
  await editor.addPicture();
  await editor.wait(500);
  assert.ok(await editor.picture());
  const saved = await editor.save();
  assert.equal(pictures(saved).length, 1);
  assert.deepEqual(Buffer.from(unzip(saved).bytes(pictures(saved)[0])), png(8, 6));
});

test('what bytes() returns opens again with the same content', async () => {
  await editor.insert('हिंदी');
  await editor.addPicture();
  await editor.wait(500);
  const again = await openEditor('word', await editor.content());
  await again.wait(500);
  assert.ok(await again.picture());
  assert.equal(await again.text(), 'हिंदी');
  const saved = await again.save();
  assert.deepEqual(wordText(saved), ['हिंदी']);
  assert.equal(pictures(saved).length, 1);
  assert.deepEqual(again.problems, []);
  await again.close();
});

test('bytes that are no document are refused', async () => {
  await assert.rejects(openEditor('word', { bin: new TextEncoder().encode('no document'), media: {} }), /open/);
});
