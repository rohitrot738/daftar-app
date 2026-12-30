// The menu "view": how a document is shown. Nothing of it is a change of the file, but for what is done with the headings.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { button, fill, inMenu, message, newPhoneForEachTest, openMenu, page, phone, says, tool, untested, use, valueOf } from '../support/app.mjs';
import { isOff, isOn, near } from '../support/menu-word.mjs';
import { body, content, open, paragraph, saved, select, tapOn } from '../support/opened-word.mjs';

newPhoneForEachTest();

const FILE = 'sample.docx';
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${paragraph('खाना')}</w:tc></w:tr></w:tbl>`;
const BOOK = body(paragraph('शुरू'), paragraph('राम', 'Heading1'), paragraph('राम का टेक्स्ट'), paragraph('घर', 'Heading2'), paragraph('घर का टेक्स्ट'), paragraph('काम', 'Heading2'), paragraph('श्याम', 'Heading1'), TABLE, paragraph('आख़िर'));
const LONG = body(...Array.from({ length: 120 }, (_, i) => paragraph(`पंक्ति ${i + 1} ${'और आगे की बात '.repeat(6)}`)));

const close = () => button('मेनू बंद करें').tap();
const api = (name, ...args) => page.evaluate(([name, args]) => window.Asc.editor[name](...args), [name, args]);
const caretHeight = async () => (await phone.caret()).height;
const field = (id) => inMenu(id).locator('input');
/** The text of the paragraph that is seen so many pixels below the top of the file. */
const lineAt = (y) => page.evaluate((y) => window.Daftar.textAt(window.Asc.editor, 200, y), y);
/** The headings as they stand in the list: ['1 राम', …]. */
const headings = () => page.locator('#menu [data-tool^="heading-"]').evaluateAll((all) => all.map(({ innerText, ariaDescription }) => `${ariaDescription.match(/\d/)[0]} ${innerText.trim()}`));
/** The colour of the middle of the page's top edge, 0 to 255. */
const paper = () => page.evaluate(() => {
  const canvas = document.querySelector('#id_viewer'), { data } = canvas.getContext('2d').getImageData(canvas.width / 2, 40 * devicePixelRatio, 1, 1);
  return (data[0] + data[1] + data[2]) / 3;
});
test('large letters or the printed page are chosen here, too', async () => {
  await open(FILE, 'view');
  assert.deepEqual([await isOn('viewPhone'), await isOn('viewPage')], [true, false]);
  const large = await caretHeight();
  await use('viewPage');
  assert.deepEqual([await isOn('viewPhone'), await isOn('viewPage')], [false, true]);
  assert.equal(await tool('page').getAttribute('aria-pressed'), 'true');
  assert.ok(await caretHeight() < large / 1.5);
  await use('viewPhone');
  assert.equal(await caretHeight(), large);
  await says('सेव है');
});

test('letters get larger and smaller, and lines still end at the edge of the screen', async () => {
  await open(FILE, 'view', LONG);
  assert.equal(await field('zoom').inputValue(), '100');
  const height = await caretHeight();
  await fill('zoom', '150');
  await field('zoom').press('Enter');
  await phone.wait(500);
  near(await caretHeight(), height * 1.5, 1.5);
  await inMenu('zoom').getByRole('button').first().tap();
  assert.equal(await field('zoom').inputValue(), '140');
  await close();
  await tapOn('पंक्ति 2 ', 1);
  await page.keyboard.press('End');
  const { x } = await phone.caret();
  assert.ok(x > 0.7 * 412 && x < 412, `the line ends at ${x}`);
  await openMenu('view');
  await use('zoom100');
  assert.equal(await caretHeight(), height);
  await says('सेव है');
});

test('two fingers make the letters larger, and the line between them stays there', async () => {
  await open(FILE, undefined, LONG);
  const height = await caretHeight();
  await phone.drag([[200, 700]], [[200, 500]], [[200, 200]], 400); // after a shorter rest the page goes on gliding
  await phone.wait(900);
  const line = () => lineAt(400 - 56); // the head of the page is 56 high
  const before = await line();
  assert.match(before, /^पंक्ति 1\d /);
  await phone.drag([[150, 400], [250, 400]], [[130, 400], [270, 400]], [[110, 400], [290, 400]], 100);
  await phone.wait(700);
  assert.equal(await line(), before);
  await openMenu('view');
  near(Number(await field('zoom').inputValue()), 180, 15);
  await tapOn('पंक्ति 1 ', 1);
  near(await caretHeight(), height * 1.8, height * 0.2);
  await page.keyboard.press('End');
  assert.ok((await phone.caret()).x < 412);
});

test('the printed page is zoomed, seen whole, or beside others', async () => {
  await open(FILE, 'view', LONG);
  await use('viewPage');
  const [width, height] = [await field('zoom').inputValue(), await caretHeight()].map(Number);
  await fill('zoom', '100');
  await field('zoom').press('Enter');
  await phone.wait(300);
  near(await caretHeight(), height * 100 / width, 1);
  await use('zoomWidth');
  assert.equal(Number(await field('zoom').inputValue()), width);
  await use('zoomPage');
  assert.ok(Number(await field('zoom').inputValue()) <= width);
  await use('manyPages');
  assert.equal(await isOn('manyPages'), true);
  assert.ok(Number(await field('zoom').inputValue()) < 0.6 * width);
  const [left, right] = await page.evaluate(() => [60, 300].map((x) => window.Daftar.textAt(window.Asc.editor, x, 80)));
  assert.notEqual(left, right, 'two pages lie beside each other');
  await use('manyPages');
  assert.equal(Number(await field('zoom').inputValue()), width);
  await use('manyPages', 'viewPhone', 'zoomPage');
  assert.deepEqual([await isOn('viewPage'), await isOn('manyPages')], [true, false]);
});

test('a page is reached by its number', async () => {
  await open(FILE, 'view', LONG);
  await use('viewPage');
  assert.equal(await field('goPage').inputValue(), '1');
  assert.match(await inMenu('goPage').innerText(), /\/ \d/);
  await fill('goPage', '3');
  await field('goPage').press('Enter');
  await phone.wait(500);
  assert.equal(await field('goPage').inputValue(), '3');
  assert.doesNotMatch(await lineAt(20), /^पंक्ति [1-9] /);
  await use('viewPhone');
  await inMenu('goPage').getByRole('button').last().tap();
  assert.equal(await isOn('viewPage'), true);
});

test('the headings are a list, and a tap goes to one', async () => {
  await open(FILE, 'view', BOOK);
  assert.equal(await valueOf('headings'), '4');
  await use('headings');
  assert.deepEqual(await headings(), ['1 राम', '2 घर', '2 काम', '1 श्याम']);
  assert.equal(await page.locator('#menu [data-tool^="heading-"][aria-pressed=true]').count(), 0, 'the caret is before the first one');
  await use('heading-1');
  assert.equal(await isOn('heading-1'), true);
  await use('headingChoose');
  assert.equal((await api('asc_GetSelectedText')).trim().split(/[\r\n]+/).join('|'), 'घर|घर का टेक्स्ट');
  await saved();
});

test('a long list begins at the heading of the caret, and what can be done with it stays there', async () => {
  await open(FILE, 'view', body(...Array.from({ length: 40 }, (_, i) => paragraph(`अध्याय ${i + 1}`, 'Heading1'))));
  await use('headings', 'heading-30');
  await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  await use('headings');
  const parts = await page.locator('#menu .parts').boundingBox();
  for (const id of ['heading-30', 'headingUp', 'headingRemove']) {
    const { x, y, width, height } = await inMenu(id).boundingBox();
    assert.ok(y >= parts.y - 4 && y + height <= parts.y + parts.height && x + width <= 412, id);
  }
});

test('a heading changes its level, together with those below it', async () => {
  await open(FILE, 'view', BOOK);
  await use('headings', 'heading-0');
  assert.equal(await isOff('headingHigher'), true);
  await use('headingLower');
  assert.deepEqual(await headings(), ['2 राम', '3 घर', '3 काम', '1 श्याम']);
  await use('heading-2', 'headingHigher');
  assert.deepEqual(await headings(), ['2 राम', '3 घर', '2 काम', '1 श्याम']);
  assert.deepEqual(content(await saved()).filter((line) => line.startsWith('Heading')), ['Heading2 राम', 'Heading3 घर', 'Heading2 काम', 'Heading1 श्याम']);
});

test('a heading moves with all that stands under it', async () => {
  await open(FILE, 'view', BOOK);
  await use('headings', 'heading-3', 'headingUp');
  assert.deepEqual(await headings(), ['1 श्याम', '1 राम', '2 घर', '2 काम']);
  assert.equal(await isOn('heading-0'), true, 'the caret goes with it');
  assert.equal(await isOff('headingUp'), true);
  await use('heading-2', 'headingDown');
  assert.deepEqual(await headings(), ['1 श्याम', '1 राम', '2 काम', '2 घर']);
  assert.equal(await isOff('headingDown'), true);
  assert.deepEqual(content(await saved()), ['शुरू', 'Heading1 श्याम', 'खाना', 'आख़िर', 'Heading1 राम', 'राम का टेक्स्ट', 'Heading2 काम', 'Heading2 घर', 'घर का टेक्स्ट']);
  await button('पहले जैसा करें').tap();
  await button('पहले जैसा करें').tap();
  assert.deepEqual(content(await saved()), ['शुरू', 'Heading1 राम', 'राम का टेक्स्ट', 'Heading2 घर', 'घर का टेक्स्ट', 'Heading2 काम', 'Heading1 श्याम', 'खाना', 'आख़िर']);
});

test('while changes are recorded, so is that a heading has moved', async () => {
  await open(FILE, 'review', BOOK);
  await use('tracking');
  await openMenu('view');
  await use('headings', 'heading-2', 'headingUp');
  const xml = (await saved()).xml('word/document.xml');
  assert.match(xml, /<w:moveFrom\s/);
  assert.match(xml, /<w:moveTo\s/);
  await openMenu('review');
  await use('changesAccept');
  assert.deepEqual(content(await saved()), ['शुरू', 'Heading1 राम', 'राम का टेक्स्ट', 'Heading2 काम', 'Heading2 घर', 'घर का टेक्स्ट', 'Heading1 श्याम', 'खाना', 'आख़िर']);
});

test('a new heading comes after what stands under this one, and a heading goes with all of that', async () => {
  await open(FILE, 'view', BOOK);
  await use('headings', 'heading-1', 'headingNew');
  await phone.type('बाज़ार');
  await phone.wait();
  await openMenu('view');
  await use('headings');
  assert.deepEqual(await headings(), ['1 राम', '2 घर', '2 बाज़ार', '2 काम', '1 श्याम']);
  await use('heading-0', 'headingRemove');
  assert.deepEqual(await headings(), ['1 श्याम']);
  assert.deepEqual(content(await saved()), ['शुरू', 'Heading1 श्याम', 'खाना', 'आख़िर']);
});

test('without a heading the list says how to make one', async () => {
  await open('first.docx', 'view');
  assert.equal(await valueOf('headings'), '0');
  await use('headings');
  assert.match(await page.locator('#menu .note').innerText(), /शीर्षक 1/);
});

test('signs that are not printed are shown, and are not in the PDF', async () => {
  await open(FILE, 'view');
  const pdf = () => page.evaluate(() => window.Daftar.getPages(window.Asc.editor).length);
  const before = await pdf();
  await use('marks');
  assert.equal(await isOn('marks'), true);
  assert.equal(await api('get_ShowParaMarks'), true);
  await use('darkPage');
  assert.equal(await pdf(), before);
  await use('marks', 'darkPage');
  assert.equal(await api('get_ShowParaMarks'), false);
});

test('the lines of a table without borders are shown or not', async () => {
  await open(FILE, 'view', BOOK);
  assert.equal(await isOn('gridlines'), true);
  await use('gridlines');
  assert.deepEqual([await isOn('gridlines'), await api('get_ShowTableEmptyLine')], [false, false]);
});

test('rulers are there on the printed page', async () => {
  await open(FILE, 'view');
  await use('ruler');
  assert.deepEqual([await isOn('ruler'), await isOn('viewPage')], [true, true]);
  await page.locator('#id_hor_ruler').waitFor();
  await use('viewPhone');
  assert.equal(await isOn('ruler'), false);
  assert.equal(await page.locator('#id_hor_ruler').isVisible(), false);
});

test('a dark page stays dark for the next file', async () => {
  await open(FILE, 'view');
  assert.ok(await paper() > 240);
  await use('darkPage');
  assert.ok(await paper() < 90, String(await paper()));
  await open('first.docx', 'view');
  assert.equal(await isOn('darkPage'), true);
  assert.ok(await paper() < 90);
  await use('darkPage');
  assert.ok(await paper() > 240);
});

test('while somebody only reads, no touch changes the file', async () => {
  await open('first.docx', 'view');
  await use('reading');
  await says('पढ़ने के लिए');
  assert.equal(await page.locator('#menu').isVisible(), false);
  assert.equal(await tool('bold').isVisible(), false);
  assert.equal(await tool('search').isVisible(), true);
  await tapOn('योजना', 1);
  await page.keyboard.press('a');
  await page.keyboard.press('Backspace');
  await phone.wait();
  assert.equal(await api('asc_getCanUndo'), false);
  await openMenu('home');
  assert.equal(await isOff('bold'), true);
  await inMenu('bold').tap({ force: true });
  await message('लिखें');
  await tool('write').tap();
  assert.equal(await tool('bold').isVisible(), true);
  await tapOn('योजना', 1);
  await phone.type('हाँ');
  await phone.wait();
  assert.equal(await api('asc_getCanUndo'), true);
});

test('a protected file is protected after it has been read, too', async () => {
  await open('first.docx', 'view', { 'word/settings.xml': (xml) => xml.replace('<w:defaultTabStop', '<w:documentProtection w:edit="comments" w:enforcement="1"/><w:defaultTabStop') });
  await use('reading');
  await tool('write').tap();
  await says('सिर्फ़ टिप्पणी');
  await openMenu('home');
  assert.equal(await isOff('bold'), true);
});

test('every part has a test', async () => {
  await open(FILE, 'view', BOOK);
  await use('headings');
  assert.deepEqual(await untested('#menu'), []);
  await page.locator('#menu').getByRole('button', { name: 'वापस', exact: true }).tap();
  assert.deepEqual(await untested('#menu'), []);
});
