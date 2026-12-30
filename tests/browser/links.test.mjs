// A link in a file is opened: a place in the file at once, an address by another app, after the person has seen it.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { FILE, button, caret, choose, dialog, message, newPhoneForEachTest, offers, offersNothing, openMenu, page, phone, save, start, startNew, use } from '../support/app.mjs';
import { unzip } from '../support/office.mjs';

newPhoneForEachTest();

const opened = () => page.evaluate(() => window.daftarOpened ?? null);
const addLink = (text, address) => page.evaluate(([text, address]) => {
  const { Asc } = window, { editor: api } = Asc, link = new Asc.CHyperlinkProperty();
  link.put_Text(text);
  link.put_Value(address);
  api.add_Hyperlink(link);
}, [text, address]);

/** Two lines: one with a link, and one after it with the caret. → where the link is on the screen */
async function linkInText(address, text = 'पता यहाँ') {
  await startNew('word');
  await start.word();
  await addLink(text, address);
  await phone.wait(100);
  const { x, y, height } = await caret();
  await page.keyboard.press('Enter');
  await phone.type('नीचे');
  await phone.wait(300);
  return [x - 12, y + height / 2];
}

test('a tap on a link in a document offers to open it, and says where it leads', async () => {
  await phone.tap(...await linkInText('https://example.com/bill?no=7'));
  assert.equal((await offers())[0], 'लिंक खोलें');
  await choose('open');
  assert.equal(await dialog().getByRole('heading').textContent(), 'example.com खोलें?');
  assert.match(await dialog().textContent(), /https:\/\/example\.com\/bill\?no=7/);
  assert.equal(await opened(), null, 'not before the person has said so');
  await button('रहने दें').tap();
  assert.equal(await opened(), null);
  await phone.wait(600);
  const { x, y, height } = await caret(); // it is still in the link
  await phone.tap(x, y + height / 2);
  await choose('open');
  await button('खोलें').tap();
  await page.waitForFunction(() => window.daftarOpened);
  assert.equal(await opened(), 'https://example.com/bill?no=7');
});

test('beside a link nothing of it is offered', async () => {
  const [x, y] = await linkInText('https://example.com');
  const { y: below, height } = await caret();
  await phone.tap(x, below + height / 2);
  if (!await offersNothing()) assert.ok(!(await offers()).includes('लिंक खोलें'));
  assert.ok(below > y);
});

test('a number is called and a letter is written by the phone', async () => {
  await phone.tap(...await linkInText('tel:+919800000000'));
  await choose('open');
  assert.equal(await dialog().getByRole('heading').textContent(), '+919800000000 खोलें?');
  await button('खोलें').tap();
  await page.waitForFunction(() => window.daftarOpened);
  assert.equal(await opened(), 'tel:+919800000000');
});

test('what is no address of the web stays closed', async () => {
  await phone.tap(...await linkInText('file:///sdcard/secret.docx'));
  await choose('open');
  await message('यह पता फ़ोन पर नहीं खुल सकता: file:///sdcard/secret.docx');
  assert.equal(await opened(), null);
});

test('a link to a place in the document goes there', async () => {
  await startNew('word');
  await start.word();
  await page.evaluate(() => {
    const { Asc } = window, { editor: api } = Asc, link = new Asc.CHyperlinkProperty();
    link.put_Text('ऊपर जाएँ');
    link.put_Bookmark('_top');
    for (let i = 0; i < 3; i++) api.put_AddPageBreak();
    api.add_Hyperlink(link);
  });
  await page.keyboard.press('End'); // the menu of the first tap goes
  await phone.wait(600);
  const { x, y, height } = await caret();
  await phone.tap(x - 12, y + height / 2);
  await choose('open');
  await phone.wait(300);
  assert.equal(await page.evaluate(() => window.Asc.editor.getCurrentPage()), 0);
  assert.equal(await opened(), null);
});

test('also in a document that is only read', async () => {
  const at = await linkInText('https://example.com/a');
  await openMenu('view');
  await use('reading');
  await phone.wait(600);
  await phone.tap(...at);
  assert.equal((await offers())[0], 'लिंक खोलें');
  await choose('open');
  assert.match(await dialog().textContent(), /https:\/\/example\.com\/a/);
  await button('खोलें').tap();
  await page.waitForFunction(() => window.daftarOpened);
});

test('Enter in the middle of a link makes a new line', async () => {
  await phone.tap(...await linkInText('https://example.com/a', 'एक दो'));
  await offers();
  await page.keyboard.press('Enter');
  await phone.wait(300);
  assert.equal(await dialog().count(), 0);
  assert.equal(await page.evaluate(() => window.Daftar.plainText(window.Asc.editor).split('\r\n').length), 4, 'three lines, and an end');
});

test('a link in a cell is opened from the menu beside the cell', async () => {
  await startNew('cell');
  await page.evaluate(() => {
    const { Asc } = window, link = new Asc.asc_CHyperlink();
    link.asc_setType(Asc.c_oAscHyperlinkType.WebLink);
    link.asc_setHyperlinkUrl('https://example.com/cell');
    link.asc_setText('बिल');
    Asc.editor.asc_insertHyperlink(link);
  });
  await phone.wait(300);
  assert.equal(await dialog().count(), 0);
  const holder = await page.locator('#holder').boundingBox();
  await phone.tap(holder.x + 60, holder.y + 32);
  assert.equal((await offers())[0], 'लिंक खोलें');
  await choose('open');
  assert.match(await dialog().textContent(), /https:\/\/example\.com\/cell/);
  await button('खोलें').tap();
  await page.waitForFunction(() => window.daftarOpened);
  assert.equal(await opened(), 'https://example.com/cell');
});

test('a link on a slide is opened, and Enter in it makes a new line', async () => {
  await startNew('slide');
  await start.slide();
  await addLink('एक दो', 'https://example.com/slide');
  await phone.wait(300);
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('ArrowLeft');
  await phone.wait(600);
  const { x, y, height } = await caret();
  await phone.tap(x, y + height / 2);
  assert.equal((await offers())[0], 'लिंक खोलें');
  await choose('open');
  assert.match(await dialog().textContent(), /https:\/\/example\.com\/slide/);
  await button('रहने दें').tap();
  await phone.wait(300);
  await phone.tap(x, y + height / 2);
  await page.keyboard.press('Enter');
  await phone.wait(300);
  assert.equal(await dialog().count(), 0);
  await save('slide');
  const slide = unzip((await phone.files())[FILE.slide]).xml('ppt/slides/slide1.xml');
  assert.match(slide, /एक<\/a:t>.*<a:br>.*<a:t> ?दो/s, 'a title has lines, not paragraphs');
});
