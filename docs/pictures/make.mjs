// Takes the pictures of the README: the app in a phone-sized browser, with files that are written in it first.
// npm run build && node docs/pictures/make.mjs
import { at, button, FILE, isHome, newestFile, openFile, openMenu, page, phone, ready, save, start, startNew, tap, usePhone } from '../../tests/support/app.mjs';
import { openPhone } from '../../tests/support/phone.mjs';
import { t } from '../../web/js/strings.js';

const picture = (name) => page.screenshot({ path: `docs/pictures/${name}.png` });
async function key(name) {
  await page.keyboard.press(name);
  await phone.wait(60);
}
async function home() {
  await page.goto('/');
  await isHome();
  await phone.wait();
}

/** The file that was just written gets its own name, and is opened again. */
async function openAs(type, name) {
  await save(type);
  const id = await phone.addFile(name, await newestFile());
  await openFile(type, id);
  await ready();
}

usePhone(await openPhone('/'));

await startNew('word');
await start.word();
await tap('style', 'heading1', 'style');
await phone.insert('छुट्टी के लिए आवेदन');
for (const line of ['सेवा में,', 'प्रबंधक, मुंबई शाखा', 'महोदय, मेरी बहन की शादी 12 फ़रवरी को है। मुझे चार दिन की छुट्टी चाहिए।', 'इन दिनों का काम ऐसे बँटेगा:']) {
  await key('Enter');
  await phone.insert(line);
}
await key('Enter');
await tap('bullets');
await phone.insert('बिल और रसीदें: सुनीता');
await key('Enter');
await phone.insert('ग्राहकों के फ़ोन: इमरान');
await openAs('word', 'छुट्टी का आवेदन.docx');
await phone.tap(...await at(0, 160));
await phone.wait();
await picture('word');
await openMenu('insert');
await phone.wait();
await picture('menu');

await home();
await startNew('cell');
await start.cell();
await phone.wait();
for (const row of [['खर्च', 'रुपये'], ['किराया', '12000'], ['बिजली', '1840'], ['राशन', '6500'], ['फ़ीस', '3200'], ['कुल', '=SUM(B2:B5)']]) {
  await phone.insert(row[0]);
  await key('Tab');
  await phone.insert(row[1]);
  await key('Enter');
}
const choose = (cells) => page.evaluate((cells) => window.Asc.editor.asc_findCell(cells), cells);
await choose('A1:B1');
await tap('bold', 'fill', 'fill-92D050', 'fill');
await choose('B2:B6');
await tap('format', 'money', 'format');
await choose('A6:B6');
await tap('bold', 'borders', 'outerBorders', 'borders');
await openAs('cell', 'घर का खर्च.xlsx');
await choose('B6');
await phone.wait();
await picture('cell');

await home();
await startNew('slide');
await start.slide();
await phone.insert('सालाना बैठक');
const slide = await page.locator('#id_main_view').boundingBox();
await phone.doubleTap(slide.x + slide.width / 2, slide.y + slide.height / 2 + 35);
await phone.wait(600);
await phone.insert('मुंबई शाखा, 2026');
await tap('addSlide');
await phone.wait();
await phone.insert('इस साल क्या हुआ');
await openAs('slide', 'सालाना बैठक.pptx');
await picture('slide');

await home();
for (const name of Object.values(FILE)) await button(t('removeRecent', { name })).tap();
await phone.wait();
await picture('home');
process.exit();
