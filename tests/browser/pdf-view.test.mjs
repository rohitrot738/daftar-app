// Reading a PDF: tests/fixtures/pages.pdf has six pages, contents, links and details (make_fixtures.py says what is on them).
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, button, clipboard, dialog, fixture, isHome, message, newPhoneForEachTest, openFile, page, phone, ready, status } from '../support/app.mjs';
import { findPicture } from '../support/picture.mjs';

newPhoneForEachTest();
const PAGES = 'रिपोर्ट.pdf', [WIDTH, HEIGHT] = [595.28, 841.89]; // A4 in points

async function openPdf(name = PAGES, bytes = fixture('pages.pdf'), state) {
  const id = await phone.addFile(name, bytes, state);
  await openFile('pdf', id);
  await ready();
  return id;
}
const tool = (id) => page.locator(`#toolbar [data-tool="${id}"]`);
const place = () => tool('page').innerText();
const isAt = (text) => page.waitForFunction((text) => document.querySelector('#toolbar [data-tool=page]').textContent === text, text);
const zoom = () => page.evaluate(() => window.Daftar.pdfZoom(window.Asc.editor));
/** Where a place of the file is in the window. x and y in points, from the corner that PDFs count from. */
const spot = (x, y, number = 1, height = HEIGHT) => page.evaluate(([number, x, y]) => {
  const { x: left, y: top } = document.getElementById('holder').getBoundingClientRect();
  const matrix = window.inside.Asc.editor.DocumentRenderer.getPDFDoc().pagesTransform[number - 1].invert;
  return [left + matrix.TransformPointX(x, y), top + matrix.TransformPointY(x, y)];
}, [number, x, height - y]);
const choice = () => page.evaluate(() => window.Asc.editor.asc_GetSelectedText().trim());
const menu = () => page.locator('.popup');
async function goTo(number) {
  await tool('page').tap();
  await dialog().getByRole('textbox').fill(number);
  await button('इस पन्ने पर जाएँ').tap();
}
async function inSheet(name) {
  await page.locator('#file').tap();
  await dialog().getByRole('button', { name, exact: true }).tap();
}
/** What the phone got for sending or printing. */
async function got(what) {
  await page.waitForFunction((what) => window[what], what);
  const { name, mime, bytes } = await page.evaluate((what) => ({ ...window[what], bytes: window[what].bytes.toBase64() }), what);
  return { name, mime, bytes: Buffer.from(bytes, 'base64') };
}

test('a PDF opens from the home screen, as wide as the phone, and is listed there', async () => {
  const chooser = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'फ़ोन से फ़ाइल खोलें' }).tap();
  await (await chooser).setFiles({ name: PAGES, mimeType: 'application/pdf', buffer: fixture('pages.pdf') });
  await page.waitForURL(/\/page\/pdf\/index\.html\?type=pdf&file=/);
  await ready();
  assert.equal(await page.locator('#name').innerText(), 'रिपोर्ट');
  assert.equal(await status(), 'सेव है');
  assert.equal(await place(), '1/6');
  assert.ok(Math.abs(await zoom() - 1) < 0.01);
  for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, name);
  assert.deepEqual(await phone.tooTight(), []);
  await page.locator('#back').tap();
  await isHome();
  await page.getByRole('link', { name: 'रिपोर्ट' }).tap();
  await ready();
  assert.equal(await place(), '1/6');
});

test('a file from another app opens, whatever it is called, and is not listed', async () => {
  await openPdf('DOC-20261230-WA0001', fixture('hindi.pdf'), { passing: true });
  assert.equal(await place(), '1/1');
  await back();
  await isHome();
  await page.locator('main[aria-busy=false]').waitFor();
  assert.equal(await page.getByRole('link', { name: 'DOC-20261230' }).count(), 0);
});

test('the pages follow a finger, and the number of the page with them', async () => {
  await openPdf();
  for (let i = 0; i < 4; i++) await phone.drag([[200, 650]], [[200, 500]], [[200, 350]], [[200, 200]], 100);
  await page.waitForFunction(() => parseInt(document.querySelector('#toolbar [data-tool=page]').textContent) > 1);
  assert.equal(await page.locator('.handle:visible').count(), 0);
});

test('a page is chosen by its number or on the slider, and the file opens there again', async () => {
  const id = await openPdf();
  await goTo('९');
  await dialog().getByText('1 से 6 तक का नंबर लिखें।').waitFor();
  assert.deepEqual(await phone.tooTight(), []);
  await dialog().getByRole('textbox').fill('४');
  await button('इस पन्ने पर जाएँ').tap();
  await isAt('4/6');
  await tool('page').tap();
  assert.equal(await dialog().getByRole('textbox').inputValue(), '4');
  await dialog().getByRole('slider').fill('6');
  await isAt('6/6');
  await back(); // the sheet
  const drawing = await findPicture(page, [0, 0, 0]);
  assert.ok(drawing && drawing.right - drawing.left > 150, 'the drawing on the last page is on the screen');
  await back();
  await isHome();
  await openFile('pdf', id);
  await ready();
  assert.equal(await place(), '6/6');
});

test('the contents of the file lead to their pages', async () => {
  await openPdf();
  await tool('contents').tap();
  assert.deepEqual((await dialog().getByRole('button').allInnerTexts()).map((text) => text.replace(/\s+/g, ' ')).slice(0, 4),
    ['Start 1', 'Birds of the river 2', 'A page across 3', 'The end 5']);
  assert.deepEqual(await phone.tooTight(), []);
  await dialog().getByRole('button', { name: 'The end' }).tap();
  await isAt('5/6');
  assert.equal(await dialog().count(), 0);
});

test('a file without contents says so', async () => {
  await openPdf('पत्र.pdf', Buffer.from(fixture('hindi.pdf').toString('latin1').replace('/Outlines ', '/Outsides '), 'latin1'));
  assert.equal(await tool('contents').getAttribute('aria-disabled'), 'true');
  await tool('contents').tap({ force: true });
  await message('इस PDF में विषय सूची नहीं है');
});

test('a link goes to its place in the file, and one to the internet asks first', async () => {
  await openPdf();
  await phone.tap(...await spot(100, HEIGHT - 90 - 118));
  await isAt('5/6');
  await goTo('1');
  await isAt('1/6');
  await phone.wait(600);
  await phone.tap(...await spot(120, HEIGHT - 90 - 196));
  await dialog().getByText('www.example.com').first().waitFor();
  await button('खोलें').tap();
  assert.equal(await page.waitForFunction(() => window.daftarOpened).then((it) => it.jsonValue()), 'https://www.example.com/birds');
});

test('all places with a word are found, one after the other', async () => {
  await openPdf();
  await button('खोजें').tap();
  const field = page.locator('#search input').first(), count = page.locator('#search output');
  const says = (text) => page.locator('#search output', { hasText: text }).waitFor();
  await field.fill('kingfisher');
  await says('1/3');
  await isAt('2/6').catch(() => {}); // the bar covers the number
  for (const { name, width, height } of await phone.controls()) assert.ok(width >= 48 && height >= 48, name);
  assert.deepEqual(await phone.tooTight(), []);
  await button('अगला').tap();
  await says('2/3');
  await button('अगला').tap();
  await says('3/3');
  await button('अगला').tap();
  await says('1/3');
  await button('पिछला').tap();
  await says('3/3');
  await button('A और a अलग').tap();
  await says('/2');
  await field.fill('whale');
  await says('नहीं मिला');
  await field.fill('');
  assert.equal(await count.innerText(), '');
  await back();
  assert.ok(await page.locator('#search').isHidden());
  const [, y] = await spot(100, HEIGHT - 90 - 45, 5), { y: top, height } = await page.locator('#holder').boundingBox();
  assert.ok(y > top && y < top + height, 'the last place is still to be seen');
});

test('a long press chooses a word, the handles choose more, and it is copied', async () => {
  await openPdf();
  await goTo('2');
  await isAt('2/6');
  await phone.wait(600);
  const line = HEIGHT - 90 - 50 + 5;
  await phone.hold(...await spot(120, line, 2)); // The kingfisher sits by the water.
  await menu().waitFor();
  assert.equal(await choice(), 'kingfisher');
  assert.deepEqual(await phone.tooTight(), []);
  for (const handle of await page.locator('.handle').all()) assert.ok(await handle.isVisible());

  const from = await page.locator('.handle[data-end=end]').boundingBox(), [toX] = await spot(330, line, 2), [endX] = await spot(192, line, 2);
  const x = from.x + 12, y = from.y + 12;
  await phone.drag([[x, y]], [[x + 40, y]], [[x + toX - endX, y]], 100);
  assert.match(await choice(), /^kingfisher sits by the/);
  const start = await page.locator('.handle[data-end=start]').boundingBox();
  await phone.drag([[start.x + 36, start.y + 12]], [[start.x + 10, start.y + 12]], [[1, start.y + 12]], 100);
  assert.match(await choice(), /^The kingfisher sits by the/);
  await menu().waitFor();
  await menu().getByRole('button', { name: 'कॉपी' }).tap();
  await message('कॉपी हो गया');
  assert.match(await clipboard(), /^The kingfisher sits by the/);
  assert.equal(await choice(), '');
  await menu().waitFor({ state: 'hidden' });
});

test('the handles pass each other, and one of them takes the next lines', async () => {
  await openPdf();
  await goTo('2');
  await isAt('2/6');
  await phone.wait(600);
  await phone.hold(...await spot(120, HEIGHT - 90 - 90 + 5, 2)); // It waits for a small fish.
  await menu().waitFor();
  const from = await page.locator('.handle[data-end=end]').boundingBox(), [, y] = await spot(120, HEIGHT - 90 - 50 + 5, 2), [, own] = await spot(120, HEIGHT - 90 - 90 + 5, 2);
  await phone.drag([[from.x + 12, from.y + 12]], [[from.x + 12, from.y - 5]], [[from.x + 12, from.y + 12 + y - own]], 100);
  const text = await choice();
  assert.match(text, /the water\.[\s\S]+It/);
  assert.doesNotMatch(text, /small/);
});

test('a long press a little beside a line chooses its first or last word, and one far from it nothing', async () => {
  await openPdf();
  await goTo('2');
  await isAt('2/6');
  await phone.wait(600);
  const line = HEIGHT - 90 - 50 + 5, [left, y] = await spot(72, line, 2);
  await phone.hold(left - 10, y); // The kingfisher sits by the water.
  await menu().waitFor();
  assert.equal(await choice(), 'The');
  const [right] = await spot(72 + 253, line, 2);
  await phone.hold(right + 10, y);
  await phone.wait(600);
  assert.match(await choice(), /^water\.?$/);
  await phone.hold(...await spot(450, line, 2));
  await phone.wait(600);
  assert.equal(await choice(), '');
});

test('everything is chosen at once, and a tap or the back key chooses nothing again', async () => {
  await openPdf();
  await phone.hold(...await spot(100, HEIGHT - 90 - 45));
  await menu().waitFor();
  await menu().getByRole('button', { name: 'सब चुनें' }).tap();
  await page.waitForFunction(() => /This report has six pages\.[\s\S]+one more kingfisher\./.test(window.Asc.editor.asc_GetSelectedText())); // the last page has no text
  await back();
  assert.equal(await choice(), '');
  await phone.hold(...await spot(100, HEIGHT - 90 - 45));
  await menu().waitFor();
  await phone.wait(600);
  await phone.tap(...await spot(300, 200));
  await page.waitForFunction(() => !window.Asc.editor.asc_GetSelectedText());
  await menu().waitFor({ state: 'hidden' });
  assert.equal(await place(), '1/6');
});

test('Hindi is found and copied as it was written', async () => {
  await openPdf('पत्र.pdf', fixture('hindi.pdf'));
  const text = await page.evaluate(() => {
    window.Daftar.chooseAllInPdf(window.Asc.editor);
    return window.Asc.editor.asc_GetSelectedText();
  });
  assert.match(text, /मासिक रिपोर्ट/);
  assert.match(text, /यह एक परीक्षण दस्तावेज़ है। मोटा और तिरछा text in English\./);
  await button('खोजें').tap();
  const field = page.locator('#search input').first(), says = (text) => page.locator('#search output', { hasText: text }).waitFor();
  await field.fill('रिपोर्ट');
  await says('1/1');
  await field.fill('कहीं नहीं');
  await says('नहीं मिला');
  await field.fill('मोटा और तिरछा text'); // in four fonts, and its spaces come first in the file
  await says('1/1');
});

test('two taps show a place larger and back, and a button shows the whole page', async () => {
  await openPdf();
  await phone.doubleTap(...await spot(150, HEIGHT - 100));
  await page.waitForFunction(() => Math.abs(window.Daftar.pdfZoom(window.Asc.editor) - 2) < 0.05);
  await phone.wait(600);
  assert.equal(await choice(), '');
  await phone.doubleTap(200, 400);
  await page.waitForFunction(() => Math.abs(window.Daftar.pdfZoom(window.Asc.editor) - 1) < 0.01);
  await goTo('3'); // it lies across
  await isAt('3/6');
  const wide = await zoom();
  await tool('fit').tap();
  assert.equal(await tool('fit').getAttribute('aria-pressed'), 'true');
  await tool('fit').tap();
  assert.equal(await tool('fit').getAttribute('aria-pressed'), 'false');
  assert.equal(await zoom(), wide);
  assert.equal(await place(), '3/6');
});

test('two fingers zoom', async () => {
  await openPdf();
  await phone.drag([[150, 400], [250, 400]], [[120, 400], [280, 400]], [[80, 400], [320, 400]], [[50, 400], [350, 400]], 100);
  await page.waitForFunction(() => window.Daftar.pdfZoom(window.Asc.editor) > 1.5);
  assert.equal(await menu().isVisible(), false);
});

test('two fingers move the pages, which keep their size', async () => {
  await openPdf();
  const where = () => page.evaluate(() => ({ y: window.Asc.editor.getCurScroll().y, zoom: window.Daftar.pdfZoom(window.Asc.editor) })), before = await where();
  await phone.drag([[150, 600], [250, 600]], [[150, 500], [255, 500]], [[150, 400], [250, 400]], [[150, 300], [245, 300]], 100);
  await phone.wait();
  const after = await where();
  assert.ok(Math.abs(after.y - before.y - 300) < 110, `${before.y} → ${after.y}`); // the first step tells the engine only that they move
  assert.equal(after.zoom, before.zoom);
});

test('at night the paper is dark, also the next time', async () => {
  const id = await openPdf();
  const light = async () => page.evaluate(async (picture) => {
    const image = await createImageBitmap(await (await fetch(picture)).blob()).catch(() => null);
    const context = new OffscreenCanvas(image.width, image.height).getContext('2d');
    context.drawImage(image, 0, 0);
    const { data } = context.getImageData(0, 0, image.width, image.height);
    return data.reduce((sum, value) => sum + value, 0) / data.length;
  }, `data:image/png;base64,${(await page.locator('#holder').screenshot()).toString('base64')}`);
  assert.ok(await light() > 200);
  await tool('night').tap();
  assert.ok(await light() < 128);
  assert.equal(await tool('night').getAttribute('aria-pressed'), 'true');
  await openFile('pdf', id);
  await ready();
  assert.ok(await light() < 128);
  await tool('night').tap();
  assert.ok(await light() > 200);
});

test('a file with a password opens with it, and says why it cannot be printed', async () => {
  const id = await phone.addFile('वेतन.pdf', fixture('locked.pdf'));
  const field = () => dialog().locator('input');
  await openFile('pdf', id);
  await dialog().getByText('"वेतन.pdf" पर पासवर्ड लगा है').waitFor();
  await field().fill('4321');
  await button('खोलें').tap();
  await dialog().getByText('यह "वेतन.pdf" का पासवर्ड नहीं है').waitFor();
  await field().fill('1234');
  await button('खोलें').tap();
  await ready();
  assert.equal(await place(), '1/6');
  await inSheet('प्रिंट करें');
  await message('इस PDF पर पासवर्ड है');
  assert.equal(await page.evaluate(() => window.daftarPrinted), undefined);
  await openFile('pdf', id);
  await field().waitFor();
  await button('अभी नहीं').tap();
  await isHome();
});

test('a file with the marks of other programs opens, whatever they left out', async () => {
  await openPdf('निशान.pdf', fixture('marked.pdf'));
  assert.equal(await place(), '1/2');
  const answers = await page.evaluate(() => window.inside.Asc.editor.DocumentRenderer.getPDFDoc().annots
    .flatMap((mark) => mark.GetReplies().map((answer) => [mark.GetName(), answer.GetContents(), answer.GetModDate() ?? null])));
  assert.deepEqual(answers, [
    ['light', 'A kingfisher.', Date.UTC(2026, 0, 5, 10, 30)],
    ['light', 'नीली वाली?', null], // it has no dates
    ['square', 'Why?', Date.UTC(2026, 0, 5, 10, 30)], // the square has no text
  ]);
});

test('the file is copied, sent and printed as it is', async () => {
  await openPdf();
  await inSheet('फ़ाइल भेजें');
  assert.deepEqual(await got('daftarSent'), { name: PAGES, mime: 'application/pdf', bytes: fixture('pages.pdf') });
  await inSheet('प्रिंट करें');
  assert.deepEqual((await got('daftarPrinted')).bytes, fixture('pages.pdf'));
  await inSheet('कॉपी सेव करें');
  await page.locator('.toast.shown', { hasText: 'सेव हो गई' }).waitFor();
  const files = Object.values(await phone.files());
  assert.equal(files.length, 2);
  for (const bytes of files) assert.deepEqual(Buffer.from(bytes), fixture('pages.pdf'));
});

test('the file says who wrote it, and when', async () => {
  await openPdf();
  await inSheet('फ़ाइल की जानकारी');
  const text = await dialog().innerText();
  for (const part of ['मासिक रिपोर्ट', 'आशा वर्मा', 'Birds', 'river, birds', 'make_fixtures.py', PAGES]) assert.ok(text.includes(part), `${part} in ${text}`);
  assert.match(text, /पन्ने\s+6/);
  assert.deepEqual(await phone.tooTight(), []);
});

test('a broken file is not opened, and the person hears why', async () => {
  for (const bytes of [Buffer.from('%PDF-1.7\nnothing'), fixture('pages.pdf').subarray(0, 700)]) {
    await openFile('pdf', await phone.addFile('आधी.pdf', bytes));
    await dialog().getByText('"आधी.pdf" नहीं खुली').waitFor();
    assert.match(await dialog().innerText(), /ख़राब है या अधूरी/);
    await button('होम पर जाएँ').tap();
    await isHome();
  }
});
