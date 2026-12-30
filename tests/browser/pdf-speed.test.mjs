// Nothing stands still for a PDF: its pages are drawn beside the page, and seen before the engine is ready.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { newPhoneForEachTest, openFile, page, phone, ready } from '../support/app.mjs';
import { plainPdf } from '../support/plain-pdf.mjs';

newPhoneForEachTest();
const COLORS = ['1 0 0', '0 0.6 0', '0 0 1', '0.8 0.6 0', '0.6 0 0.8', '0 0.6 0.6'];
/** Each page has its own colour all over the upper half. */
const colorful = plainPdf(COLORS.map((color) => `${color} rg 0 421 596 421 re f`));

async function begin(bytes) {
  const id = await phone.addFile('रंग.pdf', bytes);
  await openFile('pdf', id);
}
const pageOfEngine = () => page.evaluate(() => window.Asc.editor.getCurrentPage());
const isDrawn = () => page.waitForFunction(() => window.Daftar.isPdfDrawn(window.Asc.editor));
/** What is in the middle of the holder, some px from its top: [red, green, blue]. */
async function colorAt(down) {
  const { x, y, width } = await page.locator('#holder').boundingBox();
  const picture = await page.screenshot({ clip: { x: x + width / 2, y: y + down, width: 2, height: 2 }, scale: 'css' });
  return page.evaluate(async (data) => {
    const context = new OffscreenCanvas(2, 2).getContext('2d');
    context.drawImage(await createImageBitmap(await (await fetch(data)).blob()), 0, 0);
    return [...context.getImageData(0, 0, 1, 1).data.slice(0, 3)];
  }, `data:image/png;base64,${picture.toString('base64')}`);
}
const isLike = (color, wanted) => assert.ok(color.every((value, i) => Math.abs(value - wanted[i]) < 12), `${color} instead of ${wanted}`);

test('the pages are seen and scroll before the engine is ready, which then shows the same place', async () => {
  let letGo;
  const held = new Promise((resolve) => { letGo = resolve; });
  await page.route('**/word/sdk-all.js', async (route) => {
    await held;
    await route.continue();
  });
  const opening = begin(colorful); // it is only done with the engine
  await page.locator('#cover[data-early] canvas').first().waitFor();
  isLike(await colorAt(100), [255, 0, 0]);
  assert.equal(await page.locator('#name').innerText(), 'रंग');
  await page.locator('.early').evaluate((view) => { view.scrollTop = view.scrollHeight / 2; });
  await page.waitForTimeout(500);
  const early = await page.locator('#holder').boundingBox(), before = [await colorAt(20), await colorAt(300), await colorAt(early.height - 20)];
  letGo();
  await opening;
  await ready();
  assert.equal(await page.locator('.early').count(), 0);
  assert.deepEqual([await colorAt(20), await colorAt(300), await colorAt(early.height - 20)], before);
  assert.equal(await pageOfEngine(), 3);
});

test('the page that shows a PDF never draws it itself, also not in a new size', async () => {
  await page.addInitScript(() => {
    window.drawnHere = 0;
    window.AscViewer = new Proxy({}, { set(target, name, value) {
      target[name] = value;
      if (name !== 'CDrawingFile') return true;
      const { getPagePixmap } = value.prototype;
      value.prototype.getPagePixmap = function (...what) {
        ++window.drawnHere;
        return getPagePixmap.apply(this, what);
      };
      return true;
    } });
  });
  await begin(colorful);
  await ready();
  for (const number of [1, 2, 4]) { // the last one does not come to the top
    await page.evaluate((number) => window.Asc.editor.goToPage(number), number);
    await isDrawn();
    isLike(await colorAt(100), COLORS[number].split(' ').map((part) => 255 * part));
  }
  await page.evaluate(() => window.Daftar.zoomPdfAt(window.Asc.editor, 200, 300));
  await isDrawn();
  assert.equal(await page.evaluate(() => window.drawnHere), 0);
});

test('where the pages cannot be drawn beside the page, it draws them itself', async () => {
  await page.route('**/pdf/draw.js', (route) => route.abort());
  await begin(colorful);
  await ready();
  isLike(await colorAt(100), [255, 0, 0]);
  await page.evaluate(() => window.Asc.editor.goToPage(4));
  await page.waitForTimeout(300);
  isLike(await colorAt(100), [153, 0, 204]);
});

test('letters of a font that is not in the file are seen', async () => {
  await begin(plainPdf(['BT /F1 400 Tf 60 420 Td (MM) Tj ET']));
  await ready();
  const dark = await page.locator('#id_viewer').evaluate((canvas) => {
    const { data } = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height);
    let count = 0;
    for (let i = 0; i < data.length; i += 4) count += data[i] < 60 && data[i + 3] > 200;
    return count / (data.length / 4);
  });
  assert.ok(dark > 0.03, `${dark}`);
});
