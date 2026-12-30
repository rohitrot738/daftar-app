import { test } from 'node:test';
import { oneEditor, openMenu, page, phone, tap, use } from '../support/app.mjs';
import { write } from '../support/menu-slide.mjs';

oneEditor('slide');
const small = (i) => page.locator(`.sorter .slide[data-slide="${i}"]`);
const middleOf = async (element) => { const { x, y, width, height } = await element.boundingBox(); return [x + width / 2, y + height / 2, width, height]; };
for (const [name, waits] of [['at once', false], ['when the pictures are there', true], ['at once again', false]]) test(name, async () => {
  await write(null, 'एक');
  for (const title of ['दो', 'तीन']) { await tap('addSlide'); await phone.wait(); await phone.type(title); }
  await openMenu('view');
  await page.evaluate(() => {
    window.probe = [];
    const told = window.told ??= window.Daftar.moveSlides;
    window.Daftar.moveSlides = (api, ...more) => { window.probe.push(`moveSlides ${JSON.stringify(more)}`); return told(api, ...more); };
    if (window.isTold) return;
    window.isTold = true;
    for (const type of ['touchstart', 'touchmove', 'touchend', 'touchcancel', 'pointercancel', 'click']) window.addEventListener(type, (event) => {
      const { clientX: x, clientY: y } = event.changedTouches?.[0] ?? event;
      window.probe.push([Math.round(performance.now()), type, Math.round(x), Math.round(y), document.querySelector('.lifted') ? 'lifted' : '', ...document.elementsFromPoint(x, y).map((one) => one.dataset?.slide ?? one.nodeName)].join(' '));
    }, { capture: true, passive: true });
  });
  await use('slidesSmall');
  if (waits) await page.waitForFunction(() => document.querySelectorAll('.sorter img[src]').length === 3);
  const [x, y, , height] = await middleOf(small(2)), [toX, toY, width, first] = await middleOf(small(0));
  await phone.drag([[x, y]], () => page.locator('.sorter .lifted').waitFor(), [[(x + toX) / 2, (y + toY) / 2]], [[toX - width / 4, toY]], 200);
  await phone.wait();
  console.log(`PROBE ${name}: from ${[x, y, height]} to ${[toX, toY, width, first]}, chosen ${JSON.stringify(await page.evaluate(() => window.Daftar.slides(window.Asc.editor).map(({ title, isChosen }) => [title, isChosen])))}\n${await page.evaluate(() => window.probe.join('\n'))}`);
  await page.getByRole('button', { name: 'बंद करें' }).last().tap();
});
