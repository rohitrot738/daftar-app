// What takes the click away from a tap?
import { test } from 'node:test';
import { button, openMenu, oneEditor, page, phone, use, tap } from '../support/app.mjs';
import { emptySlide, write } from '../support/menu-slide.mjs';
import { BARE, openPhone } from '../support/phone.mjs';

const WATCH = () => {
  window.log = [];
  const nameOf = (one) => one?.id || one?.dataset?.tool || one?.localName || String(one);
  for (const type of ['pointerdown', 'pointerup', 'pointercancel', 'touchstart', 'touchend', 'touchcancel', 'mousedown', 'mouseup', 'click', 'contextmenu', 'scroll', 'scrollend', 'focusin', 'gotpointercapture', 'lostpointercapture'])
    window.addEventListener(type, (event) => { const at = `${Math.round(performance.now())} ${type} ${nameOf(event.target)} ${event.pointerId ?? ''}`; setTimeout(() => window.log.push(at + (event.defaultPrevented ? ' PREVENTED' : ''))); }, true);
};
const told = (page) => page.evaluate(async () => { await new Promise((r) => setTimeout(r, 400)); return window.log.splice(0).join(' | '); });

oneEditor('slide');
test('watch', () => page.evaluate(WATCH));
const box = async () => { const { x, y, width, height } = await page.locator('#id_main_view').boundingBox(); return [x + width * 0.3, y + height / 2]; };
async function begin(own = true) {
  await write('animations', 'शीर्षक');
  await use('drawingsList', 'drawing-1');
  await page.locator('#menu').getByRole('button', { name: 'वापस' }).tap();
  if (own) await use('effect', 'effect-own'); else await button('मेनू बंद करें').tap();
  await told(page);
}
const way = async (...more) => { const [x, y] = await box(); await phone.drag([[x, y]], [[x + 40, y]], [[x + 80, y + 60]], ...more); };
const WAYS = {
  'as in the test': async () => { await begin(); await way(); await phone.wait(300); },
  'three seconds later': async () => { await begin(); await way(); await phone.wait(3000); },
  'the finger rests before it goes up': async () => { await begin(); await way(700); await phone.wait(300); },
  'the layer goes a moment later': async () => {
    await begin();
    await page.evaluate(() => { const remove = Element.prototype.remove; Element.prototype.remove = function () { if (this.id === 'pathDrawing') setTimeout(() => { Element.prototype.remove = remove; remove.call(this); }, 200); else remove.call(this); }; });
    await way(); await phone.wait(600);
  },
  'no capture': async () => { await begin(); await page.evaluate(() => { Element.prototype.setPointerCapture = () => {}; }); await way(); await phone.wait(300); },
  'cancelled by the button after a way that is too short': async () => { await begin(); const [x, y] = await box(); await phone.drag([[x, y]], [[x + 1, y]]); await phone.wait(300); await page.locator('#pathCancel').tap(); await phone.wait(300); },
  'a drag on the slide': async () => { await begin(false); await way(); await phone.wait(300); },
  'nothing before': async () => { await begin(false); },
};
for (const [name, act] of Object.entries(WAYS)) test(name, async () => {
  await act();
  const first = await told(page);
  await button('सेव').tap();
  const second = await told(page);
  console.log(`PROBE ${name}: ${second.includes('click') ? 'CLICK' : 'NO CLICK'}\n   1: ${first}\n   2: ${second}`);
  await phone.wait(2500);
});
test('the engine takes the way, no finger', async () => {
  await begin(false);
  await page.evaluate(() => window.Daftar.putPath(window.Asc.editor, [[0.2, 0], [0.2, 0.2]]));
  await phone.wait(300);
  await button('सेव').tap();
  const second = await told(page);
  console.log(`PROBE engine alone: ${second.includes('click') ? 'CLICK' : 'NO CLICK'}\n   2: ${second}`);
  await phone.wait(2500);
});
