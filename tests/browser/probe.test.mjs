// What takes the click away from a tap?
import { test } from 'node:test';
import { button, openMenu, oneEditor, page, phone, use, tap } from '../support/app.mjs';
import { emptySlide, write } from '../support/menu-slide.mjs';
import { BARE, openPhone } from '../support/phone.mjs';

const WATCH = () => {
  window.log = [];
  const nameOf = (one) => one?.id || one?.dataset?.tool || one?.localName || String(one);
  for (const type of ['pointerdown', 'pointerup', 'pointercancel', 'touchstart', 'touchend', 'touchcancel', 'mousedown', 'mouseup', 'click', 'contextmenu', 'gotpointercapture', 'lostpointercapture'])
    window.addEventListener(type, (event) => { const at = `${Math.round(performance.now())} ${type} ${nameOf(event.target)} ${event.pointerId ?? ''}`; setTimeout(() => window.log.push(at + (event.defaultPrevented ? ' PREVENTED' : ''))); }, true);
};
const told = (page) => page.evaluate(async () => { await new Promise((r) => setTimeout(r, 400)); return window.log.splice(0).join(' | '); });

const PAGE = `${BARE}<style>body{margin:0}#layer{position:absolute;inset:100px 0 0;background:#ccc;touch-action:none}button{width:90px;height:60px}</style><button id="save">save</button>`;
for (const [name, how] of Object.entries({
  'captured, gone in pointerup': { capture: true, at: 'pointerup' }, 'gone in pointerup': { capture: false, at: 'pointerup' },
  'captured, gone in touchend': { capture: true, at: 'touchend' }, 'captured, released, gone in pointerup': { capture: true, release: true, at: 'pointerup' },
  'captured, gone after a moment': { capture: true, at: 'pointerup', later: true }, 'captured, gone in lostpointercapture': { capture: true, at: 'lostpointercapture' },
})) for (const moves of [true, false]) test(`bare: ${name}, ${moves ? 'moved' : 'tapped'}`, async () => {
  const one = await openPhone('/', { html: PAGE });
  await one.page.evaluate(WATCH);
  await one.page.evaluate(({ capture, release, at, later }) => {
    const layer = document.body.appendChild(Object.assign(document.createElement('div'), { id: 'layer' }));
    layer.onpointerdown = ({ pointerId }) => { if (capture) layer.setPointerCapture(pointerId); };
    layer.addEventListener(at, ({ pointerId }) => { if (release) layer.releasePointerCapture(pointerId); if (later) setTimeout(() => layer.remove()); else layer.remove(); });
  }, how);
  if (moves) await one.drag([[100, 300]], [[140, 300]], [[180, 330]]);
  else await one.tap(100, 300);
  await one.page.waitForTimeout(300);
  const first = await told(one.page);
  await one.page.locator('#save').tap();
  const second = await told(one.page);
  await one.page.locator('#save').tap();
  console.log(`PROBE ${name} ${moves}: ${second.includes('click') ? 'CLICK' : 'NO CLICK'}\n   1: ${first}\n   2: ${second}\n   3: ${await told(one.page)}`);
  await one.close();
});

oneEditor('slide');
test('app: a way', async () => {
  await page.evaluate(WATCH);
  await write('animations', 'शीर्षक');
  await use('drawingsList', 'drawing-1');
  await page.locator('#menu').getByRole('button', { name: 'वापस' }).tap();
  await use('effect', 'effect-own');
  const { x, y, width, height } = await page.locator('#pathDrawing').boundingBox();
  await told(page);
  await phone.drag([[x + width * 0.3, y + height / 2]], [[x + width * 0.3 + 40, y + height / 2]], [[x + width * 0.3 + 80, y + height / 2 + 60]]);
  await phone.wait(300);
  const first = await told(page);
  await button('सेव').tap();
  const second = await told(page);
  await button('सेव').tap();
  console.log(`PROBE app way\n   1: ${first}\n   2: ${second}\n   3: ${await told(page)}`);
});
