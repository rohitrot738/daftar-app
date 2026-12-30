import assert from 'node:assert/strict';
import test from 'node:test';
import { createPictures } from '../../web/js/pdf/pictures.js';

const tick = () => new Promise((resolve) => { setTimeout(resolve, 5); });
const page = (number, width = 100) => ({ page: number, width, height: 100, color: 1 });

/** The one who draws, whose answers the test gives. */
async function start(pages = 10, isHeard = true) {
  const worker = { sent: [], postMessage: (work) => worker.sent.push(work), terminate() { worker.isGone = true; } };
  const pictures = createPictures({ worker, pickFont: async (name, style) => `${name}-${style}` });
  if (isHeard) pictures.onText(() => {});
  const say = async (data) => {
    worker.onmessage({ data });
    await tick();
  };
  const drawn = (one) => say({ drawn: one, picture: { of: `${one.page}:${one.width}`, close() { this.isClosed = true; } } });
  const last = () => worker.sent.at(-1);
  const opened = pictures.open(new Uint8Array(3), '');
  await say({ opened: Array.from({ length: pages }, () => ({ width: 8, height: 11, turn: 0 })), isLocked: false });
  assert.equal((await opened).length, pages);
  return { worker, pictures, say, drawn, last };
}

test('what is seen is drawn first, then what is around it, and then the text of all pages is read', async () => {
  const { worker, pictures, say, drawn, last } = await start(3);
  await say({ read: 0, text: null }); // it had begun with that, for nobody wanted anything
  worker.sent.length = 0;
  await say({ read: 1, text: null });
  await say({ read: 2, text: null });
  pictures.want([page(1), page(2)], [page(0)]);
  for (const number of [1, 2, 0]) {
    assert.deepEqual(last(), { draw: page(number) });
    await drawn(page(number));
  }
  assert.equal(pictures.take(1, 100, 100, 1).of, '1:100');
  assert.equal(pictures.isDone(), true);
  assert.equal(worker.sent.filter((work) => 'draw' in work).length, 3, 'nothing is drawn twice');
});

test('only one thing is asked for at a time, so what is wanted now never waits behind what was wanted before', async () => {
  const { worker, pictures, drawn, say, last } = await start();
  await say({ read: 0, text: null });
  worker.sent.length = 0;
  await say({ read: 1, text: null }); // it goes on reading
  pictures.want([page(1)], [page(2), page(3)]);
  pictures.want([page(7)], [page(8)]);
  assert.equal(worker.sent.length, 1);
  await say({ read: 2, text: null });
  assert.deepEqual(last(), { draw: page(7) });
  await drawn(page(7));
  assert.deepEqual(last(), { draw: page(8) });
});

test('a page in a new size is shown stretched, and drawn again only when the size stays', async () => {
  const { worker, pictures, drawn, say } = await start(1);
  await say({ read: 0, text: null });
  const told = [];
  pictures.onPicture((number) => told.push(pictures.take(number, 150, 100, 1).of));
  pictures.want([page(0)], []);
  await drawn(page(0));
  worker.sent.length = 0;
  for (const width of [120, 140, 150]) {
    pictures.want([page(0, width)], []);
    assert.equal(pictures.take(0, width, 100, 1).of, '0:100');
    await tick();
  }
  assert.deepEqual(worker.sent, []);
  assert.equal(pictures.isDone(), false);
  await new Promise((resolve) => { setTimeout(resolve, 200); });
  assert.deepEqual(worker.sent, [{ draw: page(0, 150) }]);
  const old = pictures.take(0, 150, 100, 1);
  await drawn(page(0, 150));
  assert.deepEqual(told, ['0:100', '0:150']);
  assert.equal(old.isClosed, true);
});

test('old pictures make room for new ones, but never those that are wanted', async () => {
  const { pictures, drawn, say } = await start(4);
  for (let i = 0; i < 4; i++) await say({ read: i, text: null });
  const large = (number) => ({ page: number, width: 4000, height: 2500, color: 1 }); // 40 MB
  for (const number of [0, 1, 2]) {
    pictures.want([large(number)], []);
    await drawn(large(number));
  }
  assert.equal(pictures.take(0, 4000, 2500, 1), null);
  assert.equal(pictures.take(1, 4000, 2500, 1).of, '1:4000');
  pictures.want([large(1), large(2), large(3)], []);
  await drawn(large(3));
  for (const number of [1, 2, 3]) assert.equal(pictures.take(number, 4000, 2500, 1).of, `${number}:4000`);
});

test('of large pages only those are drawn before they are seen that there is room for', async () => {
  const { worker, pictures, drawn, say } = await start(4);
  for (let i = 0; i < 4; i++) await say({ read: i, text: null });
  const large = (number) => ({ page: number, width: 4000, height: 2500, color: 1 });
  pictures.want([large(0)], [large(1), large(2), large(3)]);
  await drawn(large(0));
  await drawn(large(1));
  assert.deepEqual(worker.sent.filter((work) => work.draw).map((work) => work.draw.page), [0, 1]);
});

test('a page that cannot be drawn there is left to somebody else, and the others are not', async () => {
  const { pictures, say } = await start(2);
  await say({ read: 0, text: null });
  pictures.want([page(0), page(1)], []);
  await say({ drawn: page(0), picture: null });
  assert.equal(pictures.take(0, 100, 100, 1), undefined);
  assert.equal(pictures.take(1, 100, 100, 1), null);
});

test('when it breaks down, everybody hears of it, and somebody else draws', async () => {
  const { worker, pictures } = await start(2);
  const told = [];
  pictures.onPicture((number) => told.push(number));
  pictures.want([page(0)], []);
  let isKept = false; // from the page, which takes a fault that it hears of for its own
  worker.onerror({ preventDefault() { isKept = true; } });
  assert.equal(isKept, true);
  assert.deepEqual(told, [null]);
  assert.equal(pictures.take(0, 100, 100, 1), undefined);
  assert.equal(pictures.isDone(), true);
  assert.equal(pictures.readFirst([0]), false);
  assert.equal(await pictures.open(new Uint8Array(1), ''), null);
  assert.equal(worker.isGone, true);
});

test('text that somebody waits for comes first', async () => {
  const { worker, pictures, say } = await start(5);
  await say({ read: 0, text: new Uint8Array(4) });
  const told = [];
  pictures.onText((number, text) => told.push([number, text.length]));
  assert.equal(pictures.readFirst([4, 3]), true);
  await say({ read: 1, text: new Uint8Array(1) });
  await say({ read: 4, text: new Uint8Array(2) });
  assert.deepEqual(worker.sent.at(-1), { read: 3 });
  assert.deepEqual(told, [[1, 1], [4, 2]]);
});

test('no text is read before somebody listens, for it would be lost', async () => {
  const { worker, pictures, say } = await start(2, false);
  pictures.want([page(0)], []);
  await say({ drawn: page(0), picture: { close() {} } });
  assert.deepEqual(worker.sent.slice(1), [{ draw: page(0) }]);
  const told = [];
  pictures.onText((number) => told.push(number));
  await say({ read: 0, text: null });
  await say({ read: 1, text: null });
  assert.deepEqual(told, [0, 1]);
});

test('a file that opens only with its password is not touched before that', async () => {
  const worker = { sent: [], postMessage: (work) => worker.sent.push(work), terminate() {} }, pictures = createPictures({ worker, pickFont: async () => '' });
  pictures.onText(() => {});
  const first = pictures.open(new Uint8Array(3), ''), second = pictures.open(null, '1234');
  worker.onmessage({ data: { opened: null, isLocked: true } });
  assert.equal(await first, null);
  worker.onmessage({ data: { opened: [{ width: 8, height: 11, turn: 0 }], isLocked: false } });
  assert.equal((await second).length, 1);
  assert.deepEqual(worker.sent.slice(2), [{ read: 0 }]);
});

test('a font that is not in the file comes from the app', async () => {
  const { say, last } = await start(1);
  await say({ font: { key: 'Garamond|2', name: 'Garamond', style: 2 } });
  assert.deepEqual(last(), { font: { key: 'Garamond|2', id: 'Garamond-2' } });
});
