import assert from 'node:assert/strict';
import { test } from 'node:test';
import { isOff, passOn, whyOff } from '../../web/js/editor/lock.js';

const THING = { isOff: (now) => !now.thing, hint: 'noSlide', isEmpty: true };
const parts = () => passOn({ within: [THING] }, [
  { id: 'line', value: (now) => now.thing.name, page: (now) => [now.thing] },
  { id: 'switch', isOn: (now) => now.thing.isOn },
  { row: [{ id: 'button', isOn: (now) => now.thing.isOn }] },
  { follows: (now) => now.thing.name, piece: (now) => [{ note: () => now.thing.name }] },
]);

test('parts about a thing that is not there are off, and nothing is asked about it', () => {
  const now = {}, [line, toggle, { row: [button] }, piece] = parts();
  assert.deepEqual([line, toggle, button].map((part) => isOff(part, now)), [true, true, true]);
  assert.ok(whyOff(line, now));
  assert.deepEqual([line.value(now), line.page(now), toggle.isOn(now), button.isOn(now), piece.follows(now), piece.piece(now)], [undefined, [], false, false, undefined, []]);
});

test('parts about a thing that is there tell what they know', () => {
  const now = { thing: { name: 'one', isOn: true } }, [line, toggle, { row: [button] }, piece] = parts();
  assert.deepEqual([line, toggle, button].map((part) => isOff(part, now)), [false, false, false]);
  assert.deepEqual([line.value(now), line.page(now), toggle.isOn(now), button.isOn(now), piece.follows(now)], ['one', [now.thing], true, true, 'one']);
  assert.equal(piece.piece(now)[0].note(now), 'one');
});

test('parts that are only of no use go on telling', () => {
  const [part] = passOn({ within: [{ isOff: () => true, hint: 'noSlide' }] }, [{ id: 'line', value: () => 'kept' }]);
  assert.equal(part.value({}), 'kept');
});
