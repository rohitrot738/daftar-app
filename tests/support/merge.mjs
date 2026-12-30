// Shapes that become one shape, or several pieces: the same in all three editors. What comes of it is read from the saved file.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { back, inMenu, message, phone, use, valueOf } from './app.mjs';
import { isOff, undo } from './menu-word.mjs';

const RECT = [0, 0, 60, 40], ELLIPSE = [30, 20, 60, 40], SHARED = [30, 20, 30, 20], BOTH = [0, 0, 90, 60]; // [left, top, width, height] in mm

/**
 * @param {object} the
 * @param {(one: number[], other: number[]) => Promise<void>} the.two  makes a rectangle and then an ellipse at these places from some corner; the ellipse is chosen, and its menu is open
 * @param {() => Promise<void>} the.withWords  makes a box with the words 'Hello' and an ellipse over it, and opens the menu of the ellipse, which is chosen
 * @param {number} the.rect  its number in the list of drawings
 * @param {number} the.ellipse
 * @param {() => Promise<{x: number, y: number, width: number, height: number, xml: string}[]>} the.things  what lies in the saved file, in mm
 */
export function mergesShapes({ two, withWords, rect, ellipse, things }) {
  /** Both are chosen, in this order. */
  async function both(first = 'rect') {
    await two(RECT, ELLIPSE);
    await use('drawingsList', `drawing-${rect}`);
    if (first === 'rect') await use(`drawing-${ellipse}`, `drawing-${ellipse}`); // goes, and comes behind it
    await back();
  }
  /** Where they lie, seen from the corner of the two. */
  async function places(corner) {
    return (await things()).map(({ x, y, width, height }) => [x - corner.x, y - corner.y, width, height]);
  }
  const areAt = (found, wanted, about) => assert.ok(found.length === wanted.length && found.every((place, i) => place.every((value, j) => Math.abs(value - wanted[i][j]) < 0.5)), `${about}: ${JSON.stringify(found)}`);

  test('two shapes become one, or keep only what they share or do not share, or are cut out of each other', async () => {
    await both();
    const [corner] = (await things()).sort((a, b) => a.x - b.x);
    for (const [id, place, curves] of [['mergeUnite', BOTH, 1], ['mergeExclude', BOTH, 2], ['mergeIntersect', SHARED, 1], ['mergeSubtract', RECT, 1]]) {
      await use('mergeShapes', id);
      areAt(await places(corner), [place], id);
      const [{ xml }] = await things();
      assert.ok(xml.match(/<a:moveTo>/g).length >= curves, id);
      await undo();
      assert.equal((await things()).length, 2, id);
      assert.equal(await valueOf('drawingsList'), '2', id);
    }
  });

  test('two shapes are cut into pieces where they meet, and all the pieces are chosen', async () => {
    await both();
    await use('mergeShapes', 'mergeDivide');
    assert.equal((await things()).length, 3);
    assert.equal(await valueOf('drawingsList'), '3');
  });

  test('the shape that was chosen first is the one out of which the other is cut', async () => {
    await both('ellipse');
    const [corner] = (await things()).sort((a, b) => a.x - b.x);
    await use('mergeShapes', 'mergeSubtract');
    areAt(await places(corner), [ELLIPSE], 'the ellipse without the rectangle');
  });

  test('the words in the shape that was chosen first stay in it, in their colour', async () => {
    await withWords();
    const colourIn = ({ xml }) => xml.match(/<a:fontRef.*?<\/a:fontRef>/s)?.[0]; // a box for text in a document has none
    const colour = colourIn((await things()).find(({ xml }) => xml.includes('>Hello<')));
    await use('drawingsList', `drawing-${rect}`, `drawing-${ellipse}`, `drawing-${ellipse}`);
    await back();
    await use('mergeShapes', 'mergeUnite');
    const [one, ...more] = await things();
    assert.equal(more.length, 0);
    assert.match(one.xml, />Hello</);
    assert.equal(colourIn(one), colour);
    assert.match(one.xml, /<a:custGeom>/);
  });

  test('shapes that do not touch share nothing, and one alone cannot be merged', async () => {
    await two(RECT, [70, 20, 60, 40]);
    assert.equal(await isOff('mergeShapes'), true);
    await inMenu('mergeShapes').tap({ force: true });
    await message('दो या ज़्यादा आकृतियाँ');
    await use('drawingsList', `drawing-${rect}`);
    await back();
    await use('mergeShapes');
    assert.deepEqual(await phone.tooTight(), []);
    assert.deepEqual([await isOff('mergeUnite'), await isOff('mergeIntersect')], [false, true]);
    await inMenu('mergeIntersect').tap({ force: true });
    await message('एक-दूसरे पर नहीं');
    await use('mergeUnite');
    assert.equal((await things()).length, 1);
  });
}
