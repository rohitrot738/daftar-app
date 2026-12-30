// A finger that rests on a tile of a list lifts it, and carries it to another place. A tap is something else, and so is moving the list.
const REST = 400, TREMBLE = 10; // ms and px: from when on a finger lifts a tile
const EDGE = 60, SPEED = 12; // px from the edge where the list goes on by itself, and px for each picture on the screen

/**
 * @param {HTMLElement} list  it scrolls
 * @param {object} options
 * @param {string} options.tiles  a selector for them
 * @param {(tile: HTMLElement) => number} options.placeOf  where it is, from 0
 * @param {(place: number, before: number) => void} options.move  it was let go in front of the one that is there now
 * @param {() => void} options.draw  the list has to be drawn again: something was carried, wherever it went
 * @param {(place: number) => void} options.tap
 * @param {(tile: HTMLElement|null) => void} [options.onLift]  null: it was let go
 * @returns {{end: () => void}} end: when the list goes
 */
export function createCarry(list, { tiles, placeOf, move, draw, tap, onLift = () => {} }) {
  let down = null; // {tile, x, y, timer} the finger on a tile
  let isCarried = false; // the last finger has carried a tile: its end is no tap
  let lifted = null; // {tile, home, scrolled, x, y, before, frame} the tile that it carries. before: the place where it goes, or null

  function mark(target, isBehind) {
    list.querySelectorAll('.before, .behind').forEach((one) => one.classList.remove('before', 'behind'));
    target?.classList.add(isBehind ? 'behind' : 'before');
  }
  function lift() {
    const { tile, x, y } = down;
    lifted = { tile, home: tile.getBoundingClientRect(), scrolled: list.scrollTop, x, y, startX: x, startY: y, before: null };
    tile.classList.add('lifted');
    onLift(tile);
    isCarried = true;
    lifted.frame = requestAnimationFrame(follow);
  }
  /** Also while the finger rests: near the edge the list goes on below it. */
  function follow() {
    if (!lifted) return;
    const { top, bottom } = list.getBoundingClientRect(), { tile, x, y } = lifted;
    if (y < top + EDGE) list.scrollTop -= SPEED;
    if (y > bottom - EDGE) list.scrollTop += SPEED;
    tile.style.transform = `translate(${x - lifted.startX}px, ${y + list.scrollTop - lifted.scrolled - lifted.startY}px) scale(1.05)`;
    aim();
    lifted.frame = requestAnimationFrame(follow);
  }
  /** The place that is nearest to the finger now: it may be let go between two tiles, or after the last one. At its own place the tile stays. */
  function aim() {
    const { tile, home, scrolled, x, y } = lifted;
    const farFrom = ({ left, right, top, bottom }, y) => Math.hypot(Math.max(left - x, 0, x - right), Math.max(top - y, 0, y - bottom));
    let target = null, least = farFrom(home, y + list.scrollTop - scrolled);
    for (const one of list.querySelectorAll(tiles)) {
      const far = one === tile ? Infinity : farFrom(one.getBoundingClientRect(), y);
      if (far < least) [target, least] = [one, far];
    }
    const { left, width } = (target ?? tile).getBoundingClientRect(), isBehind = x > left + width / 2;
    lifted.before = target && placeOf(target) + (isBehind ? 1 : 0);
    mark(target, isBehind);
  }
  function drop(isWanted) {
    clearTimeout(down?.timer);
    if (lifted && isWanted) aim(); // a slow phone has not painted since the finger came here
    const was = lifted;
    down = lifted = null;
    if (!was) return;
    cancelAnimationFrame(was.frame);
    mark(null);
    was.tile.classList.remove('lifted');
    was.tile.style.transform = '';
    onLift(null);
    setTimeout(() => {
      if (isWanted && was.before !== null) move(placeOf(was.tile), was.before);
      draw();
    });
  }

  list.addEventListener('touchstart', ({ touches, target }) => {
    drop(false);
    isCarried = false;
    const tile = target.closest(tiles), [{ clientX: x, clientY: y }] = touches;
    if (tile && touches.length === 1) down = { tile, x, y, timer: setTimeout(lift, REST) };
  }, { passive: true });
  list.addEventListener('touchmove', (event) => {
    const [{ clientX: x, clientY: y }] = event.touches;
    if (lifted) {
      event.preventDefault(); // else the list would move
      Object.assign(lifted, { x, y });
    } else if (down && Math.hypot(x - down.x, y - down.y) > TREMBLE) {
      clearTimeout(down.timer);
      down = null;
    }
  }, { passive: false });
  list.addEventListener('touchend', () => drop(true));
  list.addEventListener('touchcancel', () => drop(false));
  list.addEventListener('contextmenu', (event) => event.preventDefault());
  list.addEventListener('click', ({ target }) => {
    const tile = target.closest(tiles);
    if (tile && !isCarried) tap(placeOf(tile));
  });
  return { end: () => drop(false) };
}
