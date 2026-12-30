// The pen for the slide show: a layer over the slides that draws, rubs out and points. Its lines belong to the slide on which
// they were drawn, and nothing of the file changes until the person wants to keep them.
import { make } from '../ui.js';
import { turnsOf } from './ink-shapes.js';

export const PENS = { showPen: { width: 1.2, faint: 0, colour: 'FF0000' }, showMarker: { width: 7, faint: 50, colour: 'FFFF00' } }; // mm on the slide, percent
const REACH = 12, SPOT = 9; // px: how near the rubber has to come, and the light that points
const FINE = 0.15; // mm that a kept line may be beside the finger

const rgb = (hex) => hex.match(/../g).map((part) => parseInt(part, 16));
/** How far a point is from the line between two others. */
function off([x, y], [ax, ay], [bx, by]) {
  const across = bx - ax, down = by - ay, along = Math.max(0, Math.min(1, ((x - ax) * across + (y - ay) * down) / (across * across + down * down || 1)));
  return Math.hypot(x - ax - along * across, y - ay - along * down);
}
const distance = (point, { points }) => (points.length < 2 ? off(point, points[0], points[0]) : Math.min(...points.slice(1).map((next, i) => off(point, points[i], next))));

/**
 * @param {() => object|null} slideNow  where the slide is that is shown, see slideInShow() of the engine
 * @param {() => void} changed  a line has come or gone
 */
export function createShowPen(slideNow, changed) {
  const layer = make('canvas', { id: 'showInk' }), pen = layer.getContext('2d');
  const looks = structuredClone(PENS), lines = new Map(); // slide → its lines
  let tool = null, finger = null, line = null, spot = null, isWaiting = false;
  const linesOf = (id) => lines.get(id) ?? [];

  function draw() {
    const slide = slideNow();
    pen.setTransform(1, 0, 0, 1, 0, 0);
    pen.clearRect(0, 0, layer.width, layer.height);
    if (slide?.isTurning) { // they come when the slide has come
      if (!isWaiting) requestAnimationFrame(() => { isWaiting = false; draw(); });
      isWaiting = true;
      return;
    }
    if (!slide) return;
    const scale = slide.width / slide.size;
    pen.scale(devicePixelRatio, devicePixelRatio);
    for (const { points, colour, width, faint } of [...linesOf(slide.id), ...(line ? [line] : [])]) {
      Object.assign(pen, { strokeStyle: `#${colour}`, globalAlpha: 1 - faint / 100, lineWidth: width * scale, lineCap: 'round', lineJoin: 'round' });
      pen.beginPath();
      for (const [x, y] of [points[0], ...points]) pen.lineTo(slide.left + x * scale, slide.top + y * scale);
      pen.stroke();
    }
    if (!spot) return;
    Object.assign(pen, { globalAlpha: 1, fillStyle: '#ff1744', shadowColor: '#ff1744', shadowBlur: 12 });
    pen.beginPath();
    pen.arc(...spot, SPOT, 0, 2 * Math.PI);
    pen.fill();
    pen.shadowBlur = 0;
  }

  function place() {
    layer.width = layer.clientWidth * devicePixelRatio;
    layer.height = layer.clientHeight * devicePixelRatio;
    draw();
  }

  function touch({ clientX, clientY }) {
    const slide = slideNow();
    if (!slide) return;
    const { left, top } = layer.getBoundingClientRect(), scale = slide.width / slide.size, at = [clientX - left, clientY - top];
    const point = [(at[0] - slide.left) / scale, (at[1] - slide.top) / scale];
    if (tool === 'showLaser') spot = at;
    else if (tool === 'showRubber') {
      const rest = linesOf(slide.id).filter((one) => distance(point, one) > REACH / scale + one.width / 2);
      if (rest.length === linesOf(slide.id).length) return;
      lines.set(slide.id, rest);
      changed();
    } else (line ??= { ...looks[tool], points: [], slide: slide.id }).points.push(point);
    draw();
  }
  function end(isKept) {
    if (line && isKept) {
      lines.set(line.slide, [...linesOf(line.slide), line]);
      changed();
    }
    finger = line = spot = null;
    draw();
  }
  // Else the browser goes on moving after a quick line, though nothing here can move, and takes the next tap to stop that.
  layer.addEventListener('touchstart', (event) => event.preventDefault(), { passive: false });
  layer.onpointerdown = (event) => {
    if (finger !== null) return;
    finger = event.pointerId;
    layer.setPointerCapture(finger);
    touch(event);
  };
  layer.onpointermove = (event) => { if (event.pointerId === finger) touch(event); };
  layer.onpointerup = (event) => { if (event.pointerId === finger) end(true); };
  layer.onpointercancel = (event) => { if (event.pointerId === finger) end(false); };

  return {
    layer, draw, place,
    get tool() { return tool; },
    /** @param {string|null} next  null: the finger turns the slides again */
    choose(next) {
      tool = next;
      layer.classList.toggle('isOn', tool !== null);
    },
    /** Of the pen in the hand. */
    get colour() { return looks[tool]?.colour; },
    set colour(colour) { looks[tool].colour = colour; },
    hasLines: () => linesOf(slideNow()?.id).length > 0,
    wipe() {
      lines.delete(slideNow()?.id);
      changed();
      draw();
    },
    /** All that is drawn, for keepLines() of the engine. */
    all: () => [...lines.values()].flat().map(({ points, colour, ...rest }) => ({ ...rest, colour: rgb(colour), points: turnsOf(points, FINE) })),
  };
}
