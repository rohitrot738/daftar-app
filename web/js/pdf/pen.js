// Drawing on the pages with a finger, or with a pen for screens. One finger draws, and two move and zoom the pages as always. Once a
// pen has touched the glass, only it draws, and the hand that lies there leaves nothing.
// The engine and fingers.js hear nothing of what draws: it is caught in the window, on its way to them.
import { make } from '../ui.js';

const SURE = 24; // px: after so much of a stroke another finger is the rest of the hand, and does not mean to zoom
const LEAST = 1, STEP = 6; // px between two places of a stroke, and between two places where the eraser looks
const DRYING = 150; // ms until the engine shows the stroke itself

const far = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1]);

/** Rounds the corners off a line: each is cut between a quarter and three quarters of its sides. */
export function smooth(points) {
  if (points.length < 3) return points;
  const between = (a, b, part) => [a[0] + (b[0] - a[0]) * part, a[1] + (b[1] - a[1]) * part];
  return [points[0], ...points.slice(1).flatMap((point, i) => [between(points[i], point, 1 / 4), between(points[i], point, 3 / 4)]), points.at(-1)];
}

/**
 * @param {object} pdf  see engine.js
 * @param {() => {isEraser: boolean, color: string, width: number, opacity: number}} look  how it draws now. width in points
 * @param {() => string} writer
 */
export function createPen(pdf, holder, look, writer) {
  const paper = make('canvas', { id: 'ink' }), pen = paper.getContext('2d');
  const does = new Map(); // what each finger does that is down: 'draws', 'moves' the pages, or 'rests'
  const latest = new Map(); // where it was last: its event
  let stroke = null, wet = [], hasPen = false, isPassing = false, frame = 0, stopped = null; // stroke: {id, page, scale, points, length, look}. wet: strokes that the engine does not show yet

  // ---- what is seen meanwhile ----

  function fit() {
    const { clientWidth: width, clientHeight: height } = holder, sharp = window.devicePixelRatio;
    Object.assign(paper, { width: Math.round(width * sharp), height: Math.round(height * sharp) });
    pen.scale(sharp, sharp);
    paint();
  }
  function paint() {
    frame = 0;
    pen.clearRect(0, 0, paper.width, paper.height);
    const { left, top } = holder.getBoundingClientRect();
    for (const { points, scale, look: { color, width, opacity } } of stroke && !stroke.look.isEraser ? [...wet, stroke] : wet) {
      Object.assign(pen, { globalAlpha: opacity, strokeStyle: `#${color}`, lineWidth: width * scale, lineCap: 'round', lineJoin: 'round' });
      pen.beginPath();
      points.forEach(([x, y], i) => (i ? pen.lineTo(x - left, y - top) : pen.moveTo(x - left, y - top)));
      if (points.length === 1) pen.lineTo(points[0][0] - left, points[0][1] - top);
      pen.stroke();
    }
  }
  const show = () => { frame ||= requestAnimationFrame(paint); };

  // ---- a stroke ----

  function begin(event) {
    const { clientX: x, clientY: y, pointerId: id } = event, place = pdf.placeAt(x, y), now = look();
    does.set(id, 'draws');
    stroke = { id, page: place?.page, scale: place?.scale ?? 1, points: place ? [[x, y]] : [], length: 0, look: now };
    if (now.isEraser) rub([x, y], [x, y]);
    else show();
  }
  function goOn(event) {
    const all = event.getCoalescedEvents?.() ?? [];
    for (const { clientX, clientY } of all.length ? all : [event]) {
      const { points, look: { isEraser } } = stroke, last = points.at(-1), place = [clientX, clientY];
      if (!last || far(last, place) < LEAST) continue;
      stroke.length += far(last, place);
      if (isEraser) rub(last, place);
      points.push(place);
    }
    show();
  }
  /** The eraser takes whole strokes, everywhere between two places. */
  function rub(from, to) {
    const steps = Math.max(1, Math.ceil(far(from, to) / STEP));
    for (let i = 1; i <= steps; i++) {
      const id = pdf.markAt(from[0] + (to[0] - from[0]) * i / steps, from[1] + (to[1] - from[1]) * i / steps, true);
      if (id) pdf.removeMarks([id]);
    }
  }
  function finish() {
    const done = stroke, { page, points, look: { isEraser, color, width, opacity } } = done;
    stroke = null;
    if (isEraser || !points.length) return show();
    const places = smooth(points).map(([x, y]) => pdf.placeAt(x, y, page)).flatMap(({ x, y }) => [x, y].map((value) => Math.round(value * 100) / 100));
    wet.push(done);
    show();
    pdf.draw(page, [places], color, width, opacity, writer());
    setTimeout(() => {
      wet = wet.filter((one) => one !== done);
      show();
    }, DRYING);
  }
  function drop() {
    stroke = null;
    show();
  }

  // ---- fingers ----

  /** Tells the engine of a finger that it did not hear of, or that it is gone. */
  function pass(type, event) {
    isPassing = true;
    try {
      event.target.dispatchEvent(new PointerEvent(type, event));
    } finally {
      isPassing = false;
    }
  }

  function down(event) {
    const { pointerId: id, pointerType: kind } = event;
    if (event.isPrimary) for (const [other, { pointerType }] of latest) if (pointerType === kind) forget(other); // the phone may have kept to itself that these have gone
    latest.set(id, event);
    if (kind === 'pen') {
      hasPen = true;
      if (stroke) drop();
      for (const [other, what] of does) {
        if (what === 'moves') pass('pointercancel', latest.get(other));
        does.set(other, 'rests');
      }
      begin(event);
    } else if ((kind === 'touch' && hasPen) || (!stroke && [...does.values()].includes('moves'))) {
      does.set(id, stroke ? 'rests' : 'moves');
    } else if (!stroke) {
      begin(event);
    } else if (stroke.length > SURE || latest.get(stroke.id).pointerType !== kind) {
      does.set(id, 'rests');
    } else {
      const first = stroke.id;
      drop();
      does.set(first, 'moves');
      does.set(id, 'moves');
      pass('pointerdown', latest.get(first));
    }
    return does.get(id) === 'moves';
  }
  function move(event) {
    const what = does.get(event.pointerId);
    if (what) latest.set(event.pointerId, event);
    if (what === 'draws') goOn(event);
    return !what || what === 'moves';
  }
  function up(event) {
    const what = does.get(event.pointerId);
    if (what === 'draws') {
      if (event.type === 'pointerup') finish();
      else drop();
    }
    forget(event.pointerId);
    return !what || what === 'moves';
  }
  function forget(id) {
    if (stroke?.id === id) drop();
    does.delete(id);
    latest.delete(id);
  }

  const HANDLERS = { pointerdown: down, pointermove: move, pointerup: up, pointercancel: up };

  return {
    isOn: () => stopped !== null,
    start() {
      if (stopped) return;
      stopped = new AbortController();
      const { signal } = stopped, isHere = ({ target }) => holder.contains(target) && !target.closest('.popup, .handle');
      const watched = new ResizeObserver(fit);
      hasPen = false;
      holder.append(paper);
      watched.observe(holder);
      signal.addEventListener('abort', () => {
        watched.disconnect();
        paper.remove();
      });
      for (const [type, hear] of Object.entries(HANDLERS)) window.addEventListener(type, (event) => {
        if (isPassing || !(isHere(event) || does.has(event.pointerId))) return;
        if (!hear(event)) event.stopPropagation();
      }, { capture: true, signal });
      // What browsers make of a tap for pages that only know a mouse.
      for (const type of ['mousedown', 'mousemove', 'mouseup', 'click']) window.addEventListener(type, (event) => isHere(event) && event.stopPropagation(), { capture: true, signal });
    },
    stop() {
      stopped?.abort();
      stopped = stroke = null;
      wet = [];
      does.clear();
      latest.clear();
    },
  };
}
