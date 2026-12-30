// The frame around a text or a drawing that a finger has touched. It is moved by it, and a knob at its corner makes a drawing larger.
import { make } from '../ui.js';

const TREMBLE = 6, LEAST = 8; // px: a finger that moves less only taps, and nothing gets smaller than that

/**
 * @param {() => void} hold  a finger has taken it
 * @param {(hasMoved: boolean) => void} drop
 */
export function createFrame(pdf, holder, { hold, drop }) {
  const picture = make('canvas'), knob = make('div', { className: 'knob' }), frame = make('div', { className: 'frame', hidden: true }, picture, knob);
  let mark = null, held = null; // mark: {id, kind}. held: {finger, isKnob, x, y, across, down, scale, box}
  holder.append(frame);

  function put({ left, top, width, height }) {
    Object.assign(frame.style, { left: `${left}px`, top: `${top}px`, width: `${width}px`, height: `${height}px` });
  }
  function boxOf() {
    const seen = mark && pdf.markSeen(mark.id);
    return seen && { left: seen.left, top: seen.top, width: seen.right - seen.left, height: seen.bottom - seen.top };
  }
  function show() {
    if (held) return;
    const box = boxOf();
    frame.hidden = !box;
    if (!box) mark = null;
    else put(box);
  }
  pdf.onPainted(show);

  frame.onpointerdown = (event) => {
    event.preventDefault();
    const box = boxOf();
    if (held || !box) return;
    frame.setPointerCapture(event.pointerId);
    held = { finger: event.pointerId, isKnob: event.target === knob, x: event.clientX, y: event.clientY, across: 0, down: 0, scale: 1, box, hasMoved: false };
    hold();
  };
  frame.onpointermove = (event) => {
    if (event.pointerId !== held?.finger) return;
    const { isKnob, box } = held, across = event.clientX - held.x, down = event.clientY - held.y;
    if (!held.hasMoved && Math.hypot(across, down) < TREMBLE) return;
    if (!held.hasMoved) {
      held.hasMoved = true;
      pdf.copyInto(picture, box); // what lies there moves along, until the page is painted anew
      frame.classList.add('held');
    }
    if (isKnob) {
      const { width, height } = box;
      held.scale = Math.max(LEAST / Math.max(width, height), ((width + across) * width + (height + down) * height) / (width * width + height * height));
      put({ ...box, width: width * held.scale, height: height * held.scale });
    } else {
      Object.assign(held, { across, down });
      put({ ...box, left: box.left + across, top: box.top + down });
    }
  };
  frame.onpointerup = frame.onpointercancel = (event) => {
    if (event.pointerId !== held?.finger) return;
    const { across, down, scale, hasMoved } = held;
    held = null;
    frame.classList.remove('held');
    if (event.type === 'pointerup' && hasMoved) pdf.moveMark(mark.id, across, down, scale);
    show();
    drop(event.type === 'pointercancel' || hasMoved);
  };

  return {
    /** @param {{id: string, kind: string}|null} chosen  only a text and a drawing can be moved */
    take(chosen) {
      mark = chosen && ['ink', 'text'].includes(chosen.kind) ? chosen : null;
      knob.hidden = mark?.kind !== 'ink';
      show();
    },
  };
}
