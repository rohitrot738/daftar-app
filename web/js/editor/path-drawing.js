// A finger draws a way over the slide: a layer over the file that takes one stroke, and then is gone.
import { t } from '../strings.js';
import { icon, make, toast } from '../ui.js';
import { turnsOf } from './ink-shapes.js';

let leave = null; // ends the one that is there

/** For the back key. @returns {boolean} whether a way was being drawn */
export function stopPath() {
  const wasThere = leave !== null;
  leave?.();
  return wasThere;
}

const FINE = 0.008, SHORT = 0.02; // in parts of the slide: how near the line stays to the finger, and what was only a touch

/** @param {(x: number, y: number) => number[]} onSlideAt  see the engine @returns {Promise<number[][]|null>} points in parts of the slide, from where it began. null: the person wants none */
export const drawPath = (holder, onSlideAt) => new Promise((resolve) => {
  const canvas = make('canvas'), cancel = make('button', { id: 'pathCancel', type: 'button', className: 'icon-button', ariaLabel: t('path.cancel') }, icon('x'));
  const layer = make('div', { id: 'pathDrawing' }, canvas, cancel), points = [];
  let finger = null, pen;

  function end(result) {
    leave = null;
    layer.remove();
    resolve(result);
  }
  const at = ({ clientX, clientY }) => {
    const { left, top } = layer.getBoundingClientRect();
    pen.lineTo(clientX - left, clientY - top);
    pen.stroke();
    points.push(onSlideAt(clientX, clientY));
  };
  canvas.onpointerdown = (event) => {
    if (finger !== null) return;
    finger = event.pointerId;
    canvas.setPointerCapture(finger);
    pen.beginPath();
    at(event);
  };
  canvas.onpointermove = (event) => { if (event.pointerId === finger) at(event); };
  canvas.onpointercancel = () => { finger = null; points.length = 0; pen.clearRect(0, 0, canvas.width, canvas.height); };
  canvas.onpointerup = (event) => {
    if (event.pointerId !== finger) return;
    finger = null;
    const [[x, y]] = points, way = turnsOf(points, FINE).map(([across, down]) => [across - x, down - y]).slice(1);
    points.length = 0;
    if (way.some(([across, down]) => Math.hypot(across, down) > SHORT)) return end(way);
    pen.clearRect(0, 0, canvas.width, canvas.height);
    toast(t('path.help'));
  };
  canvas.addEventListener('touchstart', (event) => event.preventDefault(), { passive: false }); // else a finger that goes up in full swing throws the page, and the next tap only stops that
  cancel.onclick = () => end(null);
  for (const type of ['pointerdown', 'pointermove', 'pointerup', 'touchstart', 'touchmove', 'touchend', 'mousedown', 'mouseup']) layer.addEventListener(type, (event) => event.stopPropagation()); // the file below hears nothing of it
  leave = () => end(null);

  holder.append(layer);
  const scale = devicePixelRatio;
  Object.assign(canvas, { width: layer.clientWidth * scale, height: layer.clientHeight * scale });
  pen = canvas.getContext('2d');
  pen.scale(scale, scale);
  Object.assign(pen, { lineWidth: 4, lineCap: 'round', lineJoin: 'round', strokeStyle: getComputedStyle(layer).color });
  toast(t('path.help'));
});
