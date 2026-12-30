// Signatures: a pad where a finger writes one, and those that the phone keeps for the next time. They are never sent anywhere, and get
// into a file only where somebody puts them.
import { t } from '../strings.js';
import { icon, make, neverThrows, openSheet } from '../ui.js';
import { SIGN_COLOURS } from './looks.js';
import { smooth } from './pen.js';

const MOST = 4; // kept ones
const LINE = 2.5, LEAST = 1; // px on the pad

/**
 * @typedef {object} Sign
 * @property {number[][]} strokes  each [x, y, x, y, …], from 0 to 1 across and down
 * @property {number} ratio  how much wider than high
 * @property {number} line  how thick, as a part of its width
 * @property {string} color  "RRGGBB"
 */

function paint(canvas, { strokes, ratio, line, color }) {
  const width = 300, height = Math.max(1, Math.round(width / ratio)), pen = canvas.getContext('2d'), edge = 6;
  Object.assign(canvas, { width: width + 2 * edge, height: height + 2 * edge });
  Object.assign(pen, { strokeStyle: `#${color}`, lineWidth: Math.max(2, line * width), lineCap: 'round', lineJoin: 'round' });
  for (const stroke of strokes) {
    pen.beginPath();
    for (let i = 0; i < stroke.length; i += 2) pen.lineTo(edge + stroke[i] * width, edge + stroke[i + 1] * height);
    if (stroke.length === 2) pen.lineTo(edge + stroke[0] * width, edge + stroke[1] * height);
    pen.stroke();
  }
}

/** @param {[number, number][][]} strokes  px on the pad @returns {Sign} */
export function signFrom(strokes, color) {
  const xs = strokes.flat().map(([x]) => x), ys = strokes.flat().map(([, y]) => y), left = Math.min(...xs), top = Math.min(...ys);
  const width = Math.max(LINE, Math.max(...xs) - left), height = Math.max(LINE, Math.max(...ys) - top), short = (part) => Math.round(part * 1e4) / 1e4;
  return { strokes: strokes.map((stroke) => smooth(stroke).flatMap(([x, y]) => [short((x - left) / width), short((y - top) / height)])), ratio: width / height, line: LINE / width, color };
}

export async function createSigns(settings) {
  let kept = await settings.get('pdfSigns') ?? [], color = SIGN_COLOURS[0].color;
  function keep(signs) {
    kept = signs;
    settings.set('pdfSigns', kept);
  }

  /** A new one. @param {(sign: Sign) => void} take */
  function draw(take) {
    const pad = make('canvas', { className: 'pad' }), pen = pad.getContext('2d'), strokes = [];
    let finger = null;
    const isKept = make('input', { type: 'checkbox', checked: true });
    const yes = make('button', { className: 'button', textContent: t('sign.use'), disabled: true, onclick() {
      const sign = signFrom(strokes, color);
      close();
      if (isKept.checked) keep([sign, ...kept].slice(0, MOST));
      take(sign);
    } });
    const again = make('button', { className: 'icon-button', ariaLabel: t('sign.again'), disabled: true, onclick() {
      strokes.length = 0;
      show();
    } }, icon('eraser'));
    const colours = SIGN_COLOURS.map(({ color: one, name }) => {
      const swatch = make('button', { className: 'icon-button swatch', ariaLabel: name(), onclick() {
        color = one;
        show();
      } });
      swatch.style.setProperty('--swatch', `#${one}`);
      return swatch;
    });

    function show() {
      const sharp = window.devicePixelRatio, { clientWidth: width, clientHeight: height } = pad;
      Object.assign(pad, { width: Math.round(width * sharp), height: Math.round(height * sharp) });
      pen.scale(sharp, sharp);
      Object.assign(pen, { strokeStyle: `#${color}`, lineWidth: LINE, lineCap: 'round', lineJoin: 'round' });
      for (const stroke of strokes) {
        pen.beginPath();
        for (const [x, y] of stroke) pen.lineTo(x, y);
        if (stroke.length === 1) pen.lineTo(...stroke[0]);
        pen.stroke();
      }
      yes.disabled = again.disabled = !strokes.length;
      SIGN_COLOURS.forEach((one, i) => { colours[i].ariaPressed = String(one.color === color); });
    }
    const placeOf = ({ clientX, clientY }) => {
      const { left, top } = pad.getBoundingClientRect();
      return [Math.max(0, Math.min(pad.clientWidth, clientX - left)), Math.max(0, Math.min(pad.clientHeight, clientY - top))];
    };
    pad.onpointerdown = (event) => {
      if (finger !== null) return; // the rest of the hand
      finger = event.pointerId;
      pad.setPointerCapture(finger);
      strokes.push([placeOf(event)]);
      show();
    };
    pad.onpointermove = (event) => {
      if (event.pointerId !== finger) return;
      const all = event.getCoalescedEvents?.() ?? [], stroke = strokes.at(-1);
      for (const one of all.length ? all : [event]) {
        const place = placeOf(one), last = stroke.at(-1);
        if (Math.hypot(place[0] - last[0], place[1] - last[1]) >= LEAST) stroke.push(place);
      }
      show();
    };
    pad.onpointerup = pad.onpointercancel = (event) => { if (event.pointerId === finger) finger = null; };
    neverThrows(pad);

    const close = openSheet(t('pdf.sign'), make('div', { className: 'signing' }, make('h2', { textContent: t('sign.here') }), pad,
      make('div', { className: 'ways' }, ...colours, again), make('label', { className: 'keep' }, isKept, make('span', { textContent: t('sign.keep') })), yes));
    show();
  }

  /** Asks which one. Who has none yet writes one. @param {(sign: Sign) => void} take */
  function choose(take) {
    if (!kept.length) return draw(take);
    const list = make('div', { className: 'signs' });
    const fill = () => list.replaceChildren(...kept.map((sign, i) => {
      const picture = make('canvas');
      paint(picture, sign);
      return make('div', {}, make('button', { ariaLabel: t('sign.number', { number: i + 1 }), onclick() {
        close();
        take(sign);
      } }, picture), make('button', { className: 'icon-button', ariaLabel: t('sign.forget', { number: i + 1 }), onclick() {
        keep(kept.filter((one) => one !== sign));
        if (kept.length) return fill();
        close();
        draw(take);
      } }, icon('trash')));
    }));
    fill();
    const close = openSheet(t('pdf.sign'), make('h2', { textContent: t('pdf.sign') }), list, make('button', { className: 'button', textContent: t('sign.new'), onclick() {
      close();
      draw(take);
    } }));
  }
  return { choose };
}
