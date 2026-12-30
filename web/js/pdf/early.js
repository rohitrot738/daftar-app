// What somebody sees of a PDF while the engine is still getting ready: its pages, just where the engine will show them. They
// can be scrolled already. The pictures are made for both.
import { make } from '../ui.js';

const BETWEEN = 8; // px, as in engine/addon/pdf-view.js
const PAPER = 0xffffff, STILL = 120, PATIENCE = 5000; // ms

/**
 * @param {HTMLElement} cover  what is seen until the file is open. The pages take its place
 * @param {HTMLElement} holder  where the engine will show them
 * @param {{width: number, height: number, turn: number}[]} pages  in inches
 * @param {number} first  the page to begin with
 * @returns {{end: () => Promise<number|null>}} end: how far it is scrolled, as soon as no finger moves it any more. Then the engine goes on. null: nobody has seen it
 */
export function showEarly({ cover, holder, pictures, pages, first }) {
  if (pages.some(({ turn }) => turn)) return { end: async () => null };
  const box = holder.getBoundingClientRect(), zoom = (box.width - 2 * BETWEEN) / Math.max(...pages.map(({ width }) => width));
  let top = BETWEEN;
  const places = pages.map(({ width, height }, page) => {
    const place = { page, width: Math.floor(width * zoom), height: Math.floor(height * zoom), top, canvas: null };
    top += place.height + BETWEEN;
    return place;
  });
  const view = make('div', { className: 'early', style: `top: ${box.top}px; height: ${box.height}px` }, make('div', { style: `height: ${top}px` }));
  const sharp = ({ page, width, height }) => ({ page, width: Math.round(width * devicePixelRatio), height: Math.round(height * devicePixelRatio), color: PAPER });
  let isSeen = false, moved = 0, isHeld = false;

  function show() {
    const isNear = (place, room) => place.top < view.scrollTop + box.height + room && place.top + place.height > view.scrollTop - room;
    const seen = places.filter((place) => isNear(place, 0)), around = places.filter((place) => !seen.includes(place) && isNear(place, box.height));
    for (const place of places.filter((one) => one.canvas && !seen.includes(one) && !around.includes(one))) {
      place.canvas.remove();
      place.canvas = null;
    }
    for (const place of [...seen, ...around]) fill(place);
    pictures.want(seen.map(sharp), around.map(sharp));
    if (!isSeen && seen.every(({ canvas }) => canvas)) {
      isSeen = true;
      cover.dataset.early = '';
    }
  }
  function fill(place) {
    if (place.canvas) return;
    const { page, width, height, color } = sharp(place), picture = pictures.take(page, width, height, color);
    if (!picture) return;
    place.canvas = make('canvas', { width, height, style: `top: ${place.top}px; left: calc(50% - ${place.width / 2}px); width: ${place.width}px; height: ${place.height}px` });
    place.canvas.getContext('2d').drawImage(picture, 0, 0, width, height);
    view.firstChild.append(place.canvas);
  }

  cover.append(view);
  view.scrollTop = places[Math.min(first, places.length - 1)].top - BETWEEN;
  view.onscroll = () => {
    moved = Date.now();
    show();
  };
  view.ontouchstart = () => { isHeld = true; };
  view.ontouchend = view.ontouchcancel = ({ touches }) => { isHeld = touches.length > 0; };
  const forget = pictures.onPicture(show);
  show();

  return {
    async end() {
      for (const end = Date.now() + PATIENCE; isSeen && (isHeld || Date.now() - moved < STILL) && Date.now() < end;) await new Promise((resolve) => { setTimeout(resolve, 20); });
      forget();
      return isSeen ? view.scrollTop : null;
    },
  };
}
