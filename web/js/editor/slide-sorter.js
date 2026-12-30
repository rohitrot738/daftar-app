// All slides small, on the whole screen: to find one, and to move them with the finger. A finger that rests on a slide lifts it.
import { t } from '../strings.js';
import { icon, make, openSheet } from '../ui.js';
import { nameOfSlide } from './menus/slide-slides.js';
import { sectionsOfSlides } from './menus/slide-sections.js';

const REST = 400, TREMBLE = 10; // ms and px: from when on a finger lifts a slide
const EDGE = 60, SPEED = 12; // px from the edge where the list goes on by itself, and px for each picture on the screen
const WIDTH = 320; // of a picture, in dots

export function openSorter(engine) {
  const folded = new Set(), list = make('div', { className: 'sorter' });
  const close = openSheet(t('tool.slidesSmall'), make('div', { className: 'sorter-head' },
    make('h2', { textContent: t('tool.slidesSmall') }), make('button', { className: 'tool', ariaLabel: t('part.close'), onclick: () => close() }, icon('x'))), list);
  const dialog = list.closest('dialog');
  dialog.classList.add('whole');
  const seen = new IntersectionObserver((entries) => entries.forEach(({ target, isIntersecting }) => {
    if (!isIntersecting || !target.isConnected) return;
    target.src = engine.slidePicture(Number(target.closest('button').dataset.slide), WIDTH);
    seen.unobserve(target);
  }), { root: list, rootMargin: '200px' });

  function tile(slide, i) {
    const picture = make('img', { alt: '', draggable: false });
    const button = make('button', { className: 'slide', ariaLabel: nameOfSlide(slide, i), ariaCurrent: slide.isChosen ? 'true' : null }, picture, make('span', { textContent: String(i + 1) }));
    button.dataset.slide = i;
    button.classList.toggle('hidden', slide.isHidden);
    seen.observe(picture);
    return button;
  }
  function draw() {
    const slides = engine.slides(), top = list.scrollTop;
    list.replaceChildren(...sectionsOfSlides(engine).flatMap(({ id, name, slides: its }, i) => {
      const isFolded = folded.has(id);
      const head = id !== null && make('button', {
        className: 'section', ariaExpanded: String(!isFolded),
        onclick() { if (!folded.delete(id)) folded.add(id); draw(); },
      }, isFolded ? icon('chevron-right') : icon('chevron-down'), make('span', { textContent: name || t('section.noName') }), make('small', { textContent: String(its.length) }));
      if (head) head.dataset.section = i + 1;
      return [...(head ? [head] : []), ...(isFolded ? [] : its.map((place) => tile(slides[place], place)))];
    }));
    list.scrollTop = top;
  }

  // ---- the finger ----

  let down = null; // {slide, x, y, timer} the finger on a slide
  let isCarried = false; // the last finger has carried a slide: its end is no tap
  let lifted = null; // {slide, home, scrolled, x, y, before, frame} the slide that it carries. before: the place where it goes, or null

  function mark(target, isBehind) {
    list.querySelectorAll('.before, .behind').forEach((one) => one.classList.remove('before', 'behind'));
    target?.classList.add(isBehind ? 'behind' : 'before');
  }
  function lift() {
    const { slide, x, y } = down;
    lifted = { slide, home: slide.getBoundingClientRect(), scrolled: list.scrollTop, x, y, startX: x, startY: y, before: null };
    slide.classList.add('lifted');
    isCarried = true;
    lifted.frame = requestAnimationFrame(follow);
  }
  /** Also while the finger rests: near the edge the list goes on below it. */
  function follow() {
    if (!lifted) return;
    const { top, bottom } = list.getBoundingClientRect(), { slide, x, y } = lifted;
    if (y < top + EDGE) list.scrollTop -= SPEED;
    if (y > bottom - EDGE) list.scrollTop += SPEED;
    slide.style.transform = `translate(${x - lifted.startX}px, ${y + list.scrollTop - lifted.scrolled - lifted.startY}px) scale(1.05)`;
    aim();
    lifted.frame = requestAnimationFrame(follow);
  }
  /** The place that is nearest to the finger now: it may be let go between two slides, or after the last one. At its own place the slide stays. */
  function aim() {
    const { slide, home, scrolled, x, y } = lifted;
    const farFrom = ({ left, right, top, bottom }, y) => Math.hypot(Math.max(left - x, 0, x - right), Math.max(top - y, 0, y - bottom));
    let target = null, least = farFrom(home, y + list.scrollTop - scrolled);
    for (const one of list.querySelectorAll('.slide')) {
      const far = one === slide ? Infinity : farFrom(one.getBoundingClientRect(), y);
      if (far < least) [target, least] = [one, far];
    }
    const { left, width } = (target ?? slide).getBoundingClientRect(), isBehind = x > left + width / 2;
    lifted.before = target && Number(target.dataset.slide) + (isBehind ? 1 : 0);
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
    was.slide.classList.remove('lifted');
    was.slide.style.transform = '';
    setTimeout(() => {
      if (isWanted && was.before !== null) engine.moveSlides([Number(was.slide.dataset.slide)], was.before);
      draw();
    });
  }
  list.addEventListener('touchstart', ({ touches, target }) => {
    drop(false);
    isCarried = false;
    const slide = target.closest('.slide'), [{ clientX: x, clientY: y }] = touches;
    if (slide && touches.length === 1) down = { slide, x, y, timer: setTimeout(lift, REST) };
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
    const slide = target.closest('.slide');
    if (!slide || isCarried) return;
    engine.chooseSlides([Number(slide.dataset.slide)]);
    close();
  });
  dialog.addEventListener('close', () => { drop(false); seen.disconnect(); });

  draw();
  list.querySelector('[aria-current]')?.scrollIntoView({ block: 'center' });
}
