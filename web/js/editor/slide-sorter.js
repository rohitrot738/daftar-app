// All slides small, on the whole screen: to find one, and to move them with the finger. A finger that rests on a slide lifts it.
import { t } from '../strings.js';
import { icon, make, openSheet } from '../ui.js';
import { createCarry } from './carry.js';
import { nameOfSlide } from './menus/slide-slides.js';
import { sectionsOfSlides } from './menus/slide-sections.js';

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

  const carry = createCarry(list, {
    tiles: '.slide', placeOf: (slide) => Number(slide.dataset.slide), move: (slide, before) => engine.moveSlides([slide], before), draw,
    tap(slide) {
      engine.chooseSlides([slide]);
      close();
    },
  });
  dialog.addEventListener('close', () => { carry.end(); seen.disconnect(); });

  draw();
  list.querySelector('[aria-current]')?.scrollIntoView({ block: 'center' });
}
