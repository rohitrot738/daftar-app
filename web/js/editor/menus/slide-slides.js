// The group "slides" of the menu "home" of a presentation: which are chosen, their layout, their order.
import { t } from '../../strings.js';
import { passOn } from '../lock.js';
import { sectionsPart } from './slide-sections.js';

/** For parts that are of no use without a slide. */
export const WITH_SLIDE = { isOff: (now) => !now.slides, hint: 'noSlide', isEmpty: true };

const LAYOUTS = { // as every new file calls them
  'Title Slide': 'title', 'Title and Content': 'content', 'Section Header': 'section', 'Two Content': 'two', Comparison: 'comparison', 'Title Only': 'titleOnly', Blank: 'blank',
  'Content with Caption': 'caption', 'Picture with Caption': 'picture', 'Title and Vertical Text': 'vertical', 'Vertical Title and Text': 'verticalTitle',
};
export const nameOfLayout = (name) => (LAYOUTS[name] ? t(`layout.${LAYOUTS[name]}`) : name);

/** Keeps up to date in `state` what the chosen slides have in common, as engine.chosenSlides() gives it. */
export function followSlides(engine, state) {
  const look = () => state.set({ chosen: engine.chosenSlides() });
  engine.on('asc_onFocusObject', look);
  engine.on('asc_onCountPages', look);
}

/** The pictures of all layouts. With several designs each has a row and its name above it. */
function layoutRows(engine, isOn, use) {
  const all = engine.layouts().map((layout, place) => ({ ...layout, place }));
  const row = (layouts) => ({
    wraps: true,
    row: layouts.map(({ name, place }) => ({
      id: `layout-${place + 1}`, name: nameOfLayout(name), caption: true, image: () => engine.layoutPicture(place), ...(isOn && { isOn: (now) => isOn(now, place) }), returns: true, run: () => use(place),
    })),
  });
  const masters = [...new Set(all.map(({ master }) => master))].map((master) => all.filter((layout) => layout.master === master));
  return masters.length > 1 ? masters.flatMap((layouts) => [{ heading: layouts[0].design }, row(layouts)]) : masters.map(row);
}

/** @param {{title: string}} slide  @param {number} i  its place */
export const nameOfSlide = ({ title }, i) => (title ? t('slide.name', { number: i + 1, title }) : t('slide.noTitle', { number: i + 1 }));
export const newSlidePart = (engine) => ({ id: 'newSlide', page: () => layoutRows(engine, null, (place) => engine.api.AddSlide(place)) });

export function slidesGroup(engine) {
  const { api } = engine;
  /** One slide more or less is chosen, but never none. */
  function toggle(places, place) {
    const others = places.filter((one) => one !== place);
    engine.chooseSlides(others.length === places.length ? [...places, place].sort((a, b) => a - b) : others.length ? others : places);
  }
  const choice = (slide, i) => ({
    choice: true, id: `slide-${i + 1}`, name: nameOfSlide(slide, i), ...(slide.isHidden && { under: t('slide.hidden') }),
    isOn: ({ chosen }) => chosen.places.includes(i), run: ({ chosen }) => toggle(chosen.places, i),
  });
  const move = (id, icon, isThere, run) => ({ id, ...icon, isOff: isThere, hint: 'hint.noFurther', run });
  const isFirst = ({ chosen }) => chosen.areFirst, isLast = ({ chosen }) => chosen.areLast;
  return {
    id: 'slides',
    parts: [
      newSlidePart(engine),
      ...passOn({ within: [WITH_SLIDE] }, [
        {
          id: 'slidesList', value: ({ chosen }) => String(chosen?.places.length ?? 0), follows: () => JSON.stringify(engine.slides().map(({ title, isHidden }) => [title, isHidden])),
          page: () => [
            { id: 'slidesAll', icon: 'select-all', run: () => engine.chooseSlides(engine.slides().map((_, i) => i)) },
            ...engine.slides().map(choice),
          ],
        },
        {
          id: 'layout',
          value: ({ chosen, slides }) => (!slides ? '' : chosen.layout < 0 ? t('part.mixed') : nameOfLayout(engine.layouts()[chosen.layout].name)),
          page: () => layoutRows(engine, ({ chosen }, place) => chosen.layout === place, (place) => api.ChangeLayout(place)),
        },
        { id: 'resetSlide', icon: 'restore', run: () => api.ResetSlide() },
        { id: 'copySlides', icon: 'copy-plus', run: () => api.DublicateSlide() },
        { id: 'deleteSlides', icon: 'trash', run: () => api.DeleteSlide() },
        { id: 'hideSlides', isOn: ({ chosen }) => chosen?.areHidden, run: ({ chosen }) => api.asc_HideSlides(!chosen.areHidden) },
        {
          id: 'slidesMove',
          row: [
            move('slidesFirst', { icon: 'arrow-bar-to-left' }, isFirst, () => api.asc_moveSelectedSlidesToStart()), move('slidesEarlier', { icon: 'arrow-left' }, isFirst, () => api.asc_moveSlidesPrevPos()),
            move('slidesLater', { icon: 'arrow-right' }, isLast, () => api.asc_moveSlidesNextPos()), move('slidesLast', { icon: 'arrow-bar-to-right' }, isLast, () => api.asc_moveSelectedSlidesToEnd()),
          ],
        },
        sectionsPart(engine),
      ]),
    ],
  };
}
