// The menus "view" and "master" of a presentation: what is seen of it, and lines that help to put things into their places.
import { t } from '../../strings.js';
import { nameOfLayout, nameOfSlide, WITH_SLIDE } from './slide-slides.js';

/** For parts that are about the slides, while the masters are open. */
const ON_SLIDES = { isOff: (now) => Boolean(now.isMaster), hint: 'hint.mastersOpen' };
/** A group, a part or a button that can be used only then. */
export const onSlides = (thing) => ({ ...thing, within: [ON_SLIDES, ...(thing.within ?? [])] });

/** Tells the state what the engine shows. */
export function followSlideView(engine, state) {
  const look = () => state.set({ zoom: engine.zoom(), isMaster: engine.isMaster() });
  engine.on('asc_onZoomChange', look);
  engine.on('asc_onChangeViewMode', look);
}

const CM = 10, EMU = 360000; // mm, and what the file counts in, in one cm
const inCm = (mm) => `${(mm / CM).toLocaleString('en-IN', { maximumFractionDigits: 1 })} ${t('unit.cm')}`;

function guidesPart(engine, size) {
  const { api } = engine, all = () => engine.guides();
  const add = (isUpright) => () => {
    if (isUpright) api.asc_addVerticalGuide();
    else api.asc_addHorizontalGuide();
    api.asc_setShowGuides(true);
  };
  const page = (id, isUpright) => () => {
    const its = () => all().find((one) => one.id === id);
    return [
      {
        id: 'guidePlace', step: 0.5, min: 0, max: (isUpright ? size().width : size().height) / EMU, unit: t('unit.cm'), value: () => (its()?.place ?? 0) / CM,
        set(cm) { if (its()) engine.moveGuide(id, cm * CM); },
      },
      { id: 'guideRemove', icon: 'trash', returns: true, isOff: () => !its(), run: () => api.asc_deleteGuide(id) },
    ];
  };
  return {
    id: 'guides', value: () => (api.asc_getShowGuides() ? String(all().length) : ''), follows: () => all().map(({ id }) => id).join(),
    page: () => [
      { id: 'guidesShown', isOn: () => api.asc_getShowGuides(), run: () => api.asc_setShowGuides(!api.asc_getShowGuides()) },
      ...all().map(({ id, isUpright }, i) => ({
        id: `guide-${i + 1}`, name: isUpright ? t('guide.upright') : t('guide.across'), value: () => { const one = all()[i]; return one ? inCm(one.place) : ''; }, page: page(id, isUpright),
      })),
      { id: 'guideUpright', icon: 'plus', run: add(true) },
      { id: 'guideAcross', icon: 'plus', run: add(false) },
      { id: 'guidesRemove', icon: 'trash', isOff: () => !all().length, hint: 'hint.noGuides', run: () => api.asc_clearGuides() },
    ],
  };
}

/**
 * @param {{isShown: boolean, show: (isShown: boolean) => void}} notes  those of the open slide, below it
 * @param {() => void} openSorter  shows all slides small
 */
export function slideViewMenu(engine, { notes, openSorter }) {
  const { api } = engine;
  const flip = (part, isOn, set) => ({ ...part, isOn, run: () => set(!isOn()) });
  return {
    id: 'view',
    groups: [
      {
        id: 'views',
        parts: [
          { choice: true, id: 'viewSlides', name: t('tool.viewSlides'), isOn: (now) => !now.isMaster, run: () => engine.showMaster(false) },
          { choice: true, id: 'viewMaster', name: t('tool.viewMaster'), isOn: (now) => Boolean(now.isMaster), run: () => engine.showMaster(true) },
          onSlides({ id: 'slidesSmall', icon: 'layout-grid', closes: true, writes: false, within: [WITH_SLIDE], run: openSorter }),
          onSlides({
            id: 'slideOutline', travels: true, within: [WITH_SLIDE], follows: () => JSON.stringify([engine.slides().map(({ title }) => title), engine.outline()]),
            page() {
              const texts = engine.outline();
              return engine.slides().map((slide, i) => ({
                choice: true, id: `outline-${i + 1}`, name: nameOfSlide(slide, i), under: texts[i], isOn: () => Boolean(engine.slides()[i]?.isChosen), run: () => engine.chooseSlides([i]),
              }));
            },
          }),
          onSlides({ id: 'notesPane', isOn: () => notes.isShown, run: () => notes.show(!notes.isShown) }),
        ],
      },
      {
        id: 'zooming',
        parts: [
          { id: 'zoom', unit: '%', step: 10, min: 10, max: 500, digits: 0, value: (now) => now.zoom ?? engine.zoom(), set: (percent) => engine.setZoom(percent) },
          { id: 'zoom100', icon: 'zoom-reset', run: () => engine.setZoom(100) },
          { id: 'zoomSlide', icon: 'presentation', run: () => engine.showAll('page') },
          { id: 'zoomSlideWidth', icon: 'arrow-autofit-width', run: () => engine.showAll('width') },
        ],
      },
      {
        id: 'showing',
        parts: [
          flip({ id: 'ruler' }, () => api.asc_GetViewRulers(), (is) => api.asc_SetViewRulers(is)),
          flip({ id: 'slideGrid' }, () => api.asc_getShowGridlines(), (is) => api.asc_setShowGridlines(is)),
          { id: 'gridStep', step: 0.1, min: 0.1, max: 5, unit: t('unit.cm'), value: () => api.asc_getGridSpacing() / EMU, set: (cm) => api.asc_setGridSpacing(Math.round(cm * EMU)) },
          flip({ id: 'snapGrid' }, () => api.asc_getSnapToGrid(), (is) => api.asc_setSnapToGrid(is)),
          guidesPart(engine, () => engine.slideSize()),
          flip({ id: 'snapThings' }, () => api.asc_getShowSmartGuides(), (is) => api.asc_setShowSmartGuides(is)),
        ],
      },
    ],
  };
}

const PLACES = [
  { kind: 'any', icon: 'square-plus' }, { kind: 'text', icon: 'text-resize' }, { kind: 'picture', icon: 'photo' }, { kind: 'chart', icon: 'chart-bar' }, { kind: 'table', icon: 'table' },
  { kind: 'smartArt', icon: 'layers-linked' },
];

/** Only while the masters are open. Letters, pictures and shapes on them are changed with the usual menus. */
export function masterMenu(engine) {
  const { api } = engine;
  const open = () => engine.masters().find(({ isOpen }) => isOpen), nameOf = (one) => (one ? nameOfLayout(one.name) || t('master.noName') : '');
  const has = () => engine.layoutHas() ?? {}, onLayout = (part) => ({ ...part, within: [{ isOff: () => !engine.layoutHas(), hint: 'hint.onLayout' }] });
  return {
    id: 'master', isShown: (now) => Boolean(now.isMaster),
    groups: [
      {
        id: 'masters',
        parts: [
          {
            id: 'masterList', travels: true, value: () => nameOf(open()), follows: () => engine.masters().map(({ name }) => name).join('\n'),
            page: () => engine.masters().map((one, i) => ({
              choice: true, id: `master-${i + 1}`, name: nameOf(one), level: one.isLayout ? 2 : 1, isOn: () => Boolean(engine.masters()[i]?.isOpen), run: () => api.goToPage(i),
            })),
          },
          {
            id: 'masterName', field: 'text', late: true, max: 100, value: () => nameOf(open()),
            set(written) {
              const name = written.trim(), one = open();
              if (!name || !one || name === nameOf(one)) return;
              if (one.isLayout) api.asc_SetLayoutName(name);
              else api.asc_SetMasterName(name);
            },
          },
          { id: 'layoutNew', icon: 'square-plus', run: () => api.asc_AddSlideLayout() },
          { id: 'masterNew', icon: 'plus', run: () => api.asc_AddMasterSlide() },
          { id: 'masterCopy', icon: 'copy-plus', run: () => api.DublicateSlide() },
          { id: 'masterRemove', icon: 'trash', isOff: () => !open()?.mayGo, hint: 'hint.masterUsed', run: () => api.DeleteSlide() },
        ],
      },
      {
        id: 'layoutParts',
        parts: [
          { id: 'layoutTitle', isOn: () => has().hasTitle, run: () => api.asc_setLayoutTitle(!has().hasTitle) },
          { id: 'layoutFooter', isOn: () => has().hasFooter, run: () => api.asc_setLayoutFooter(!has().hasFooter) },
          {
            id: 'addPlace',
            page: () => [
              ...PLACES.map(({ kind, ...its }) => ({ ...its, id: `emptyBox-${kind}`, name: t(`emptyBox.${kind}`), returns: true, run: () => engine.addPlace(kind, false) })),
              { id: 'placeUpright', icon: 'text-resize', returns: true, run: () => engine.addPlace('text', true) },
            ],
          },
        ].map(onLayout),
      },
      { id: 'masterEnd', parts: [{ id: 'masterClose', icon: 'check', closes: true, writes: false, run: () => engine.showMaster(false) }] },
    ],
  };
}
