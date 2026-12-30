// The menu "view" of a document: how it is shown, and its headings.
import { t } from '../../strings.js';

/** Tells the state what the engine shows. */
export function followView({ api, on, zoom }, state) {
  const look = () => state.set({ zoom: zoom(), pageNow: api.getCurrentPage() + 1, pages: api.getCountPages() });
  for (const event of ['asc_onZoomChange', 'asc_onCurrentPage', 'asc_onCountPages']) on(event, look);
}

/**
 * @param {{isDark: boolean, turn: (isDark: boolean) => void}} paper
 * @param {(isPage: boolean) => void} showPage  the printed page, or the lines as wide as the phone
 * @param {(isReading: boolean) => void} read
 */
export function viewGroups(engine, { paper, showPage, read }) {
  const { api } = engine;
  const looks = { needs: 'nothing' }; // none of this is a change of the file

  // ---- headings ----

  let all = []; // as they are now, while their page is shown
  const here = () => all.findIndex(({ isHere }) => isHere);
  const none = { isOff: () => here() < 0, hint: 'hint.headingHere' };
  const move = (id, icon, isUp) => ({
    id, icon, hint: 'hint.headingMove', isOff: () => !all[here()]?.[isUp ? 'canGoUp' : 'canGoDown'], run: () => engine.moveHeading(here(), isUp),
  });
  const shift = (id, icon, by, last) => ({
    id, icon, hint: 'hint.headingLevel', isOff: () => here() < 0 || all[here()].level === last, run: () => engine.shiftHeading(here(), by),
  });
  const headings = {
    id: 'headings',
    ...looks,
    travels: true,
    value: () => String(engine.headings().length),
    follows() {
      all = engine.headings();
      return JSON.stringify(all.map(({ text, level }) => [text, level]));
    },
    page: () => (all.length ? [
      { stays: true, row: [
        move('headingUp', 'arrow-up', true), move('headingDown', 'arrow-down', false),
        shift('headingHigher', 'indent-decrease', -1, 1), shift('headingLower', 'indent-increase', 1, 9),
        { id: 'headingNew', icon: 'plus', ...none, closes: true, writes: true, run: () => engine.addHeading(here()) },
        { id: 'headingChoose', icon: 'select-all', ...none, ...looks, run: () => engine.chooseHeading(here()) },
        { id: 'headingRemove', icon: 'trash', ...none, run: () => engine.removeHeading(here()) },
      ] },
      ...all.map(({ text, level }, i) => ({
        choice: true, id: `heading-${i}`, name: text || t('heading.empty'), level, ...looks, isOn: () => here() === i, run: () => engine.goToHeading(i),
      })),
    ] : [{ note: t('heading.none') }]),
  };

  // ---- the page on the screen ----

  const isMany = () => api.GetMultipageViewMode();
  const onPage = (now) => now.page;
  const show = (what) => () => engine.showAll(what);
  const goPage = (number) => {
    showPage(true);
    api.goToPage(number - 1);
  };

  return [
    {
      id: 'views',
      parts: [
        { choice: true, id: 'viewPhone', name: t('tool.viewPhone'), ...looks, isOn: (now) => !now.page, run: () => showPage(false) },
        { choice: true, id: 'viewPage', name: t('tool.viewPage'), ...looks, isOn: onPage, run: () => showPage(true) },
        { id: 'reading', icon: 'eye', needs: 'look', closes: true, writes: false, isOff: (now) => now.lock === 'reading', hint: 'hint.reading', run: () => read(true) },
      ],
    },
    { id: 'moving', parts: [headings, { id: 'goPage', ...looks, step: 1, min: 1, max: 9999, digits: 0, unit: (now) => (now.page ? `/ ${now.pages}` : ''), value: (now) => (now.page ? now.pageNow : 1), set: goPage }] },
    {
      id: 'zooming',
      parts: [
        { id: 'zoom', ...looks, unit: '%', step: 10, min: 10, max: 500, digits: 0, value: (now) => now.zoom, set: (percent) => engine.setZoom(percent) },
        { id: 'zoom100', icon: 'zoom-reset', ...looks, run: () => engine.setZoom(100) },
        { id: 'zoomWidth', icon: 'arrow-autofit-width', ...looks, run: show('width') },
        { id: 'zoomPage', icon: 'file', ...looks, run: show('page') },
        { id: 'manyPages', ...looks, isOn: (now) => now.page && isMany(), run: () => engine.showAll(isMany() ? 'width' : 'pages') },
      ],
    },
    {
      id: 'showing',
      parts: [
        { id: 'darkPage', ...looks, isOn: () => paper.isDark, run: () => paper.turn(!paper.isDark) },
        { id: 'marks', ...looks, isOn: () => api.get_ShowParaMarks(), run: () => api.put_ShowParaMarks(!api.get_ShowParaMarks()) },
        { id: 'gridlines', ...looks, isOn: () => api.get_ShowTableEmptyLine(), run: () => api.put_ShowTableEmptyLine(!api.get_ShowTableEmptyLine()) },
        { id: 'ruler', ...looks, isOn: () => api.asc_GetViewRulers(), run() { showPage(true); api.asc_SetViewRulers(!api.asc_GetViewRulers()); } },
      ],
    },
  ];
}
