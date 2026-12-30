// The group "headers" of the menu "insert": header, footer and page numbers. They are seen in the page view only.
import { t } from '../../strings.js';
import { PAGES, numberFormat } from './number-formats.js';

const HEADER = 1, FOOTER = 2; // the engine's numbers
const ALIGN = { left: 1, center: 2, right: 0 };
const HERE = -1;

/** Keeps in `state` how the header or footer is in which the caret stands, or null. */
export function followHeaders({ on, Asc }, state) {
  on('asc_onFocusObject', (objects) => {
    const header = objects.find((object) => object.get_ObjectType() === Asc.c_oAscTypeSelectElement.Header)?.get_ObjectValue();
    state.set({
      header: header ? {
        isFirst: header.get_DifferentFirst(), isEven: header.get_DifferentEvenOdd(), isLinked: header.get_LinkToPrevious(),
        start: header.get_StartPageNumber(), format: header.get_NumFormat(), top: header.get_HeaderMargin(), bottom: header.get_FooterMargin(),
      } : null,
    });
  });
}

export function headersGroup(engine) {
  const { api, onPage } = engine;
  const isOutside = (now) => !now.header;
  const where = Object.entries({ top: HEADER, bottom: FOOTER }).flatMap(([side, place]) => Object.entries(ALIGN).map(([align, number]) => ({
    id: `pageNumber-${side}-${align}`, name: t(`pageNumber.${side}.${align}`), closes: true, run: () => onPage(() => api.put_PageNum(place, number)),
  })));
  const margin = (id, key, isHeader) => ({
    id, unit: t('unit.cm'), step: 0.25, min: 0, max: 20,
    value: (now) => (now.header ? now.header[key] / 10 : undefined), set: (cm) => api.put_HeadersAndFootersDistance(cm * 10, isHeader),
  });
  return {
    id: 'headers',
    parts: [
      { id: 'header', icon: 'layout-navbar', closes: true, writes: true, run: () => onPage(() => api.GoToHeader(api.GetCurrentVisiblePage())) },
      { id: 'footer', icon: 'layout-bottombar', closes: true, writes: true, run: () => onPage(() => api.GoToFooter(api.GetCurrentVisiblePage())) },
      {
        id: 'pageNumber', value: () => '',
        list: () => [
          ...where,
          { id: 'pageNumber-here', name: t('pageNumber.here'), closes: true, run: () => api.put_PageNum(HERE) },
          { id: 'pageNumber-count', name: t('pageNumber.count'), closes: true, run: () => api.asc_AddPageCount() },
        ],
      },
      {
        id: 'headerOptions', isOff: isOutside, hint: 'hint.header',
        page: () => [
          numberFormat(engine, { id: 'pageNumberFormat', of: PAGES, value: (now) => now.header?.format, set: (format) => api.asc_SetSectionPageNumFormat(format) }),
          { id: 'pageNumberFrom', step: 1, min: 0, max: 9999, digits: 0, start: 1, value: (now) => (now.header?.start >= 0 ? now.header.start : undefined), set: (from) => api.asc_SetSectionStartPage(from) },
          { id: 'pageNumberOn', icon: 'list-numbers', run: () => api.asc_SetSectionStartPage(-1) },
          { id: 'headerFirst', isOn: (now) => now.header?.isFirst, run: (now) => api.HeadersAndFooters_DifferentFirstPage(!now.header.isFirst) },
          { id: 'headerEven', isOn: (now) => now.header?.isEven, run: (now) => api.HeadersAndFooters_DifferentOddandEvenPage(!now.header.isEven) },
          { id: 'headerLinked', isOff: (now) => now.header?.isLinked !== true && now.header?.isLinked !== false, hint: 'hint.secondSection', isOn: (now) => now.header?.isLinked, run: (now) => api.HeadersAndFooters_LinkToPrevious(!now.header.isLinked) },
          margin('headerTop', 'top', true),
          margin('headerBottom', 'bottom', false),
        ],
      },
      { id: 'headerClose', icon: 'x', closes: true, isOff: isOutside, hint: 'hint.header', run: engine.leaveHeader },
    ],
  };
}
