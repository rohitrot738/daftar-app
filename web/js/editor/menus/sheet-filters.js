// Filters in the menu "data": the buttons in the first row of a list, and what they do for the chosen column.
import { t } from '../../strings.js';
import { filterPage } from './sheet-filter.js';

export function filterParts(engine, cells) {
  const { api } = engine, page = filterPage(engine, cells), here = () => engine.filterHere();
  const isAllThere = () => !here()?.isApplied;
  return [
    {
      id: 'filterButtons', isOn: (now) => Boolean(now.filterButtons), isOff: (now) => now.filterButtons === null, hint: 'hint.noFilterButtons',
      run: cells(() => engine.toggleFilterButtons()),
    },
    { ...page, id: 'filterHere', isOff: () => !here(), hint: 'hint.noFilterHere', opens() { engine.takeFilterHere(); page.opens(); } },
    { id: 'filterAway', icon: 'filter-off', value: () => (isAllThere() ? '' : t('filter.some', { all: here().all, some: here().left })), isOff: isAllThere, hint: 'hint.filterNone', run: cells(() => api.asc_clearFilter()) },
    { id: 'filterAgain', icon: 'refresh', isOff: isAllThere, hint: 'hint.filterNone', run: cells(() => engine.filterAgain()) },
  ];
}
