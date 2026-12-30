// A page for putting rows in order, by up to three columns.
import { t } from '../../strings.js';
import { kindOf, newOrder, valueOf } from '../sorting.js';

const KEYS = [1, 2, 3], KINDS = ['text', 'number', 'date'];

/** Does the first row name the columns? Then it is no number or date where the others are. */
const hasHeader = ([first, ...others]) => others.length > 0 && first.some((text, column) => {
  const kind = kindOf(others.map((row) => row[column]));
  return kind !== 'text' && valueOf(text, kind) === null;
});

/**
 * @param {{texts: () => string[][], isHeader: () => boolean, hasNames: boolean, order: (places: number[]) => void, isOff: () => boolean, hint: string, isText: boolean}} rows
 *   isHeader: whether the file says that the first row is a heading. hasNames: it always is one.
 *   order: gets the old places in the new order. isText: they stand in the document, where changes may be recorded
 */
export function sortPage(id, { texts, isHeader, hasNames = false, order, isOff, hint, isText = false }) {
  let rows = [], keys = [], withoutFirst = false;
  const content = () => (withoutFirst ? rows.slice(1) : rows);
  const kindIn = (column) => kindOf(content().map((row) => row[column]));
  const nameOf = (column) => (column === null ? t('part.none') : (withoutFirst && rows[0][column]) || t('sort.column', { number: column + 1 }));
  return {
    id, isOff, hint,
    value: () => '',
    opens() {
      rows = texts();
      withoutFirst = hasNames || isHeader() || hasHeader(rows);
      keys = KEYS.map((number) => ({ column: number === 1 ? 0 : null, kind: number === 1 ? kindIn(0) : 'text', isDown: false }));
    },
    page: (now) => [
      ...(isText && now.tracking ? [{ note: t('sort.notTracked') }] : []),
      ...(rows.length > 1 && !hasNames ? [{ id: 'sortHeader', isOn: () => withoutFirst, run: () => { withoutFirst = !withoutFirst; for (const key of keys) if (key.column !== null) key.kind = kindIn(key.column); } }] : []),
      ...KEYS.flatMap((number, i) => {
        const key = keys[i], isUnused = () => key.column === null;
        const columns = rows[0].map((_, column) => column);
        return [
          {
            id: `sortBy-${number}`, name: t(`sort.by.${number}`), value: () => nameOf(key.column),
            list: () => (i ? [null, ...columns] : columns).map((column) => ({
              id: `sortBy-${number}-${column ?? 'none'}`, name: nameOf(column), isOn: () => key.column === column,
              run() { key.column = column; if (column !== null) key.kind = kindIn(column); },
            })),
          },
          { row: KINDS.map((kind) => ({ id: `sortKind-${number}-${kind}`, text: t(`sort.kind.${kind}`), name: t(`sort.kind.${kind}`), isOff: isUnused, isOn: () => !isUnused() && key.kind === kind, run: () => { key.kind = kind; } })) },
          { id: `sortDown-${number}`, name: t('sort.down'), isOff: isUnused, isOn: () => key.isDown, run: () => { key.isDown = !key.isDown; } },
        ];
      }),
      {
        id: 'sortMake', icon: 'check', returns: true,
        run: () => order([...(withoutFirst ? [0] : []), ...newOrder(content(), keys.filter(({ column }) => column !== null)).map((place) => place + (withoutFirst ? 1 : 0))]),
      },
    ],
  };
}
