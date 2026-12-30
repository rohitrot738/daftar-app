// The ways to paste in a sheet: only a part of what was copied, turned, linked, or with a calculation.
import { t } from '../../strings.js';
import { oneOf } from './small-parts.js';

/**
 * @param {{pasteAs(way: object)}} copying  see pasteAs() of the engine
 * @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells
 */
export function pasteParts(engine, copying, cells) {
  const { c_oSpecialPasteProps: WHAT, c_oSpecialPasteOperation: COUNT } = engine.Asc;
  const WAYS = {
    values: { what: WHAT.pasteOnlyValues }, valuesNumbers: { what: WHAT.valueNumberFormat }, valuesLooks: { what: WHAT.valueAllFormating },
    formulas: { what: WHAT.pasteOnlyFormula }, formulasNumbers: { what: WHAT.formulaNumberFormat },
    looks: { what: WHAT.pasteOnlyFormating }, noBorders: { what: WHAT.formulaWithoutBorders }, widths: { what: WHAT.formulaColumnWidth },
    turned: { what: WHAT.paste, isTurned: true }, columnWidths: { what: WHAT.columnWidth }, comments: { what: WHAT.comments },
  };
  const ANY = { all: WHAT.paste, values: WAYS.values.what, valuesNumbers: WAYS.valuesNumbers.what, valuesLooks: WAYS.valuesLooks.what, formulas: WAYS.formulas.what, formulasNumbers: WAYS.formulasNumbers.what, noBorders: WAYS.noBorders.what };
  const COUNTS = { none: COUNT.none, add: COUNT.add, subtract: COUNT.subtract, multiply: COUNT.multiply, divide: COUNT.divide };
  const FRESH = { what: ANY.all, count: COUNTS.none, isTurned: false, skipsEmpty: false };
  let own = FRESH;
  const whatName = (id) => t(`pasteAs.${id}`), countName = (id) => t(`count.${id}`);
  const nameOf = (values, value) => Object.keys(values).find((id) => values[id] === value);
  const flip = (id, key) => ({ id, isOn: () => own[key], run: () => { own = { ...own, [key]: !own[key] }; } });
  const pasteAs = cells((way) => copying.pasteAs(way));
  return [
    {
      id: 'pasteAs', value: () => '',
      list: () => [
        ...Object.entries(WAYS).map(([id, way]) => ({ id: `pasteAs-${id}`, name: whatName(id), run: () => pasteAs(way) })),
        ...(engine.canLink() ? [{ id: 'pasteAs-links', name: whatName('links'), run: cells(() => engine.pasteLinks()) }] : []),
      ],
    },
    {
      id: 'pasteOwn',
      opens: () => { own = FRESH; },
      page: () => [
        { id: 'pasteWhat', value: () => whatName(nameOf(ANY, own.what)), list: () => oneOf('pasteWhat', ANY, whatName, () => own.what, (what) => { own = { ...own, what }; }) },
        { id: 'pasteCount', value: () => countName(nameOf(COUNTS, own.count)), list: () => oneOf('pasteCount', COUNTS, countName, () => own.count, (count) => { own = { ...own, count }; }) },
        flip('pasteSkips', 'skipsEmpty'),
        flip('pasteTurned', 'isTurned'),
        { id: 'pasteNow', icon: 'clipboard', returns: true, run: () => pasteAs(own) },
      ],
    },
  ];
}
