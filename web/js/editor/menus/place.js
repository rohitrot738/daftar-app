// Where something stands on the page: beside, above or below what, or how far from it. For tables with text around them.
import { t } from '../../strings.js';

const CM = 10; // the engine counts in mm

/**
 * Parts for one direction.
 * @param {'X'|'Y'} axis
 * @param {{froms: object, aligns: object, icons: object}} kinds  from what it is measured, and the sides: {id: the engine's number}, {id: {icon}}
 * @param {() => {from: number, align: number|null, value: number|null}} now  value: in mm. Either align or value is null
 * @param {(place: object) => void} put
 */
export const placeParts = (axis, { froms, aligns, icons }, now, put) => [
  {
    id: `place${axis}From`,
    row: Object.entries(froms).map(([id, from]) => ({
      id: `place${axis}-${id}`, text: t(`place.${id}`), name: t(`place.from.${id}`), isOn: () => now()?.from === from, run: () => put({ ...now(), from }),
    })),
  },
  {
    id: `place${axis}Side`,
    row: Object.entries(aligns).map(([id, align]) => ({
      id: `place${axis}-${id}`, ...(icons[id] ?? { text: t(`place.${id}`) }), name: t(`place.${id}`),
      isOn: () => now()?.align === align, run: () => put({ ...now(), align, value: null }),
    })),
  },
  {
    id: `place${axis}`, step: 0.25, min: -50, max: 50, start: 0, unit: t('unit.cm'), value: () => { const mm = now()?.value; return Number.isFinite(mm) ? mm / CM : undefined; },
    set: (cm) => put({ ...now(), align: null, value: cm * CM }),
  },
];
