// Parts that several menus have.
import { t } from '../../strings.js';

const CM = 10; // the engine counts in mm

export const round = (number) => Math.round(number * 100) / 100;

/** The name of a size of paper. An envelope is called like 'envelope10' or 'envelopeC5' in the lists of sizes. */
export function nameOfSize(id) {
  if (id === 'photo') return t('size.photo');
  return id.startsWith('envelope') ? t('size.envelope', { name: id.slice(8).replace(/^\d/, '#$&') }) : id;
}

export const percent = (id, get, set, more) => ({ id, step: 5, min: 0, max: 100, digits: 0, unit: '%', value: get, set, ...more });

/** A length in cm. @param {() => number|undefined} get  in mm, as set() gets it */
export const length = (id, get, set, more) => ({ id, step: 0.25, min: 0, max: 55, unit: t('unit.cm'), value: () => { const mm = get(); return Number.isFinite(mm) ? mm / CM : undefined; }, set: (cm) => set(cm * CM), ...more });

/**
 * The lines of a list from which one is chosen.
 * @param {Record<string, *>} values  what is chosen, by the end of the id of its line
 * @param {(id: string) => string} name
 */
export const oneOf = (prefix, values, name, now, put) => Object.entries(values).map(([id, value]) => ({ id: `${prefix}-${id}`, name: name(id), isOn: () => now() === value, run: () => put(value) }));

/**
 * How large something is, with a button that keeps its width and its height together.
 * @param {(() => {width: number, height: number, keepsRatio: boolean}|null) & {change: Function}} thing
 */
export function sizeParts(thing) {
  const resize = (key, other) => (mm) => { const now = thing(); thing.change({ [key]: mm, ...(now.keepsRatio && { [other]: now[other] * mm / now[key] }) }); };
  return [
    length('drawingWidth', () => thing()?.width, resize('width', 'height'), { min: 0.1 }), length('drawingHeight', () => thing()?.height, resize('height', 'width'), { min: 0.1 }),
    { id: 'keepsRatio', isOn: () => thing()?.keepsRatio, run: () => thing.change({ keepsRatio: !thing().keepsRatio }) },
  ];
}
