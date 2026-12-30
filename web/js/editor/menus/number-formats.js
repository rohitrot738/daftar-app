// The ways in which pages, notes and captions are numbered.
const FORMATS = {
  1: ['Decimal', '1, 2, 3'],
  hindi: ['HindiNumbers', '\u0967, \u0968, \u0969'],
  i: ['LowerRoman', 'i, ii, iii'],
  I: ['UpperRoman', 'I, II, III'],
  a: ['LowerLetter', 'a, b, c'],
  A: ['UpperLetter', 'A, B, C'],
  signs: ['Chicago', '*, \u2020, \u2021'],
};
export const PAGES = ['1', 'hindi', 'i', 'I', 'a', 'A'], NOTES = [...PAGES, 'signs'], CAPTIONS = ['1', 'i', 'I', 'a', 'A'];

/**
 * A line of a menu to choose one of them.
 * @param {{id: string, of: string[], value: (now: object) => number|undefined, set: (format: number) => void}} part  value, set: the engine's number of it
 */
export function numberFormat({ Asc: { c_oAscNumberingFormat: numbers } }, { of, value, set, ...part }) {
  const all = of.map((key) => ({ key, format: numbers[FORMATS[key][0]], sample: FORMATS[key][1] }));
  return {
    ...part,
    value: (now) => all.find(({ format }) => format === value(now))?.sample ?? '',
    list: () => all.map(({ key, format, sample }) => ({ id: `format-${key}`, name: sample, isOn: (now) => value(now) === format, run: () => set(format) })),
  };
}
