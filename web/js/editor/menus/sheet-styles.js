// The styles of cells: ready looks for good and bad news, headings, totals, notes and numbers.
import { t } from '../../strings.js';
import { make } from '../../ui.js';

// What Excel has, by its numbers for them
const GROUPS = {
  verdict: [0, 27, 26, 28],
  data: [22, 23, 53, 20, 24, 10, 21, 11],
  headings: [15, 16, 17, 18, 19, 25],
  accents: [30, 34, 38, 42, 46, 50, 31, 35, 39, 43, 47, 51, 32, 36, 40, 44, 48, 52, 29, 33, 37, 41, 45, 49],
  numbers: [3, 6, 4, 7, 5],
};
const PALE = ['', ', 20%', ', 40%', ', 60%'];

/** @returns {string} the name of one of Excel's own styles as a person can read it */
function nameOf({ id, name }) {
  if (id === null) return name;
  if (GROUPS.accents.includes(id)) return t('cellStyle.accent', { number: Math.floor((id - 29) / 4) + 1 }) + PALE[(id - 29) % 4];
  return t(`cellStyle.${id}`);
}

/** Its name, dressed as a cell would be. */
function sample(style) {
  const element = make('span', { className: 'sample', textContent: nameOf(style) });
  const { bold, italic, underline, colour, back, lines } = style;
  Object.assign(element.style, {
    color: `#${colour}`, background: back ? `#${back}` : '#fff', fontWeight: bold ? 700 : 400, fontStyle: italic ? 'italic' : 'normal', textDecoration: underline ? 'underline' : 'none',
  });
  for (const [side, line] of Object.entries(lines)) if (line) element.style[`border-${side}`] = `${line.isDouble ? 3 : Math.max(1, line.width)}px ${line.isDouble ? 'double' : 'solid'} #${line.colour}`;
  return element;
}

/** @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells */
export function stylesPart(engine, cells) {
  const { api } = engine;
  const put = cells((name) => api.asc_setCellStyle(name));
  const button = (style) => ({ id: `cellStyle-${style.name}`, name: nameOf(style), draws: () => sample(style), isOn: (now) => now.cellStyle === style.name, run: () => put(style.name) });
  return {
    id: 'cellStyle',
    value(now) {
      const style = engine.cellStyles().find(({ name }) => name === now.cellStyle);
      return style ? nameOf(style) : '';
    },
    page() {
      const styles = engine.cellStyles(), own = styles.filter(({ id }) => id === null);
      return [
        ...(own.length ? [{ id: 'cellStyles.own', wraps: true, row: own.map(button) }] : []),
        ...Object.entries(GROUPS).map(([group, ids]) => ({ id: `cellStyles.${group}`, wraps: true, row: ids.map((id) => styles.find((style) => style.id === id)).filter(Boolean).map(button) })),
      ];
    },
  };
}
