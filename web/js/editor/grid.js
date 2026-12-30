// A small table of numbers to write in, with a name above each column and one before each row. For the numbers of a chart.
import { t } from '../strings.js';
import { make } from '../ui.js';

const FIRST = 100; // rows that are shown until all are asked for

/**
 * @param {object} part  see parts.js
 * @param {(tool: object) => void} tap  uses a part: it is a change to the file
 */
export function createGrid(part, tap) {
  const { nameOf, headOf } = part;
  const element = make('div', { className: 'grid' });
  let fields = [], known;

  function field(row, column, isNumber) {
    const its = make('input', { type: isNumber ? 'number' : 'text', autocomplete: 'off', enterKeyHint: 'next', maxLength: 255 });
    if (isNumber) its.step = 'any';
    its.dataset.cell = `${row + 1}:${column + 1}`;
    its.onfocus = () => { its.select(); part.touched(row, column); tap({ run() {} }); }; // the buttons beneath know what they are about now
    its.onkeydown = ({ key, isComposing }) => {
      if (key !== 'Enter' || isComposing) return;
      const below = fields.find((one) => one.row === row + 1 && one.column === column);
      if (below) below.its.focus();
      else its.blur();
    };
    its.onchange = () => {
      if (its.validity.badInput) update();
      else tap({ run: () => { if (part.put(row, column, its.value) === false) update(); } });
    };
    fields.push({ its, row, column });
    return its;
  }

  function build({ names, heads, most = FIRST, areHeadsNumbers, areHeadsFixed }) {
    fields = [];
    const cell = (tag, className, ...inner) => make(tag, { className }, ...inner);
    const rows = heads.slice(0, most).map((_, row) => {
      const head = field(row, -1, areHeadsNumbers);
      head.readOnly = Boolean(areHeadsFixed);
      return make('tr', {}, cell('th', 'first', head), ...names.map((_, column) => cell('td', '', field(row, column, true))));
    });
    const top = make('tr', {}, cell('td', 'first'), ...names.map((_, column) => cell('th', '', field(-1, column))));
    element.replaceChildren(make('table', {}, make('thead', {}, top), make('tbody', {}, ...rows)));
  }

  function update() {
    const now = part.grid(), shape = JSON.stringify([now.names.length, now.heads.length, now.most, now.areHeadsNumbers, now.areHeadsFixed]);
    if (shape !== known) {
      known = shape;
      build(now);
    }
    const name = (column) => now.names[column] || nameOf(column), head = (row) => now.heads[row] || headOf(row);
    for (const { its, row, column } of fields) {
      const value = row < 0 ? now.names[column] : column < 0 ? now.heads[row] : now.values[column][row];
      its.ariaLabel = row < 0 ? t('grid.name', { name: nameOf(column) }) : column < 0 ? t('grid.name', { name: headOf(row) }) : `${name(column)}, ${head(row)}`;
      if (row < 0) its.placeholder = nameOf(column);
      else if (column < 0) its.placeholder = headOf(row);
      const text = value === null || value === undefined ? '' : typeof value === 'number' ? String(Number(value.toPrecision(15))) : value;
      if (its !== document.activeElement && its.value !== text) its.value = text;
    }
  }
  return { element, update };
}
