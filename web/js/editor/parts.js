// What the menus are made of. A part is one of
//   {row, id, wraps}               buttons beside each other: `row` holds tools, see toolbar.js. With an id they have a name before them.
//                                  wraps: in as many lines as they need. stays: they stay there when the page scrolls
//   {list, id, value}              a line that opens a list. list(now) gives the tools to choose from, value(now) what is chosen
//   {page, id, value, over, title} a line that opens a page with parts of its own: page(now) gives them. value may be left out.
//                                  over: small words above its name. title: of the page, if that is not the name, or title().
//                                  under: small words below its name, which a choice may have, too.
//                                  draws() may give an element that stands before the name, like a picture of what it is about.
//                                  opens(now) comes before it is shown for the first time. When follows(now) becomes something
//                                  else, the page has other parts and is made anew. travels: the page goes from place to
//                                  place in the file, so it stays when something else is at the caret
//   {step, min, max, unit, id, value, set, digits, start}   a number with − and +, which can be typed as well. value(now) may
//                                  be undefined, − and + begin at `start` then. unit: what stands behind it, or unit(now).
//                                  empty: words that stand there without a number. The person may take it out then, for set(null)
//   {field, id, value, set, note, late}  a line to write in. field: 'text', or another type of an input, or 'lines' for more
//                                  than one line. set(text) comes with every letter, or with `late` once, when the person
//                                  goes on to something else. picks: it takes cells, which can be chosen on the sheet as well.
//                                  more: a part with a page, which a button beside the line opens
//   {grid, id, nameOf, headOf, put, touched}   a table to write in: grid() gives {names, heads, values, most, areHeadsNumbers,
//                                  areHeadsFixed}, the names of the columns, those of the rows, and a list of numbers for each
//                                  column. put(row, column, text): -1 for the names and the heads. touched(row, column): the caret is there
//   {written, id}                  a list in levels to write in, see entries.js
//   {note}                         words to read, or note(now)
//   {piece, follows}               parts that change while the others stay: piece(now) gives them anew whenever follows(now) becomes something else. A part with
//                                  an id that was there before stays as it is, and somebody who writes in it can go on
//   {heading}                      the name of the parts below it
//   {facts}                        a small table to read: rows of [name, ...values]. The name of the first row is empty when it has
//                                  the names of the columns
//   {isOn, id, run}                a switch
//   {choice, isOn, id, name, run, level}   one line of a list that stands on the page itself. level: from 1, for a list in levels
//   {icon, id, run, value}         a line that does something. value(now) may show what comes of it. leadsTo(now) in the place of run(now) gives a part whose page is
//                                  shown then. When run() has to wait for something, it may give a promise of such a part
// They all may have isOff(now) and a `hint`, `needs` (see lock.js), and `closes`, also as a function: the menu goes when it is used. The keyboard is there again if it
// was before, or in any case with `writes: true`, or not with `writes: false`. `returns`: from its page back to the menu.
import { t } from '../strings.js';
import { icon, make } from '../ui.js';
import { showIn } from './font-faces.js';
import { createEntries } from './entries.js';
import { createGrid } from './grid.js';
import { isOff } from './lock.js';
import { createRow, nameOf } from './tool-row.js';

const kindOf = (part) => ['row', 'list', 'page', 'step', 'field', 'grid', 'written', 'choice', 'isOn', 'note', 'heading', 'facts', 'piece'].find((kind) => part[kind]) ?? 'run';

/**
 * @param {object} part
 * @param {{state: object, tap: (tool: object) => void, open: (part: object) => void}} context
 *   tap: uses a tool or a part. open: shows the list or the page of a part. pick(part, show): the finger chooses cells for this part from now on,
 *   until it is asked again or something else is used. show(cells): what is chosen just now, or null at the end
 * @returns {{element: HTMLElement, update(now: object): void}}
 */
export function createPart(part, context) {
  const made = CREATE[kindOf(part)](part, context);
  if (part.id && !part.row) made.element.dataset.tool = part.id;
  return made;
}

const CREATE = {
  row({ id, row, wraps, stays }, { state, tap }) {
    const buttons = make('div', { className: wraps ? 'tools wraps' : stays ? 'tools stays' : 'tools', role: 'group' });
    const { fill, update } = createRow(buttons, state, tap);
    fill([row]);
    if (!id) return { element: buttons, update };
    buttons.ariaLabel = nameOf({ id });
    return { element: make('div', { className: 'named' }, make('p', { textContent: nameOf({ id }) }), buttons), update };
  },

  list(part, { open }) {
    const value = make('span', { className: 'value' });
    const element = line(part, () => open(part), value, icon('chevron-right'));
    return { element, update: updater(element, part, (now) => { value.textContent = part.value(now) ?? ''; }) };
  },

  page(part, context) {
    return CREATE.list({ value: () => '', ...part }, context);
  },

  step(part, { tap }) {
    const { step, min, max, digits = 2, start = min } = part, name = nameOf(part);
    const field = make('input', { inputMode: 'decimal', autocomplete: 'off', enterKeyHint: 'done', ariaLabel: name, placeholder: part.empty ?? '' });
    let value;
    const use = (to) => tap({ ...part, run: () => part.set(Math.min(max, Math.max(min, Number(to.toFixed(digits))))) });
    const show = () => { field.value = value === undefined ? '' : String(Number(value.toFixed(digits))); };
    // From 11.5 the next one is 12, not 12.5.
    const up = () => use(value === undefined ? start : (Math.floor(value / step + 1e-6) + 1) * step);
    const down = () => use(value === undefined ? start : (Math.ceil(value / step - 1e-6) - 1) * step);
    field.onfocus = () => field.select();
    field.onkeydown = ({ key, isComposing }) => { if (key === 'Enter' && !isComposing) field.blur(); };
    field.onchange = () => {
      const typed = numberOf(field.value);
      if (part.empty && !field.value.trim()) return tap({ ...part, run: () => part.set(null) });
      if (typed === null) return show();
      use(typed);
    };
    field.onblur = show;
    const less = make('button', { className: 'icon-button', ariaLabel: t('part.less', { name }), onclick: () => down() }, icon('minus'));
    const more = make('button', { className: 'icon-button', ariaLabel: t('part.more', { name }), onclick: () => up() }, icon('plus'));
    const unit = make('span', { className: 'unit', textContent: part.unit });
    const element = make('div', { className: 'part', role: 'group', ariaLabel: name },
      make('span', { textContent: name }), less, field, ...(part.unit ? [unit] : []), more);
    return {
      element,
      update(now) {
        value = part.value(now) ?? undefined;
        if (typeof part.unit === 'function') unit.textContent = part.unit(now);
        const off = isOff(part, now);
        element.ariaDisabled = field.readOnly = off;
        less.ariaDisabled = String(off || value <= min);
        more.ariaDisabled = String(off || value >= max);
        if (document.activeElement !== field) show();
      },
    };
  },

  field(part, { state, tap, pick, open }) {
    const name = nameOf(part);
    const hasLines = part.field === 'lines';
    const field = make(hasLines ? 'textarea' : 'input', {
      ...(hasLines ? { rows: 3 } : { type: part.field, enterKeyHint: 'done' }), autocomplete: 'off', ariaLabel: name, maxLength: part.max ?? 255,
    });
    if (part.field === 'number') field.step = 'any';
    let picked = null;
    const show = () => { field.value = picked ?? part.value(state.now) ?? ''; };
    const button = part.picks && make('button', { className: 'icon-button', ariaLabel: t('part.pick'), ariaPressed: 'false', onclick: () => pick(part, (cells) => {
      picked = cells;
      button.ariaPressed = String(cells !== null);
      show();
    }) }, icon('hand-finger'));
    const more = part.more && make('button', { className: 'icon-button', ariaLabel: nameOf(part.more), onclick: () => open(part.more) }, icon('adjustments-horizontal'));
    if (more) more.dataset.tool = part.more.id;
    if (part.late) {
      field.onchange = () => {
        const text = field.value; // the end of choosing cells may write something else here
        if (!field.validity.badInput) tap({ ...part, run: () => part.set(text) });
      };
      field.onblur = show;
    } else {
      field.oninput = () => {
        part.set(field.value);
        state.set({}); // what else is on the page may be of use now
      };
    }
    if (!hasLines) field.onkeydown = ({ key, isComposing }) => { if (key === 'Enter' && !isComposing) field.blur(); };
    return {
      element: make('div', { className: 'part written' }, make('span', { textContent: name }), field, ...(button ? [button] : []), ...(more ? [more] : []), ...(part.note ? [make('small', { textContent: part.note })] : [])),
      update(now) {
        field.disabled = isOff(part, now);
        if (button) button.ariaDisabled = String(field.disabled);
        if (document.activeElement !== field) show();
      },
    };
  },

  grid(part, { tap }) {
    return createGrid(part, tap);
  },

  written({ written }, { tap }) {
    return createEntries(written, tap);
  },

  note({ note }) {
    const element = make('p', { className: 'note', textContent: typeof note === 'string' ? note : '' });
    return { element, update(now) { if (typeof note !== 'string') element.textContent = note(now); } };
  },

  heading({ heading }) {
    return { element: make('h3', { textContent: heading }), update() {} };
  },

  facts({ facts }) {
    const rowOf = ([name, ...values]) => make('tr', {}, ...(name
      ? [make('th', { scope: 'row', textContent: name }), ...values.map((value) => make('td', { textContent: value }))]
      : [make('td'), ...values.map((value) => make('th', { scope: 'col', textContent: value }))]));
    return { element: make('table', { className: 'facts' }, ...facts.map(rowOf)), update() {} };
  },

  choice(part, context) {
    const { element, update } = createChoice(part, context);
    if (part.level) {
      element.style.paddingLeft = `${16 + (part.level - 1) * 20}px`;
      element.ariaDescription = t('part.level', { level: part.level });
    }
    return { element, update };
  },

  piece({ piece, follows }, context) {
    const element = make('div', { className: 'piece' });
    let followed = null, made = [], known = new Map();
    function fill(now) {
      const before = known;
      known = new Map();
      made = piece(now).map((part) => {
        const one = before.get(part.id) ?? createPart(part, context);
        if (part.id) known.set(part.id, one);
        return one;
      });
      const wanted = made.map((one) => one.element);
      for (const child of [...element.children]) if (!wanted.includes(child)) child.remove();
      let place = element.firstChild; // those that stay are not touched: they would lose the keyboard
      for (const child of wanted) {
        if (child === place) place = place.nextSibling;
        else element.insertBefore(child, place);
      }
    }
    return {
      element,
      update(now) {
        if (follows(now) !== followed) {
          followed = follows(now);
          fill(now);
        }
        for (const one of made) one.update(now);
      },
    };
  },

  isOn(part, { tap }) {
    const element = line(part, () => tap(part), make('span', { className: 'switch' }));
    element.role = 'switch';
    return { element, update: updater(element, part, (now) => { element.ariaChecked = String(Boolean(part.isOn(now))); }) };
  },

  run(part, { tap }) {
    const value = make('span', { className: 'value' });
    const element = line(part, () => tap(part), ...(part.value ? [value] : []));
    element.prepend(icon(part.icon));
    return { element, update: updater(element, part, (now) => { if (part.value) value.textContent = part.value(now); }) };
  },
};

const line = (part, onclick, ...more) => make('button', { className: 'part', onclick }, ...(part.draws ? [make('i', { className: 'drawn', ariaHidden: 'true' }, part.draws())] : []),
  make('span', {}, ...(part.over ? [make('small', { textContent: part.over })] : []), nameOf(part), ...under(part)), ...more);
const under = (part) => (part.under ? [make('small', { textContent: part.under })] : []);

const updater = (element, part, more) => (now) => {
  element.ariaDisabled = String(isOff(part, now));
  more?.(now);
};

/** The name of a style looks like the text that has it, as far as a list has room for it. */
function dress(name, { size, bold, italic, colour, back, line, middle }) {
  name.style.fontSize = `${Math.min(1.6, Math.max(0.85, size / 11))}em`;
  if (back) Object.assign(name.style, { background: back, padding: '4px 8px' });
  if (line) name.style.borderBottom = `1.5px solid ${line}`;
  if (middle) name.style.textAlign = 'center';
  if (bold) name.style.fontWeight = 700;
  if (italic) name.style.fontStyle = 'italic';
  if (colour) name.style.color = colour;
}

/** A piece of a line. @param {{parts: number[], isDouble: boolean}} line  parts: how thick it is, then how long its dashes and the gaps between them are */
function drawLine({ parts: [width, ...dashes], isDouble }) {
  const [svg, path] = ['svg', 'path'].map((tag) => document.createElementNS('http://www.w3.org/2000/svg', tag));
  svg.setAttribute('class', 'line');
  svg.setAttribute('viewBox', '0 0 72 12');
  svg.setAttribute('aria-hidden', 'true');
  path.setAttribute('d', isDouble ? 'M0 4h72M0 8h72' : 'M0 6h72');
  path.setAttribute('stroke-width', width);
  path.setAttribute('stroke-dasharray', dashes.join(' '));
  svg.append(path);
  return svg;
}

/** One line of a list. The chosen one has a tick. font, look, dots, line and sample show what it is about: letters, a style, colours, a line, what comes of it. */
export function createChoice(tool, { state, tap }) {
  const name = make('span', {}, nameOf(tool), ...under(tool));
  if (tool.font) showIn(name, tool.font);
  if (tool.look) dress(name, tool.look);
  const dots = tool.dots?.map((colour) => {
    const dot = make('i', { className: 'dot' });
    dot.style.background = colour;
    return dot;
  });
  const element = make('button', { className: 'part', onclick: () => tap(tool) }, ...(tool.icon ? [icon(tool.icon)] : []), name,
    ...(dots ? [make('span', { className: 'dots', ariaHidden: 'true' }, ...dots)] : []),
    ...(tool.line ? [drawLine(tool.line)] : []), ...(tool.sample === undefined ? [] : [make('span', { className: 'value', textContent: tool.sample })]), ...(tool.isOn ? [icon('check')] : []));
  element.dataset.tool = tool.id;
  const update = (now) => {
    element.ariaDisabled = String(isOff(tool, now));
    if (tool.isOn) element.ariaPressed = String(Boolean(tool.isOn(now)));
  };
  update(state.now);
  return { element, update };
}

/** A number as people type it: with a comma, like 1,5 or 1,50,000, or with the digits of Hindi. @returns {number|null} */
export function numberOf(text) {
  const digits = text.trim().replace(/[\u0966-\u096f]/g, (digit) => String(digit.charCodeAt(0) - 0x0966));
  const plain = /^-?[1-9]\d{0,2}(,\d{2,3})*,\d{3}(\.\d*)?$/.test(digits) ? digits.replaceAll(',', '') : digits.replace(',', '.');
  return /^-?(\d+\.?\d*|\.\d+)$/.test(plain) ? Number(plain) : null;
}
