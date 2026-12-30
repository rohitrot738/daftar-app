// The small menu beside what is chosen: some text, or a mark that a finger has touched.
import { t } from '../strings.js';
import { icon, make } from '../ui.js';
import { OVER, coloursFor } from './looks.js';

const EDGE = 8, GAP = 10, KNOB = 24; // px. KNOB: so much is below the text for the handles

/**
 * @param {object} does
 * @param {() => void} does.copy
 * @param {() => void} does.comment  on the chosen text
 * @param {(id: string) => void} does.talk  about a mark
 * @param {object} looks  see looks.js
 * @param {() => string} writer
 */
export function createPopup(pdf, holder, does, looks, writer) {
  const menu = make('div', { className: 'popup rows', hidden: true, role: 'toolbar', ariaLabel: t('menu') });
  let mark = null; // the id of the one that was touched
  let shows = null; // what the buttons are for: 'text', or the id of a mark

  const button = (id, properties, ...content) => {
    const element = make('button', properties, ...content);
    element.dataset.tool = id;
    return element;
  };
  const sign = (id, ariaLabel, picture, onclick) => button(id, { className: 'icon-button', ariaLabel, onclick }, picture);

  function put(kind) {
    const [id] = pdf.markChosen(kind, looks.colourOf(kind), kind === 'highlight' ? OVER : 1, writer());
    pdf.chooseNothing();
    take(id ?? null);
  }
  const forText = () => [
    [
      sign('highlight', t('mark.highlight'), icon('highlight'), () => put('highlight')), sign('underline', t('mark.underline'), icon('underline'), () => put('underline')),
      sign('strikeout', t('mark.strikeout'), icon('strikethrough'), () => put('strikeout')), sign('comment', t('tool.comment'), icon('message-plus'), does.comment),
    ],
    [button('copy', { textContent: t('menu.copy'), onclick: does.copy }), button('selectAll', { textContent: t('menu.selectAll'), onclick: () => pdf.chooseAll() })],
  ];

  function forMark({ id, kind, color }) {
    const colours = ['highlight', 'underline', 'strikeout', 'squiggly', 'ink'].includes(kind) ? coloursFor(kind === 'highlight') : [];
    const swatches = colours.map((one) => {
      const swatch = button(`colour-${one.color}`, {
        className: 'icon-button swatch', ariaLabel: one.name, ariaPressed: String(one.color === color),
        onclick() {
          pdf.changeMark(id, { color: one.color });
          looks.keepColour(kind, one.color);
          fill();
        },
      });
      swatch.style.setProperty('--swatch', `#${one.color}`);
      return swatch;
    });
    return [[...swatches, sign('talk', t('tool.comment'), icon('message-plus'), () => does.talk(id)), sign('remove', t('button.delete'), icon('trash'), () => pdf.removeMarks([id]))]];
  }

  function fill() {
    const touched = mark && pdf.marks().find(({ id }) => id === mark), rows = shows === 'text' ? forText() : touched ? forMark(touched) : [];
    menu.replaceChildren(...rows.map((row) => make('div', {}, ...row)));
  }

  /** A finger has touched this mark. null: none */
  function take(id) {
    mark = id;
    shows = null;
    menu.hidden = true;
  }

  /** What the menu stands beside, in px from the corner of the holder. @returns {{top, bottom, middle}|null} */
  function place() {
    const text = pdf.chosen(), width = holder.clientWidth;
    if (text) {
      const { start, end } = text, isOneLine = end.bottom.y - start.top.y < 1.5 * (start.bottom.y - start.top.y);
      return { top: Math.min(start.top.y, end.top.y), bottom: Math.max(start.bottom.y, end.bottom.y) + KNOB, middle: isOneLine ? (start.top.x + end.top.x) / 2 : width / 2 };
    }
    const seen = mark && pdf.markSeen(mark);
    if (!seen) mark = null; // it is gone
    return seen && { top: seen.top, bottom: seen.bottom, middle: (Math.max(0, seen.left) + Math.min(width, seen.right)) / 2 };
  }

  return {
    element: menu,
    take,
    /** @returns {string|null} where it belongs. Another answer: it has moved. null: nothing is chosen */
    where() {
      const now = place();
      return now && JSON.stringify([mark, now]);
    },
    hide() { menu.hidden = true; },
    show() {
      const now = place(), about = pdf.chosen() ? 'text' : mark;
      if (!now) return;
      if (about === 'text') mark = null;
      if (shows !== about) {
        shows = about;
        fill();
      }
      menu.hidden = false;
      const { clientWidth: width, clientHeight: height } = holder, { offsetWidth, offsetHeight } = menu;
      menu.hidden = now.bottom < 0 || now.top > height;
      const above = now.top - GAP - offsetHeight, below = now.bottom + GAP;
      menu.style.left = `${Math.max(EDGE, Math.min(now.middle - offsetWidth / 2, width - EDGE - offsetWidth))}px`;
      menu.style.top = `${above >= EDGE ? above : below + offsetHeight + EDGE <= height ? below : (height - offsetHeight) / 2}px`;
    },
    /** @returns {boolean} whether a mark was chosen */
    close() {
      const wasChosen = mark !== null;
      take(null);
      return wasChosen;
    },
  };
}
