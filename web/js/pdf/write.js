// Filling in a page that has no fields: a text, a tick, a cross, today's date or a signature, where a finger says.
import { t } from '../strings.js';

const STROKES = { tick: [[0, 0.55, 0.35, 0.95, 1, 0.05]], cross: [[0, 0, 1, 1], [1, 0, 0, 1]] }; // from 0 to 1 across and down
const SIDE = 11, LINE = 1.6; // points of a tick
const SIGN = { width: 150, height: 60 }; // points: a signature is as large as fits in here
const IN_FIELD = 0.9; // so much of a field for a signature is filled

/**
 * @param {object} talk  see talk.js
 * @param {object} signs  see signs.js
 * @param {(id: string) => void} touch  chooses what was made
 */
export function createWriting(pdf, holder, { looks, talk, signs, touch }) {
  /** Draws strokes around a place of the window, but within the page. wide, high: px @returns {string} the id */
  function stamp({ x, y, page }, strokes, wide, high, color, line) {
    const { left, top } = holder.getBoundingClientRect(), seen = pdf.pageSeen(page);
    const inside = (at, from, to, half) => (to - from < 2 * half ? (from + to) / 2 : Math.max(from + half, Math.min(to - half, at)));
    const middle = [inside(x, left + seen.left, left + seen.right, wide / 2), inside(y, top + seen.top, top + seen.bottom, high / 2)];
    const lines = strokes.map((stroke) => {
      const places = [];
      for (let i = 0; i < stroke.length; i += 2) {
        const place = pdf.placeAt(middle[0] + (stroke[i] - 0.5) * wide, middle[1] + (stroke[i + 1] - 0.5) * high, page);
        places.push(...[place.x, place.y].map((part) => Math.round(part * 100) / 100));
      }
      return places;
    });
    return pdf.draw(page, lines, color, line, 1, talk.by());
  }

  /** @param {{x: number, y: number, page: number, scale: number}} at  the middle, px in the window. scale: px for one point */
  function putSign(sign, at, { width, height }) {
    const wide = Math.min(width, height * sign.ratio); // points
    touch(stamp(at, sign.strokes, wide * at.scale, wide / sign.ratio * at.scale, sign.color, Math.max(0.6, sign.line * wide)));
  }

  async function write({ page, x, y }, text) {
    const { size, color } = looks.text;
    await pdf.readyForText(text);
    touch(pdf.write(page, x, y, text, size, color, talk.by()));
  }

  return {
    /**
     * Puts something on the page.
     * @param {'note'|'text'|'date'|'tick'|'cross'|'sign'} kind
     * @param {number} x  px in the window, as y
     * @returns {boolean} whether there is a page
     */
    place(kind, x, y) {
      const place = pdf.placeAt(x, y);
      if (!place) return false;
      const { page, scale } = place, side = SIDE * scale;
      if (kind === 'note') talk.write(t('pdf.note'), t('pdf.noteMake'), (text) => pdf.addNote(page, place.x, place.y, text, talk.by()));
      if (kind === 'text') talk.write(t('pdf.text'), t('pdf.textMake'), (text) => write(place, text), '', false);
      if (kind === 'date') write(place, new Date().toLocaleDateString('en-GB')); // 05/01/2027, as people in India write it
      if (kind === 'tick' || kind === 'cross') stamp({ x, y, page }, STROKES[kind], side, side, looks.text.color, LINE);
      if (kind === 'sign') signs.choose((sign) => putSign(sign, { x, y, page, scale }, SIGN));
      return true;
    },
    /** Into a field of the form. */
    signField({ id, page }) {
      signs.choose((sign) => {
        const { left, top, right, bottom } = pdf.fieldSeen(id), corner = holder.getBoundingClientRect(), x = corner.left + (left + right) / 2, y = corner.top + (top + bottom) / 2;
        const { scale } = pdf.placeAt(x, y, page);
        putSign(sign, { x, y, page, scale }, { width: (right - left) / scale * IN_FIELD, height: (bottom - top) / scale * IN_FIELD });
      });
    },
    /** Another text at the same place. */
    change({ id, text }) {
      talk.write(t('pdf.text'), t('tool.saidChange'), async (words) => {
        await pdf.readyForText(words);
        pdf.rewrite(id, { text: words });
      }, text, false);
    },
  };
}
