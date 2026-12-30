// A PDF for session.js, which knows how files are opened, saved and backed up, and talks to an engine and a converter about it.
// The engine has the file as it was opened, and what has changed since then. The converter puts the two together: what was in the
// file stays there as it is, and the new things go behind it.
import { ConvertError } from '../converter/error.js';
import { pack, unpack } from './pack.js';
import { withoutRests } from './rewrite.js';

const SIGNED = new TextEncoder().encode('/ByteRange'); // every signature says so which bytes it is for

function isIn(bytes, sought) {
  for (let i = bytes.indexOf(sought[0]); i >= 0; i = bytes.indexOf(sought[0], i + 1)) if (sought.every((byte, k) => bytes[i + k] === byte)) return true;
  return false;
}

/** Says what a file lacks of all that it should have. Something that cannot be put into it is left out without a word. @param {object|null} found  see lookIntoPdf() */
function check(found, { pages, marks, sizes = [], texts = {} }) {
  const fail = (what) => { throw new ConvertError('failed', what); };
  if (found?.pages !== pages || found.marks !== marks) fail(`the file has ${found?.pages} pages and ${found?.marks} marks, not ${pages} and ${marks}`);
  const others = sizes.flatMap((size, i) => (size.some((value, k) => Math.abs(value - found.sizes[i][k]) > 1) ? [i + 1] : [])); // a size is rounded on the way
  if (others.length) fail(`these pages are not as they should be: ${others}`);
  const lost = Object.entries(texts).filter(([name, text]) => (found.texts[name] ?? '') !== text).length;
  if (lost) fail(`${lost} fields of the form do not have what was written into them`);
}

/**
 * @param {(bytes: Uint8Array, password: string) => Promise<object|null>} show  opens it on the page, see engine.js. null: nobody has the password
 * @param {{markPdf: (bytes: Uint8Array, changes: Uint8Array, password: string, fonts: string[]) => Promise<Uint8Array>}} converter
 * @param {() => Promise<string[]>} fonts  the names of the engine's font files. The file takes what it needs of them into itself
 */
export function createDocument(show, converter, fonts) {
  let pdf, base, file; // file: its bytes as they were opened. base: what a backup calls them
  let isLess = false, hasRests = false; // isLess: something was taken out before the backup was made that is open now
  const merge = async (bytes, { changes, password }) => (changes ? converter.markPdf(bytes, changes, password, await fonts()) : bytes);

  return {
    engine: {
      /** @returns {Promise<boolean>} whether it is open */
      async open(bin, media) {
        const what = unpack(bin);
        file = await merge(media[what.base], what);
        isLess = Boolean(what.isLess);
        base = what.changes ? what.base.replace(/\d+/, (number) => Number(number) + 1) : what.base; // a backup never gets other bytes for a name
        pdf = await show(file, what.password);
        return pdf !== null;
      },
      bytes() {
        const counts = pdf.counts();
        return pack({ base, password: pdf.password(), ...counts, isLess: isLess || Boolean(counts.isLess), changes: pdf.changes() });
      },
      media: async () => ({ [base]: file }),
      counts: () => ({}),
      isSigned: () => isIn(file, SIGNED),
      isModified: () => Boolean(pdf?.isModified()), // the session also asks when a file has not opened
      markSaved: () => pdf.markSaved(),
      markUnsaved: () => pdf.markUnsaved(),
      onChange: (fn) => pdf.onChange(fn),
      finishTyping: () => true,
    },
    converter: {
      isHeavy: () => false,
      toEditor: async (bytes) => ({ bin: pack({ base: 'file-1.pdf', password: '', changes: null }), media: { 'file-1.pdf': bytes }, parts: [] }),
      /** The new file. What was taken out would still lie in it, so it is written anew without that. */
      async fromEditor(bin, media) {
        const what = unpack(bin), whole = await merge(media[what.base], what);
        check(pdf.look(whole, what.password), what);
        hasRests = Boolean(what.isLess);
        if (!hasRests) return whole;
        try {
          const less = await withoutRests(whole);
          check(pdf.look(less, what.password), what);
          hasRests = false;
          return less;
        } catch {
          return whole; // the page says so
        }
      },
    },
    /** Whether the file that was made last still has what was taken out, where nobody sees it but a program can find it. */
    hasRests: () => hasRests,
  };
}
