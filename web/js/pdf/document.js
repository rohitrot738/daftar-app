// A PDF for session.js, which knows how files are opened, saved and backed up, and talks to an engine and a converter about it.
// The engine has the file as it was opened, and what has changed since then. The converter puts the two together: what was in the
// file stays there as it is, and the new things go behind it.
import { ConvertError } from '../converter/error.js';
import { pack, unpack } from './pack.js';

const SIGNED = new TextEncoder().encode('/ByteRange'); // every signature says so which bytes it is for

function isIn(bytes, sought) {
  for (let i = bytes.indexOf(sought[0]); i >= 0; i = bytes.indexOf(sought[0], i + 1)) if (sought.every((byte, k) => bytes[i + k] === byte)) return true;
  return false;
}

/**
 * @param {(bytes: Uint8Array, password: string) => Promise<object|null>} show  opens it on the page, see engine.js. null: nobody has the password
 * @param {{markPdf: (bytes: Uint8Array, changes: Uint8Array, password: string, fonts: string[]) => Promise<Uint8Array>}} converter
 * @param {() => Promise<string[]>} fonts  the names of the engine's font files. The file takes what it needs of them into itself
 */
export function createDocument(show, converter, fonts) {
  let pdf, base, file; // file: its bytes as they were opened. base: what a backup calls them
  const merge = async (bytes, { changes, password }) => (changes ? converter.markPdf(bytes, changes, password, await fonts()) : bytes);

  return {
    engine: {
      /** @returns {Promise<boolean>} whether it is open */
      async open(bin, media) {
        const what = unpack(bin);
        file = await merge(media[what.base], what);
        base = what.changes ? what.base.replace(/\d+/, (number) => Number(number) + 1) : what.base; // a backup never gets other bytes for a name
        pdf = await show(file, what.password);
        return pdf !== null;
      },
      bytes: () => pack({ base, password: pdf.password(), ...pdf.counts(), changes: pdf.changes() }),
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
      toEditor: async (bytes) => ({ bin: pack({ base: 'file-1.pdf', password: '', pages: 0, marks: 0, texts: {}, changes: null }), media: { 'file-1.pdf': bytes }, parts: [] }),
      /** The new file. Something that cannot be put into it is left out without a word, so it is looked into. */
      async fromEditor(bin, media) {
        const what = unpack(bin), bytes = await merge(media[what.base], what), found = await pdf.look(bytes, what.password);
        if (found?.pages !== what.pages || found.marks !== what.marks) throw new ConvertError('failed', `the file has ${found?.pages} pages and ${found?.marks} marks, not ${what.pages} and ${what.marks}`);
        const lost = Object.entries(what.texts ?? {}).filter(([name, text]) => (found.texts[name] ?? '') !== text).length;
        if (lost) throw new ConvertError('failed', `${lost} fields of the form do not have what was written into them`);
        return bytes;
      },
    },
  };
}
