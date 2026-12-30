import { ConvertError } from './error.js';
import { readFonts } from './fonts.js';
import { isHeavy } from './parts.js';

const FILES = new URL('../../converter/', import.meta.url);

/** The functions of core.js as promises. Every call gets its own worker, so neither a crash
 *  nor a full memory in one conversion can reach the page or the next conversion. */
export function createConverter() {
  let compiled;

  async function run(action, ...args) {
    compiled ??= WebAssembly.compileStreaming(fetch(new URL('x2t.wasm', FILES)));
    const message = { compiled: await compiled, script: new URL('x2t.js', FILES).href, action, args };
    const worker = new Worker(new URL('worker.js', import.meta.url));
    try {
      return await new Promise((resolve, reject) => {
        worker.onmessage = ({ data }) => (data.error ? reject(new ConvertError(data.error.code, data.error.message)) : resolve(data.result));
        worker.onerror = (event) => reject(new ConvertError('failed', event.message));
        worker.postMessage(message);
      });
    } finally {
      worker.terminate();
    }
  }

  return {
    isHeavy,
    /** @param {{ext: string, type: string}} format  see foreign.js */
    toModern: (bytes, format, password) => run('toModern', bytes, format, password),
    lock: (bytes, password) => run('lock', bytes, password),
    toOther: (bytes, type, ext, charts) => run('toOther', bytes, type, ext, charts),
    toList: (bytes) => run('toList', bytes),
    letters: (bytes, people, options) => run('letters', bytes, people, options),
    toEditor: (bytes, type) => run('toEditor', bytes, type),
    fromEditor: (bin, media, type, kept) => run('fromEditor', bin, media, type, kept),
    /** @param {string[]} fonts  names of the engine's font files, as for toPdf() */
    markPdf: async (bytes, changes, password, fonts) => run('markPdf', bytes, changes, password, await readFonts(fonts)),
    toPdf: async (pages, media, fonts) => run('toPdf', pages, media, await readFonts(fonts)),
  };
}
