// Looks into a finished PDF, to tell whether everything is in it. Not where the shown file is: that part of the engine has only
// one place for its settings, and takes them away from every file as soon as one is closed. So each look has a worker of its own.

/**
 * @param {Uint8Array} bytes
 * @param {string} [password]
 * @returns {Promise<{pages: number, marks: number, texts: Object<string, string>}|null>} texts: of all fields of a form, by the
 *   names of the fields. null: it does not open
 * @throws {Error} nobody could look
 */
export async function lookInto(bytes, password = '') {
  const worker = new Worker(new URL('draw.js', import.meta.url));
  try {
    const found = await new Promise((resolve, reject) => {
      worker.onmessage = ({ data }) => {
        if ('looked' in data) resolve(data.looked);
        else if ('fault' in data) reject(new Error(data.fault));
      };
      worker.onerror = (event) => {
        event.preventDefault();
        reject(new Error(event.message ?? 'the worker does not start'));
      };
      worker.postMessage({ look: { bytes, password } });
    });
    if (!found) return null;
    const { pages, marks, form } = found;
    return { pages, marks, texts: window.Daftar.textsInPdf(form) };
  } finally {
    worker.terminate();
  }
}
