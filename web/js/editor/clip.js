// What was copied last, whole. The phone's clipboard has no room for pictures and long pages, and other
// apps do not understand what the engine puts into a page for itself. So then they get a page of their
// own, with a mark on it, and by that mark this app finds everything in its own store.
//
// clip/<id>/<number>   the pictures
// clip/<id>/clip.json  written last: {html, pictures: [[address in the page, type], …]}
import { readJson, writeJson } from '../platform.js';

const MOST = 200_000; // letters. Android takes about 1 MB, and a Hindi letter has 3 bytes.
const MARK = /class="daftar-([\w-]+)"/;

const isShort = (text, html) => text.length + html.length <= MOST;
const escape = (text) => text.replaceAll('&', '&amp;').replaceAll('<', '&lt;');
const asPage = (text) => text.split(/\r?\n/).map((line) => `<p>${escape(line)}</p>`).join('');

export function createClip(platform) {
  async function keep(id, html, pictures) {
    const all = Object.entries(pictures);
    for (const [i, [, picture]] of all.entries()) await platform.writeStore(`clip/${id}/${i}`, new Uint8Array(await picture.arrayBuffer()));
    await writeJson(platform, `clip/${id}/clip.json`, { html, pictures: all.map(([address, { type }]) => [address, type]) });
  }

  async function read(id) {
    const clip = await readJson(platform, `clip/${id}/clip.json`, null);
    if (!clip) return null;
    const pictures = {};
    for (const [i, [address, type]] of clip.pictures.entries())
      pictures[address] = new Blob([await platform.readStore(`clip/${id}/${i}`)], { type });
    return { html: clip.html, pictures };
  }

  async function forgetOthers(id) {
    const ids = (await platform.listStore('clip')).map(({ path }) => path.split('/')[1]);
    for (const other of new Set(ids)) if (other !== id) await platform.removeStore(`clip/${other}`);
  }

  return {
    /**
     * @param {{text: string, html: string, page: string, pictures: Record<string, Blob>}} content
     *   from the engine. page: the html without what only the engine understands
     * @returns {Promise<boolean>} whether the phone itself has told the person about it
     */
    async copy({ text, html, page, pictures }) {
      if (!isShort(text, '')) throw new Error('too much text for the clipboard');
      const id = isShort(text, html) && !Object.keys(pictures).length ? null : crypto.randomUUID();
      if (id) {
        await keep(id, html, pictures);
        const other = isShort(text, page) ? page : asPage(text);
        html = `<div class="daftar-${id}">${isShort(text, other) ? other : ''}</div>`;
      }
      const isTold = await platform.copy(text, html);
      await forgetOthers(id).catch(() => {}); // they only take up room
      return isTold;
    },

    /** @returns {Promise<{text: string, html: string, pictures: Record<string, Blob>}>} for the engine */
    async paste() {
      const { text, html } = await platform.paste();
      const [, id] = html.match(MARK) ?? [];
      return { text, html, pictures: {}, ...(id && await read(id)) };
    },
  };
}
