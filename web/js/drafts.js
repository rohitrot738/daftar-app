// Backups of open documents, so that no work is lost when the phone closes the app.
// The password of a file has to be here, too. No other app can read these files, and it goes with the backup.
//
// drafts/<id>/media/<name>  the document's pictures; a name never gets other content
// drafts/<id>/doc.bin       the document as the engine keeps it
// drafts/<id>/meta.json     written last: without it there is no draft
import { readJson, writeJson } from './platform.js';

export function createDrafts(platform) {
  const folder = (id) => `drafts/${id}`;
  const mediaFolder = (id) => `${folder(id)}/media`;

  async function storedMedia(id) {
    const stored = await platform.listStore(mediaFolder(id));
    return stored.map(({ path }) => path.slice(mediaFolder(id).length + 1));
  }

  return {
    async write({ id, type, name, file, original, password, kept, bin, media }) {
      const stored = await storedMedia(id);
      for (const picture in media)
        if (!stored.includes(picture)) await platform.writeStore(`${mediaFolder(id)}/${picture}`, media[picture]);
      await platform.writeStore(`${folder(id)}/doc.bin`, bin);
      await writeJson(platform, `${folder(id)}/meta.json`, { type, name, file, original, password, kept, savedAt: Date.now() });
      for (const picture of stored)
        if (!(picture in media)) await platform.removeStore(`${mediaFolder(id)}/${picture}`);
    },

    /** Newest first. Throws away what is left of a first backup that was cut off. */
    async list() {
      const stored = await platform.listStore('drafts');
      const drafts = [];
      for (const id of new Set(stored.map(({ path }) => path.split('/')[1]))) {
        const meta = await readJson(platform, `${folder(id)}/meta.json`, null);
        if (meta) drafts.push({ id, type: meta.type, name: meta.name, savedAt: meta.savedAt });
        else await platform.removeStore(folder(id));
      }
      return drafts.sort((a, b) => b.savedAt - a.savedAt);
    },

    async read(id) {
      const meta = await readJson(platform, `${folder(id)}/meta.json`, null);
      const bin = await platform.readStore(`${folder(id)}/doc.bin`);
      if (!meta || !bin) return null;
      const media = {};
      for (const picture of await storedMedia(id)) media[picture] = await platform.readStore(`${mediaFolder(id)}/${picture}`);
      return { type: meta.type, name: meta.name, file: meta.file, original: meta.original, password: meta.password, kept: meta.kept, bin, media };
    },

    remove: (id) => platform.removeStore(folder(id)),
  };
}
