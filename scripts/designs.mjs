// The themes for slides, see web/js/editor/menus/slide-look.js: each as the engine reads it, and what else a saved file needs of it.
import { readFileSync, writeFileSync } from 'node:fs';
import { loadX2t } from '../converter/node.mjs';
import { toEditor } from '../web/js/converter/core.js';
import { rewrite } from '../web/js/converter/zip.js';

const FILES = {
  blank: '01_blank', basic: '02_basic', classic: '03_classic', official: '04_official', leaf: '05_green leaf', lines: '06_lines', office: '07_office', safari: '08_safari', dotted: '09_dotted', corner: '10_corner', turtle: '11_tort',
};
/** The engine's themes have no font for Hindi. */
const withHindi = (bytes) => rewrite(bytes, (name) => /\/theme\/theme\d+\.xml$/.test(name) && ((xml) => xml.replaceAll('<a:cs typeface=""/>', '<a:cs typeface="Mangal"/>')));
const read = (path) => new Uint8Array(readFileSync(path));

/** @param {string} from  the folder with the engine's themes  @param {string} usual  the pptx that new files start with  @param {string} out  a folder that has the pictures of the themes already */
export async function makeDesigns(from, usual, out) {
  const all = { usual: read(usual), ...Object.fromEntries(Object.entries(FILES).map(([id, name]) => [id, withHindi(read(`${from}/${name}.pptx`))])) };
  for (const [id, bytes] of Object.entries(all)) {
    const { bin, media, kept } = toEditor(await loadX2t(), bytes, 'slide');
    writeFileSync(`${out}/${id}.bin`, bin);
    writeFileSync(`${out}/${id}.json`, JSON.stringify({ designs: kept.designs, media: Object.entries(media).map(([name, content]) => [name, Buffer.from(content).toString('base64')]) }));
  }
}
