// One editor on an otherwise empty page, with a blank or a given file open in it.
import { loadX2t } from '../../converter/node.mjs';
import { fromEditor } from '../../web/js/converter/core.js';
import { openPhone } from './phone.mjs';
import { findPicture, png } from './picture.mjs';

// As deep as the real editor page, because the engine asks for ../../../../sdkjs and ../../../../fonts.
const PATH = '/ui/editor/page/test/index.html';
const HTML = `<!doctype html><html lang="hi"><meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no">
<link rel="icon" href="data:,"><style>html, body { margin: 0; height: 100%; overflow: hidden } textarea { display: block; width: 100%; height: 40px; box-sizing: border-box }
#holder { position: absolute; inset: 40px 0 0 }</style><textarea id="formula"></textarea><div id="holder"></div>`;

/**
 * @param {'word'|'cell'|'slide'} type
 * @param {{bin: Uint8Array, media: object, kept?: object}} [file] a blank one when missing
 * @param {{language?: 'hi'|'en', phoneView?: boolean}} [options]
 */
export async function openEditor(type, file, { language = 'hi', phoneView = false } = {}) {
  const phone = await openPhone(`${PATH}?type=${type}`, { html: HTML });
  const { page } = phone;
  await page.evaluate(async ([type, bin, media, language, phoneView]) => {
    const { createEngine } = await import('/js/editor/engine.js');
    (await import('/js/strings.js')).setLanguage(language);
    window.engine = await createEngine({ type, holder: document.getElementById('holder'), formulaInput: document.getElementById('formula') });
    if (phoneView) window.engine.setPhoneView(true);
    const bytes = bin ? Uint8Array.fromBase64(bin) : new Uint8Array(await (await fetch(`/blank/${type}.bin`)).arrayBuffer());
    await window.engine.open(bytes, Object.fromEntries(Object.entries(media).map(([name, data]) => [name, Uint8Array.fromBase64(data)])));
  }, [type, file && base64(file.bin), Object.fromEntries(Object.entries(file?.media ?? {}).map(([name, data]) => [name, base64(data)])), language, phoneView]);

  const content = async () => {
    const { bin, media } = await page.evaluate(async () => ({
      bin: window.engine.bytes().toBase64(),
      media: Object.fromEntries(Object.entries(await window.engine.media()).map(([name, data]) => [name, data.toBase64()])),
    }));
    return { bin: bytes(bin), media: Object.fromEntries(Object.entries(media).map(([name, data]) => [name, bytes(data)])) };
  };
  return {
    ...phone,
    /** What would be saved: {bin, media}. */
    content,
    /** The same as a docx, xlsx or pptx. */
    async save() {
      const { bin, media } = await content();
      return fromEditor(await loadX2t(), bin, media, type, file?.kept);
    },
    /** All text of a document or of the current slide box. Selects everything. */
    text: () => page.evaluate(() => {
      window.engine.api.asc_EditSelectAll();
      return window.engine.api.asc_GetSelectedText().replace(/[\r\n]+$/, '');
    }),
    /** Where the caret is from left to right, by the engine: before the key Home, at once after it, and a little later. */
    placesAroundHome: () => page.evaluate(async () => {
      const place = () => window.engine.selection().box[0], before = place();
      document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { keyCode: 36, bubbles: true, cancelable: true }));
      const now = place();
      await new Promise((resolve) => setTimeout(resolve, 300));
      return [before, now, place()];
    }),
    addPicture: (picture = png(8, 6)) => page.evaluate((data) => window.engine.addPicture(new Blob([Uint8Array.fromBase64(data)], { type: 'image/png' })), base64(picture)),
    /** Where a picture of png() is on the screen: {left, top, right, bottom}, or null when it can't be seen. */
    picture: () => findPicture(page),
  };
}

const base64 = (data) => Buffer.from(data).toString('base64');
const bytes = (text) => new Uint8Array(Buffer.from(text, 'base64'));
