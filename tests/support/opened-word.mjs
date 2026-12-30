// For the tests of documents that others have made. Each begins with a new phone.
import { rewrite } from '../../web/js/converter/zip.js';
import { button, fixture, openFile, openMenu, page, phone, ready, says } from './app.mjs';
import { unzip } from './office.mjs';

let name;
/**
 * Opens one of the fixtures, and one of the menus.
 * @param {Record<string, (xml: string) => string>} [changes]  of its parts, like {'word/document.xml': …}
 */
export async function open(file, menu, changes = {}) {
  name = file;
  await openFile('word', await phone.addFile(name, rewrite(fixture(name), (part) => changes[part])));
  await ready();
  if (menu) await openMenu(menu);
}
/** Saves without a question about something that is lost. @returns the parts of the file */
export async function saved() {
  if (await page.locator('#menu').isVisible()) await button('मेनू बंद करें').tap();
  await button('सेव').tap();
  await says('सेव है');
  return unzip((await phone.files())[name]);
}
/** Chooses the first place where this is written. */
export async function select(words) {
  await page.evaluate((words) => {
    const { Daftar, Asc: { editor } } = window;
    Daftar.find(editor, words, { matchCase: false, whole: false, replace: false }, 1, () => {});
    editor.asc_endFindText();
  }, words);
  await phone.wait(100);
}
/** Taps on some words. The second tap opens the popup. */
export async function tapOn(words, times = 2) {
  await select(words);
  const [left, top, right, bottom] = await page.evaluate(() => window.Daftar.selection(window.Asc.editor).box);
  const { x, y } = await page.locator('#holder').boundingBox();
  for (let i = 0; i < times; i++) {
    await page.touchscreen.tap(x + (left + right) / 2, y + (top + bottom) / 2);
    await phone.wait(700);
  }
}
/** A paragraph of a file, and what stands in the pPr of it: a style, or tags like <w:pageBreakBefore/>. */
export const paragraph = (text, style = '', more = '') => `<w:p>${style || more ? `<w:pPr>${style && `<w:pStyle w:val="${style}"/>`}${more}</w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** For open(): a file with this content and nothing else. */
export const body = (...content) => ({ 'word/document.xml': (xml) => xml.replace(/<w:body>.*(?=<w:sectPr)/s, () => `<w:body>${content.join('')}`) });
/** The name of a style of the saved file without its blanks: Heading1. */
const styleOf = (xml, id) => (id && xml('word/styles.xml').match(new RegExp(`w:styleId="${id}".*?<w:name\\s+w:val="([^"]*)"`, 's'))[1].replace(/ /g, '').replace(/^h/, 'H')) ?? '';
/** What is in the saved file, a paragraph after the other: its style and its text, with a blank for a tab. */
export const content = ({ xml }, part = 'document') => [...xml(`word/${part}.xml`).matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([one]) => [
  styleOf(xml, one.match(/<w:pStyle\s+w:val="([^"]*)"/)?.[1]), [...one.matchAll(/<w:(?:t|delText)(?:\s[^>]*)?>([^<]*)<|<w:tab\s*\/>/g)].map(([, text = ' ']) => text).join(''),
].filter(Boolean).join(' '));
/** The lines of an open list: [what is above, the name]. */
export const linesOf = (id) => page.locator(`#menu [data-tool^="${id}"]`).evaluateAll((all) => all.map(({ innerText }) => innerText.split(/\n+/)));
