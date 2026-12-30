// For the tests of the large menus of a presentation. What a menu did is read from the saved file.
import { FILE, button, isAnother, openMenu, page, phone, saveFile, start, startNew } from './app.mjs';
import { attribute, isOff, isOn, near, number, pick, undo } from './menu-word.mjs';
import { unzip } from './office.mjs';
import { takeApart } from '../../web/js/converter/xml.js';

/** The new file as it was at first, with this title if there is one, and one of the menus open. */
export async function write(menu, title) {
  if (isAnother) {
    await page.goto('/');
    await startNew('slide');
  }
  if (await page.locator('#menu').isVisible()) await button('मेनू बंद करें').tap();
  await page.evaluate(() => { const { editor: api } = window.Asc; while (api.asc_getCanUndo()) api.Undo(); api.goToPage(0); });
  await phone.wait(100);
  if (title) {
    await start.slide();
    await phone.wait();
    await phone.type(title);
  }
  if (menu) await openMenu(menu);
}
/** Where a finger puts the caret into the large box of a slide with a title and a text. */
export async function inBody() {
  const { x, y, width, height } = await page.locator('#id_main_view').boundingBox();
  return [x + width / 2 - 60, y + height / 2 - 40];
}
/** A second slide with these paragraphs in its text, and the caret behind them. No menu is open. */
export async function writeBody(...lines) {
  await write();
  await page.evaluate(() => window.Asc.editor.AddSlide(1));
  await phone.wait(200);
  await phone.tap(...await inBody());
  await phone.wait(700);
  await phone.tap(...await inBody());
  await phone.wait(300);
  for (const [i, line] of lines.entries()) {
    if (i) await page.keyboard.press('Enter');
    await phone.type(line);
  }
}
export { attribute, isOff, isOn, near, number, pick, undo };
/** What the file has now. When a test has begun a new one, that has a number in its name. */
export async function file() {
  await saveFile();
  return Object.entries(await phone.files()).findLast(([name]) => name.startsWith(FILE.slide.replace('.pptx', '')))[1];
}
/** A part of the saved file, like 'presentation' or 'slides/slide1'. */
export const saved = async (part = 'slides/slide1') => unzip(await file()).xml(`ppt/${part}.xml`);
/** The slides of a file in their order: {xml, layout, notes}. layout: the name of its layout. notes: the xml of what is said to it, or null */
export function slidesOf(bytes) {
  const { names, xml } = unzip(bytes), targets = (part) => {
    const name = `ppt/${part.replace(/[^/]*$/, '_rels/$&')}.xml.rels`;
    return names.includes(name) ? [...xml(name).matchAll(/<Relationship\s[^>]*>/g)].map(([tag]) => ({ id: tag.match(/\sId="([^"]*)"/)[1], kind: tag.match(/\sType="[^"]*\/([^"/]*)"/)[1], target: tag.match(/\sTarget="([^"]*)"/)[1] })) : [];
  };
  const parts = Object.fromEntries(targets('presentation').map(({ id, target }) => [id, target.replace(/^\/ppt\/|\.xml$/g, '')]));
  return [...xml('ppt/presentation.xml').matchAll(/<p:sldId\s[^>]*r:id="([^"]*)"/g)].map(([, id]) => {
    const its = targets(parts[id]), of = (kind) => { const one = its.find((link) => link.kind === kind); return one ? xml(`ppt/${one.target.replace('../', '')}`) : null; };
    return { xml: xml(`ppt/${parts[id]}.xml`), layout: of('slideLayout').match(/<p:cSld name="([^"]*)"/)?.[1], notes: of('notesSlide') };
  });
}
export const slides = async () => slidesOf(await file());

const MM = 36000; // the file counts in smaller parts
/**
 * What lies on a slide, from the lowest: {kind, name, isHidden, x, y, width, height, angle, preset, xml}, lengths in mm.
 * kind: like 'sp', 'pic', 'grpSp', 'cxnSp' or 'graphicFrame'
 */
export function drawingsOn(xml) {
  return takeApart(xml.match(/<p:spTree>.*<\/p:spTree>/s)[0]).children.filter(({ name }) => !['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(name)).map(({ name, xml }) => {
    const names = xml.match(/<p:cNvPr[^>]*>/)[0], place = xml.match(/<(?:a|p):xfrm.*?<\/(?:a|p):xfrm>/s)?.[0] ?? '', mm = (tag, key) => Number(attribute(place, tag, key)) / MM;
    return {
      kind: name, name: attribute(names, 'p:cNvPr', 'name'), isHidden: attribute(names, 'p:cNvPr', 'hidden') === '1', preset: attribute(xml, 'a:prstGeom', 'prst'), xml,
      ...(place && { x: mm('a:off', 'x'), y: mm('a:off', 'y'), width: mm('a:ext', 'cx'), height: mm('a:ext', 'cy'), angle: Number(place.match(/\srot="(-?\d+)"/)?.[1] ?? 0) / 60000 }),
    };
  });
}
export const drawn = async (part) => drawingsOn(await saved(part));
/** An empty slide behind the first one, and it is open. No menu is. */
export async function emptySlide() {
  await write();
  await page.evaluate(() => window.Asc.editor.AddSlide(6));
  await phone.wait(200);
}
