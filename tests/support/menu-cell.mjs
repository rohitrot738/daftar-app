// For the tests of the large menus of a sheet. What a menu did is read from the saved file.
import { FILE, button, openMenu, page, phone, save } from './app.mjs';
export { choosePhoto } from './app.mjs';
import { isOff, isOn, pick, undo } from './menu-word.mjs';
import { cellLook, cells, unzip } from './office.mjs';

/** Chooses cells, like 'A1:B3'. */
export const choose = async (range) => { await page.evaluate((range) => window.Asc.editor.asc_findCell(range), range); await phone.wait(150); };
export const chosen = () => page.evaluate(() => window.Asc.editor.asc_getActiveRangeStr(window.Asc.referenceType.R).replaceAll('$', ''));
/** The new file as it was at first, then these values as somebody types them, A1 chosen, and one of the menus open. */
export async function write(menu, values = {}) {
  if (await page.locator('#menu').isVisible()) await button('मेनू बंद करें').tap();
  await page.evaluate(() => {
    const { editor: api } = window.Asc;
    api.asc_closeCellEditor(true);
    while (api.asc_getCanUndo()) api.asc_Undo();
  });
  await fillIn(values);
  await choose('A1');
  if (menu) await openMenu(menu);
}
/** What stands there comes from the clipboard, which is faster than typing. */
export async function fillIn(values) {
  for (const [cell, value] of Object.entries(values)) {
    await page.evaluate(([cell, value]) => {
      const { editor: api } = window.Asc;
      api.asc_findCell(cell);
      return window.Daftar.paste(api, value);
    }, [cell, value]);
  }
  await phone.wait(100);
}
export { isOff, isOn, pick, undo };
export const file = async () => { await save('cell'); return (await phone.files())[FILE.cell]; };
/** A part of the saved file, like 'styles' or 'worksheets/sheet1'. */
export const saved = async (part = 'worksheets/sheet1') => unzip(await file()).xml(`xl/${part}.xml`);
/** {address: value or "=formula"} */
export const inFile = async (sheet) => cells(await file(), sheet);
/** {font, fill, border, format …} of a cell in the saved file. */
export const look = async (cell) => cellLook(await file(), cell);
/**
 * The drawings of the first sheet in the saved file, from the lowest to the uppermost: {xml, kind, preset, name, from, to, width, height, goesWith, isLocked, prints}.
 * from, to: [column, row] of the corners, counted from 0. width, height: in mm
 */
export async function drawn(bytes) {
  const zip = unzip(bytes ?? await file()), name = zip.names.find((name) => /^xl\/drawings\/drawing\d+\.xml$/.test(name));
  if (!name) return [];
  return [...zip.xml(name).matchAll(/<xdr:(twoCell|oneCell|absolute)Anchor([^>]*)>(.*?)<\/xdr:\1Anchor>/gs)].map(([, how, tag, xml]) => {
    const corner = (which) => { const part = xml.match(new RegExp(`<xdr:${which}>(.*?)</xdr:${which}>`, 's'))?.[1]; return part && ['col', 'row'].map((what) => Number(part.match(new RegExp(`<xdr:${what}>(\\d+)`))[1])); };
    const [, cx, cy] = xml.match(/<a:ext cx="(\d+)" cy="(\d+)"/) ?? xml.match(/<xdr:ext cx="(\d+)" cy="(\d+)"/) ?? [];
    const client = xml.match(/<xdr:clientData[^>]*>/)[0];
    return {
      xml, kind: xml.match(/<xdr:(grpSp|sp|pic|graphicFrame|cxnSp)>/)?.[1], preset: xml.match(/prst="(\w+)"/)?.[1], from: corner('from'), to: corner('to'), width: cx / 36000, height: cy / 36000,
      goesWith: tag.match(/editAs="(\w+)"/)?.[1] ?? how, isLocked: !/fLocksWithSheet="(0|false)"/.test(client), prints: !/fPrintsWithSheet="(0|false)"/.test(client),
    };
  });
}
/** The links of the first sheet in the saved file: {cells, address, place, tip}. */
export async function links() {
  const { xml } = unzip(await file()), attribute = (tag, name) => tag?.match(new RegExp(`\\s${name}="([^"]*)"`))?.[1];
  const targets = () => xml('xl/worksheets/_rels/sheet1.xml.rels');
  return [...xml('xl/worksheets/sheet1.xml').matchAll(/<hyperlink\s[^>]*>/g)].map(([tag]) => {
    const id = attribute(tag, 'r:id');
    return { cells: attribute(tag, 'ref'), address: id && attribute(targets().match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`))[0], 'Target'), place: attribute(tag, 'location'), tip: attribute(tag, 'tooltip') };
  });
}
/** The middle of a cell on the screen. */
export async function cellAt(cell) {
  await choose(cell);
  return page.evaluate(() => {
    const { box: [left, top, right, bottom] } = window.Daftar.selection(window.Asc.editor), { x, y } = document.querySelector('#holder').getBoundingClientRect();
    return [x + (left + right) / 2, y + (top + bottom) / 2];
  });
}
/** Where a cell is on the screen, in px: [left, top, right, bottom]. @param {number} column, row  from 0. It must be in sight */
export const boxOf = (column, row) => page.evaluate(([column, row]) => {
  const view = inside.Asc.editor.wb.getWorksheet(), { x, y } = document.querySelector('#holder').getBoundingClientRect(), PX = 96 / 72;
  return [x + view.getCellLeft(column, 1) * PX, y + view.getCellTop(row, 1) * PX, x + view.getCellLeft(column + 1, 1) * PX, y + view.getCellTop(row + 1, 1) * PX];
}, [column, row]);
/**
 * Where a button of a slicer is on the screen: its middle. slicer, button: counted from 0. button -1: its title.
 * Not worked out by the engine's function: the compiler leaves out what a function is given and does not use, so a call from here means something else.
 */
export const buttonOf = (slicer, button) => page.evaluate(([slicer, button]) => {
  const view = inside.Asc.editor.wb.getWorksheet(), one = view.objectRender.controller.getDrawingArray()[slicer], place = one.buttonsContainer.buttons[button];
  const { x, y } = document.querySelector('#holder').getBoundingClientRect(), PT = 96 / 72, MM = 96 / 25.4;
  const [left, top] = button < 0 ? [8, 3] : [place.x + place.extX / 2, place.y + place.extY / 2];
  return [x + view.getCellLeft(0, 1) * PT + (one.x + left) * MM, y + view.getCellTop(0, 1) * PT + (one.y + top) * MM];
}, [slicer, button]);
/** The finger taps the first cell and pulls the handle to the last one. Both are [column, row], from 0. */
export async function pull([column, row], [toColumn, toRow]) {
  const [left, top, right, bottom] = await boxOf(column, row), [, , farRight, farBottom] = await boxOf(toColumn, toRow);
  await page.touchscreen.tap((left + right) / 2, (top + bottom) / 2);
  await phone.wait(200);
  const to = [farRight - 20, farBottom - 8];
  await phone.drag([[right, bottom]], [[right, bottom + 20]], [to], [to], 200);
  await phone.wait(200);
}
