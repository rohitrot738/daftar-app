// The menu "table" of a presentation: like that of a document, but a table there is a thing on a slide, with a size and a
// place of its own, and its cells can be filled like shapes.
import { t } from '../../strings.js';
import { createLooks } from '../looks.js';
import { fillName, fillParts } from './fill-parts.js';
import { DASHES } from './line-parts.js';
import { sizeParts } from './small-parts.js';
import { tableParts } from './table-parts.js';

// The names of PowerPoint's designs, and what they are called here.
const FAMILIES = { 'No Style, No Grid': 'bare', 'No Style, Table Grid': 'net', 'Themed Style': 'themed', 'Light Style': 'pale', 'Medium Style': 'middle', 'Dark Style': 'dark' };
const GROUPS = { usual: ['bare', 'net', 'themed'], pale: ['pale'], middle: ['middle'], dark: ['dark'], own: [undefined] };
/** @returns {{family: string|undefined, name: string}} */
function styleOf(name) {
  const [, base, number, accent, other] = name.match(/^(.+?)(?: (\d))?(?: - Accent (\d)(?:\/Accent (\d))?)?$/) ?? [], family = FAMILIES[base];
  if (!family) return { name };
  const plain = t(`tableStyle.${family}`, { number: number ?? '' }).trim();
  return { family, name: other ? t('tableStyle.accents', { name: plain, number: accent, other }) : accent ? t('tableStyle.accent', { name: plain, number: accent }) : plain };
}

/**
 * @param {(() => object|null) & {change: Function}} table  what followTable() gives
 * @param {object} text  the tools of pageText()
 * @param {() => Promise<Blob|undefined>} choosePicture
 * @returns {object[]} groups
 */
export function slideTableGroups(engine, table, text, choosePicture) {
  const { readFill, toFill } = createLooks(engine);
  const its = tableParts(engine, table, text, { groups: GROUPS, styleOf, kinds: DASHES });
  const fill = () => readFill(table()?.fill);
  const address = async () => { const picture = await choosePicture(); return picture && engine.pictureAddress(picture); };
  const cellFill = {
    id: 'cellFill', value: () => (table().fill ? fillName(fill()) : t('part.mixed')), follows: () => fill().kind,
    page: () => fillParts(['none', 'colour', 'gradient', 'pattern', 'picture'], fill, (fill) => table.change({ fill: toFill(fill) }), engine, address),
  };
  return [
    { id: 'cells', parts: [its.choose, its.add, its.remove(), its.merge, its.split] },
    { id: 'tableLook', parts: [its.style, ...its.looks, ...its.shade, cellFill, its.borders] },
    { id: 'tableSize', parts: [its.columnWidth, its.rowHeight, ...its.even, ...sizeParts(table)] },
    { id: 'cellText', parts: [...its.placeOfText, its.margins()] },
  ];
}
