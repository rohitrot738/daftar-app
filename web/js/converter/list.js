// The tables of a file as lists: every sheet of a workbook that can be seen, or the first table of a document.
import { attributesOf, takeApart } from './xml.js';
import { readDirectory, unpack } from './zip.js';

const SIGNS = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const plain = (xml) => xml.replace(/&(?:#(\d+)|#x([\da-f]+)|(\w+));/gi, (all, decimal, hex, name) => (name ? SIGNS[name] ?? all : String.fromCodePoint(decimal ? Number(decimal) : parseInt(hex, 16))));

/** The pieces of XML with a name, whatever stands before it. Not for pieces that hold others of the same name. */
const pieces = (xml, name) => Array.from(xml.matchAll(new RegExp(`<((?:\\w+:)?${name})(?=[\\s/>])[^>]*?(?:/>|>([^]*?)</\\1>)`, 'g')), ([all, , content = '']) => ({ attributes: attributesOf(all), content }));
const textIn = (xml) => pieces(xml.replace(/<((?:\w+:)?rPh)\b[^]*?<\/\1>/g, ''), 't').map(({ content }) => plain(content)).join('');

/**
 * @param {Uint8Array} bytes  a docx or an xlsx
 * @returns {{name: string, rows: (string|{value: number, code: string|number})[][]}[]}
 *   code: how the sheet shows the number, as Excel writes it. A number: one of the ways that Excel has a number for
 */
export function sheetsOf(bytes) {
  const entries = new Map(readDirectory(bytes).map((entry) => [entry.name, entry]));
  const read = (name) => (entries.has(name) ? new TextDecoder().decode(unpack(bytes, entries.get(name))) : '');
  if (entries.has('word/document.xml')) return tableOf(read('word/document.xml'));
  const main = pieces(read('_rels/.rels'), 'Relationship').find(({ attributes }) => attributes.Type.endsWith('/officeDocument')).attributes.Target.replace(/^\//, '');
  const [, folder, file] = main.match(/^(.*\/)?([^/]*)$/);
  const links = pieces(read(`${folder ?? ''}_rels/${file}.rels`), 'Relationship').map(({ attributes }) => attributes);
  const place = ({ Target }) => (Target.startsWith('/') ? Target.slice(1) : `${folder ?? ''}${Target}`);
  const part = (kind) => read(place(links.find(({ Type }) => Type.endsWith(`/${kind}`)) ?? { Target: '' }));

  const workbook = read(main), texts = pieces(part('sharedStrings'), 'si').map(({ content }) => textIn(content)), codes = codesOf(part('styles'));
  const isFrom1904 = /^(1|true)$/.test(pieces(workbook, 'workbookPr')[0]?.attributes.date1904);
  return pieces(workbook, 'sheet').filter(({ attributes }) => !['hidden', 'veryHidden'].includes(attributes.state)).flatMap(({ attributes }) => {
    const id = Object.entries(attributes).find(([name]) => name.endsWith(':id'))?.[1], link = links.find(({ Id }) => Id === id);
    if (!link?.Type.endsWith('/worksheet')) return []; // a sheet that is a chart
    return [{ name: plain(attributes.name), rows: rowsOf(read(place(link)), texts, codes, isFrom1904) }];
  });
}

/** How the cells show their numbers, in the order in which they name it. */
function codesOf(styles) {
  const own = new Map(pieces(styles, 'numFmt').map(({ attributes }) => [Number(attributes.numFmtId), plain(attributes.formatCode ?? '')]));
  const looks = pieces(styles, 'cellXfs')[0]?.content ?? '';
  return Array.from(looks.matchAll(/<(?:\w+:)?xf\b[^>]*>/g), ([look]) => Number(attributesOf(look).numFmtId ?? 0)).map((id) => own.get(id) ?? id);
}

const isDate = (code) => (typeof code === 'number' ? (code >= 14 && code <= 22) || (code >= 27 && code <= 36) || (code >= 45 && code <= 47) || (code >= 50 && code <= 58)
  : code !== 'General' && /[dmyhs]/i.test(code.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '')));
const DAYS_TO_1904 = 1462;

function columnOf(address) {
  let column = 0;
  for (const letter of address.match(/^[A-Z]+/)[0]) column = column * 26 + letter.charCodeAt(0) - 64;
  return column - 1;
}

function rowsOf(sheet, texts, codes, isFrom1904) {
  const rows = [];
  for (const { attributes: { r: number = rows.length + 1 }, content } of pieces(sheet, 'row')) {
    while (rows.length < number - 1) rows.push([]);
    const row = [];
    for (const { attributes, content: inside } of pieces(content, 'c')) {
      const cell = cellOf(attributes, inside, texts, codes, isFrom1904);
      if (cell === '') {
        if (!attributes.r) row.push('');
        continue;
      }
      if (attributes.r) for (const column = columnOf(attributes.r); row.length < column;) row.push('');
      row.push(cell);
    }
    while (row.at(-1) === '') row.pop();
    rows.push(row);
  }
  return rows;
}

function cellOf({ t: kind = 'n', s: look = 0 }, inside, texts, codes, isFrom1904) {
  if (kind === 'inlineStr') return textIn(inside);
  const value = plain(pieces(inside, 'v')[0]?.content ?? '');
  if (value === '') return '';
  switch (kind) {
    case 's': return texts[value] ?? '';
    case 'b': return value === '1' ? 'TRUE' : 'FALSE';
    case 'n': {
      const code = codes[look] ?? 0;
      return { value: Number(value) + (isFrom1904 && isDate(code) ? DAYS_TO_1904 : 0), code };
    }
    default: return value;
  }
}

function tableOf(document) {
  const inner = (xml, name) => takeApart(xml)?.children.filter((child) => child.name === name).map(({ xml: child }) => child) ?? [];
  const start = document.search(/<(?:\w+:)?tbl>|<(?:\w+:)?tbl\s/);
  if (start < 0) return [];
  const textOf = (paragraph) => Array.from(paragraph.matchAll(/<(?:\w+:)?(t|tab|br)(?=[\s/>])[^>]*?(?:\/>|>([^]*?)<\/(?:\w+:)?t>)/g), ([, name, text = '']) => ({ t: plain(text), tab: '\t', br: '\n' })[name]).join('');
  const rows = inner(document.slice(start), 'tr').map((row) => inner(row, 'tc').map((cell) => inner(cell, 'p').map(textOf).join('\n')));
  return [{ name: '', rows }];
}
