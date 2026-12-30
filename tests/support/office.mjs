// Reads Office files for the tests, independently of the app's own code.
import { strFromU8, unzipSync } from '../../web/js/vendor/fflate.js';

const unescape = (text) => text.replace(/&(lt|gt|quot|apos|amp|#(\d+)|#x([\da-f]+));/gi, (_, name, decimal, hex) =>
  decimal || hex ? String.fromCodePoint(decimal ? +decimal : parseInt(hex, 16)) : { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[name]);

export function unzip(bytes) {
  const parts = unzipSync(bytes);
  // The converter writes two spaces after the names of some elements.
  return { names: Object.keys(parts), bytes: (name) => parts[name], xml: (name) => strFromU8(parts[name]).replace(/<([\w:]+)\s+/g, '<$1 ') };
}

const textOf = (xml, run) => [...xml.matchAll(new RegExp(`<${run}(?: [^>]*)?>([^<]*)</${run}>`, 'g'))].map(([, text]) => unescape(text)).join('');
const texts = (xml, paragraph, run) => [...xml.matchAll(new RegExp(`<${paragraph}[ >].*?</${paragraph}>`, 'gs'))].map(([block]) => textOf(block, run));

/** The paragraphs of a docx, in order. */
export const wordText = (bytes) => texts(unzip(bytes).xml('word/document.xml'), 'w:p', 'w:t');

/**
 * What each paragraph of a docx is: its text, the English name of its style, and when it is in a list
 * the kind of its sign ('bullet', 'decimal' …), its level and the number of the list. `xml` is all of it.
 */
export function paragraphs(bytes) {
  const file = unzip(bytes);
  const value = (xml, tag) => xml?.match(new RegExp(`<w:${tag} [^>]*?w:val="([^"]*)"`))?.[1];
  const parts = (xml, tag, id) => Object.fromEntries([...xml.matchAll(new RegExp(`<w:${tag} [^>]*?w:${id}="([^"]*)".*?</w:${tag}>`, 'gs'))].map(([part, name]) => [name, part]));
  const styles = parts(file.xml('word/styles.xml'), 'style', 'styleId');
  const numbering = file.names.includes('word/numbering.xml') ? file.xml('word/numbering.xml') : '';
  const lists = parts(numbering, 'num', 'numId'), kinds = parts(numbering, 'abstractNum', 'abstractNumId');
  return [...file.xml('word/document.xml').matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([xml], i) => {
    const listId = value(xml, 'numId'), level = value(xml, 'ilvl');
    const kind = parts(kinds[value(lists[listId], 'abstractNumId')] ?? '', 'lvl', 'ilvl')[level];
    return { text: wordText(bytes)[i], style: value(styles[value(xml, 'pStyle')], 'name'), xml, ...(kind && { list: value(kind, 'numFmt'), level: Number(level), listId }) };
  });
}

/** The part of a text in a document or on a slide that a pattern like /<w:b\/>/ finds something for. */
export const textWith = (xml, pattern) => [...xml.matchAll(/<([aw]:r)(?: [^>]*)?>.*?<\/\1>/gs)]
  .filter(([run]) => pattern.test(run)).map(([run]) => textOf(run, '[aw]:t')).join('');

/** The texts in the cells of the first table of a document or a slide, row by row. */
export const tableText = (xml) => [...(xml.match(/<([aw]:tbl)>.*?<\/\1>/s)?.[0] ?? '').matchAll(/<([aw]:tr)[ >].*?<\/\1>/gs)]
  .map(([row]) => [...row.matchAll(/<([aw]:tc)[ >].*?<\/\1>/gs)].map(([cell]) => textOf(cell, '[aw]:t')));

/** The paragraphs of each slide of a pptx. */
export function slideText(bytes) {
  const file = unzip(bytes);
  const slides = file.names.filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name));
  return slides.sort((a, b) => parseInt(a.slice(16)) - parseInt(b.slice(16))).map((name) => texts(file.xml(name), 'a:p', 'a:t'));
}

/** The paragraphs of the shapes on the first sheet of an xlsx. */
export const sheetShapeText = (bytes) => texts(unzip(bytes).xml('xl/drawings/drawing1.xml'), 'a:p', 'a:t');

/** {address: value or "=formula"} for one sheet of an xlsx. */
export function cells(bytes, sheet = 1) {
  const file = unzip(bytes);
  const shared = file.names.includes('xl/sharedStrings.xml') ? texts(file.xml('xl/sharedStrings.xml'), 'si', 't') : [];
  const found = {};
  for (const [, attributes, content] of file.xml(`xl/worksheets/sheet${sheet}.xml`).matchAll(/<c ([^>]*[^/>])>(.*?)<\/c>/gs)) {
    const [, address] = attributes.match(/r="(\w+)"/), value = content.match(/<v>([^<]*)<\/v>/)?.[1];
    const formula = content.match(/<f[^>]*>([^<]*)<\/f>/)?.[1];
    if (formula) found[address] = `=${unescape(formula)}`;
    else if (/t="inlineStr"/.test(attributes)) found[address] = textOf(content, 't');
    else if (value !== undefined) found[address] = /t="s"/.test(attributes) ? shared[value] : Number(value);
  }
  return found;
}

export const pictures = (bytes) => unzip(bytes).names.filter((name) => /\/media\/.+\.(png|jpe?g|gif)$/.test(name));

/** What the parts of a file point to although it is not there. Word calls such a file damaged. */
export function missing(bytes) {
  const file = unzip(bytes);
  return file.names.filter((name) => name.endsWith('.rels')).flatMap((name) => {
    const folder = new URL(name.replace(/_rels\/[^/]*$/, ''), 'zip:///');
    return [...file.xml(name).matchAll(/<Relationship [^>]*>/g)].filter(([link]) => !link.includes('TargetMode="External"'))
      .map(([link]) => decodeURI(new URL(unescape(link.match(/Target="([^"]*)"/)[1]), folder).pathname.slice(1)))
      .filter((target) => !file.names.includes(target)).map((target) => `${name}: ${target}`);
  });
}

/** The drawings of Windows programs in a file, as text: {name: bytes}. */
export function drawings(bytes) {
  const file = unzip(bytes);
  return Object.fromEntries(file.names.filter((name) => /\/media\/.+\.(wmf|emf)$/.test(name)).sort().map((name) => [name, Buffer.from(file.bytes(name)).toString('hex')]));
}

/** The data of other programs in a file, "custom XML": {the number at the end of its id: text}. Two bytes a letter are read as one each. */
export function customData(bytes) {
  const file = unzip(bytes), found = {};
  for (const name of file.names) {
    const id = /^customXml\/itemProps\d+\.xml$/.test(name) && file.xml(name).match(/itemID="\{?[\w-]*?(\w{2})\}?"/)[1];
    if (id) found[id] = Buffer.from(file.bytes(name.replace('Props', '')) ?? '').toString('latin1');
  }
  return found;
}

/** How a cell of an xlsx looks: the code of its number format, and what the file says about its font, fill, border and place. */
export function cellLook(bytes, address, sheet = 1) {
  const file = unzip(bytes), styles = file.xml('xl/styles.xml');
  const items = (list, item) => styles.match(new RegExp(`<${list}[ >].*?</${list}>`, 's'))?.[0].match(new RegExp(`<${item}(?: [^>]*)?(?:(?<=/)>|>.*?</${item}>)`, 'gs')) ?? [];
  const number = (xml, name) => Number(xml?.match(new RegExp(` ${name}="(\\d+)"`))?.[1] ?? 0);
  const cell = file.xml(`xl/worksheets/sheet${sheet}.xml`).match(new RegExp(`<c r="${address}"[^>]*>`))?.[0];
  const look = items('cellXfs', 'xf')[number(cell, 's')], format = number(look, 'numFmtId');
  const code = items('numFmts', 'numFmt').find((xml) => number(xml, 'numFmtId') === format)?.match(/formatCode="([^"]*)"/)[1];
  return {
    font: items('fonts', 'font')[number(look, 'fontId')], fill: items('fills', 'fill')[number(look, 'fillId')], border: items('borders', 'border')[number(look, 'borderId')],
    align: look.match(/<alignment[^>]*>/)?.[0] ?? '', protection: look.match(/<protection[^>]*>/)?.[0] ?? '', format: code === undefined ? format : unescape(code),
  };
}
