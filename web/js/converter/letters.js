// A letter with fields becomes a file with the letters to all people of a list, each on pages of its own.
// What the letter has only once, its headers, notes, lists and bookmarks, every letter gets for itself.
import { ConvertError } from './error.js';
import { placeAt, startsOf } from './letter-fields.js';
import { fill, hasFields, templateOf } from './letter-template.js';
import { attributesOf, takeApart } from './xml.js';
import { changeEntries, readDirectory, unpack } from './zip.js';

const MAIN = 'word/document.xml', LINKS = 'word/_rels/document.xml.rels', TYPES = '[Content_Types].xml';
const HEAD = /<w:(header|footer)Reference\b[^>]*>/g, SECTION = /<w:sectPr\b[^>]*?(?:\/>|>[^]*?<\/w:sectPr>)/g;

/**
 * @param {Uint8Array} bytes  the letter: a docx that this app has written
 * @param {import('./letter-fields.js').Receiver[]} people
 * @param {boolean} isOneEach  every person begins on a new page. Otherwise all come one after the other, as in a list of them
 * @returns {{bytes: Uint8Array, count: number}} count: of the letters. A page of labels, with several people on it, is one
 */
export function lettersOf(bytes, people, { isOneEach }) {
  const file = openFile(bytes);
  const [before, inside, after] = file.read(MAIN).split(/(?<=<w:body>)([^]*)(?=<\/w:body>)/);
  const { pieces, section } = bodyOf(inside), isParted = isOneEach && Boolean(section), whole = pieces.join('');
  const middle = templateOf(isParted ? withSection(pieces, section) : whole), last = templateOf(whole + section);
  const starts = startsOf(people, (place) => fill(middle, place));
  if (!starts.length) throw new ConvertError('nobody', 'no letter is left');

  const own = [sections, heads, notes, lists, charts, names].map((make) => make(file, whole + section, isParted));
  const letters = starts.map((start, number) => {
    const write = (template) => fill(template, placeAt(people, start));
    return own.reduce((text, dress) => dress.letter(text, number, write), write(number === starts.length - 1 ? last : middle));
  });
  for (const { finish } of own) finish?.();
  file.write(MAIN, before + letters.join('') + after);
  withoutTraces(file);
  return { bytes: file.bytes(), count: letters.length };
}

// ---- the file ----

function openFile(bytes) {
  const entries = readDirectory(bytes), changed = new Map();
  const file = {
    has: (name) => changed.has(name) || entries.some((entry) => entry.name === name),
    read: (name) => changed.get(name) ?? new TextDecoder().decode(unpack(bytes, entries.find((entry) => entry.name === name))),
    write: (name, content) => changed.set(name, content),
    /** The part that the document knows by an id. */
    partOf(id) {
      const { Target } = attributesOf(file.read(LINKS).match(new RegExp(`<Relationship\\b[^>]*\\sId="${id}"[^>]*>`))[0]);
      return Target.startsWith('/') ? Target.slice(1) : `word/${Target}`;
    },
    /** Another part like the one with an id, with pictures and links as that one has them. @returns {string} its id */
    add(id, ending, content) {
      const name = file.partOf(id), copy = name.replace(/\.xml$/, `_${ending}.xml`), linksOf = (part) => part.replace(/[^/]*$/, '_rels/$&.rels');
      file.write(copy, content);
      if (file.has(linksOf(name))) file.write(linksOf(copy), file.read(linksOf(name)));
      const types = file.read(TYPES), [like] = types.match(new RegExp(`<Override\\b[^>]*PartName="/${name}"[^>]*>`));
      file.write(TYPES, types.replace('</Types>', `${like.replace(name, copy)}</Types>`));
      const links = file.read(LINKS), { Type } = attributesOf(links.match(new RegExp(`<Relationship\\b[^>]*\\sId="${id}"[^>]*>`))[0]), own = `${id}_${ending}`;
      file.write(LINKS, links.replace('</Relationships>', `<Relationship Id="${own}" Type="${Type}" Target="${copy.replace(/^word\//, '')}"/></Relationships>`));
      return own;
    },
    bytes: () => changeEntries(bytes, Object.fromEntries(Array.from(changed, ([name, content]) => [name, new TextEncoder().encode(content)]))),
  };
  return file;
}

const withoutComments = (xml) => xml.replace(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*>/g, '').replace(/<w:sectPrChange\b[^]*?<\/w:sectPrChange>/g, '');

/** What was said about the letter is not for those who get it, and the letters need no list any more. */
function withoutTraces(file) {
  for (const name of ['word/comments.xml', 'word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml', 'word/commentsDocument.xml']) {
    if (!file.has(name)) continue;
    const { start, end } = takeApart(file.read(name));
    file.write(name, start + end);
  }
  const settings = 'word/settings.xml';
  if (file.has(settings)) file.write(settings, file.read(settings).replace(/<w:mailMerge>[^]*?<\/w:mailMerge>/, ''));
}

// ---- the body and its sections ----

/** What stands in the body, piece by piece, and how its last pages look. */
function bodyOf(inside) {
  const pieces = takeApart(`<w:body>${withoutComments(inside)}</w:body>`).children.map(({ xml }) => xml);
  const section = /^<w:sectPr\b/.test(pieces.at(-1)) ? pieces.pop() : '';
  return { pieces, section };
}

/** All of it, with the look of the last pages in the last paragraph: where a section ends in the middle of a file. */
function withSection(pieces, section) {
  const last = pieces.at(-1) ?? '';
  if (!/^<w:p[\s/>]/.test(last) || last.includes('<w:sectPr')) return `${pieces.join('')}<w:p><w:pPr>${section}</w:pPr></w:p>`;
  const [, start, empty, look = '', rest = '</w:p>'] = last.match(/^<w:p(\s[^>]*?)?(?:(\/>)$|>(<w:pPr>[^]*?<\/w:pPr>|<w:pPr\/>)?([^]*)$)/);
  const inner = empty ? '' : look.replace(/^<w:pPr\/?>|<\/w:pPr>$/g, ''), [, looks, change = ''] = inner.match(/^([^]*?)(<w:pPrChange\b[^]*)?$/);
  return `${pieces.slice(0, -1).join('')}<w:p${start ?? ''}><w:pPr>${looks}${section}${change}</w:pPr>${rest}`;
}

const BEFORE_NUMBERS = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType'];

/** Each letter begins on a new page, which has the number 1, and without the headers of the letter before. */
function sections(file, body, isParted) {
  const all = body.match(SECTION) ?? [], empty = new Map();
  const headsOf = (section) => Array.from(section.matchAll(HEAD), ([tag, kind]) => ({ tag, kind, type: attributesOf(tag)['w:type'], id: attributesOf(tag)['r:id'] }));
  const first = all.length ? headsOf(all[0]) : [], later = all.slice(1).flatMap(headsOf);
  const missing = later.filter((one, i) => [...first, ...later.slice(0, i)].every(({ kind, type }) => kind !== one.kind || type !== one.type));

  function withNumbers(section) {
    const parted = section.replace(/<w:type w:val="(?:continuous|nextColumn)"\s*\/>/, '');
    if (/<w:pgNumType\b[^>]*w:start=/.test(parted)) return parted;
    if (parted.includes('<w:pgNumType')) return parted.replace('<w:pgNumType', '<w:pgNumType w:start="1"');
    const { start, children, end } = takeApart(parted), at = children.findLastIndex(({ name }) => BEFORE_NUMBERS.includes(name)) + 1, xml = children.map((child) => child.xml);
    return start + xml.slice(0, at).join('') + '<w:pgNumType w:start="1"/>' + xml.slice(at).join('') + end;
  }
  function withEmptyHeads(section) {
    const references = missing.map(({ kind, type, id }) => {
      if (!empty.has(kind)) empty.set(kind, file.add(id, 'empty', file.read(file.partOf(id)).replace(/(<w:(hdr|ftr)\b[^>]*>)[^]*$/, '$1<w:p/></w:$2>')));
      return `<w:${kind}Reference w:type="${type}" r:id="${empty.get(kind)}"/>`;
    });
    return section.replace(/^<w:sectPr\b[^>]*>/, (start) => start + references.join(''));
  }
  return {
    letter(text, number) {
      let isFirst = isParted;
      return text.replace(SECTION, (section) => {
        if (!isFirst) return section;
        isFirst = false;
        return withNumbers(number ? withEmptyHeads(section) : section);
      });
    },
  };
}

// ---- what each letter has for itself ----

function heads(file, body) {
  const ids = [...new Set(Array.from(body.matchAll(HEAD), ([tag]) => attributesOf(tag)['r:id']))];
  const own = ids.map((id) => ({ id, template: templateOf(withoutComments(file.read(file.partOf(id)))) })).filter(({ template }) => hasFields(template));
  const first = [];
  return {
    letter(text, number, write) {
      return own.reduce((result, { id, template }) => {
        const content = write(template);
        if (number) return result.replaceAll(`r:id="${id}"`, `r:id="${file.add(id, number + 1, content)}"`);
        first.push([file.partOf(id), content]); // later: the others are made after its likeness
        return result;
      }, text);
    },
    finish() { for (const [name, content] of first) file.write(name, content); },
  };
}

function notes(file, body) {
  const kinds = [['footnote', 'word/footnotes.xml'], ['endnote', 'word/endnotes.xml']].flatMap(([kind, name]) => {
    const references = new RegExp(`(<w:${kind}Reference\\b[^>]*?w:id=")(-?\\d+)"`, 'g'), used = [...new Set(Array.from(body.matchAll(references), ([, , id]) => id))];
    if (!used.length || !file.has(name)) return [];
    const { start, children, end } = takeApart(withoutComments(file.read(name))), all = new Map(children.map(({ xml }) => [attributesOf(xml)['w:id'], xml]));
    return [{ name, references, start, end, all, templates: used.map((id) => [id, templateOf(all.get(id) ?? '')]), next: Math.max(...Array.from(all.keys(), Number)) + 1 }];
  });
  return {
    letter: (text, number, write) => kinds.reduce((result, { references, all, templates, next }) => {
      const mine = new Map(templates.map(([id], i) => [id, number ? String(next + (number - 1) * templates.length + i) : id]));
      for (const [id, template] of templates) all.set(mine.get(id), write(template).replace(/\bw:id="-?\d+"/, `w:id="${mine.get(id)}"`));
      return result.replace(references, (_, start, id) => `${start}${mine.get(id)}"`);
    }, text),
    finish() { for (const { name, start, all, end } of kinds) file.write(name, start + [...all.values()].join('') + end); },
  };
}

/** A list begins anew in each letter. */
function lists(file, body) {
  const name = 'word/numbering.xml', used = [...new Set(Array.from(body.matchAll(/<w:numId w:val="(\d+)"/g), ([, id]) => id))];
  if (!file.has(name) || !used.length) return { letter: (text) => text };
  const numbering = file.read(name), { children } = takeApart(numbering), valueOf = (xml, tag) => xml?.match(new RegExp(`<w:${tag} [^>]*?w:val="([^"]*)"`))?.[1];
  const levelsOf = (xml, kind) => new Map(takeApart(xml).children.filter((child) => child.name === kind).map((child) => [attributesOf(child.xml)['w:ilvl'], child.xml]));
  const own = children.filter(({ name: kind, xml }) => kind === 'num' && used.includes(attributesOf(xml)['w:numId'])).flatMap(({ xml }) => {
    const id = attributesOf(xml)['w:numId'], base = valueOf(xml, 'abstractNumId');
    const levels = levelsOf(children.find((child) => child.name === 'abstractNum' && attributesOf(child.xml)['w:abstractNumId'] === base)?.xml ?? '<a/>', 'lvl'), changes = levelsOf(xml, 'lvlOverride');
    if ([...levels.values(), ...changes.values()].every((level) => [undefined, 'bullet', 'none'].includes(valueOf(level, 'numFmt')))) return [];
    const starts = [...new Set([...levels.keys(), ...changes.keys()])].sort().map((level) => {
      const change = changes.get(level) ?? `<w:lvlOverride w:ilvl="${level}"></w:lvlOverride>`;
      if (change.includes('<w:startOverride')) return change;
      return change.replace(/^<[^>]*>/, (start) => `${start}<w:startOverride w:val="${valueOf(change, 'start') ?? valueOf(levels.get(level), 'start') ?? 1}"/>`);
    });
    return [{ id, xml: `<w:abstractNumId w:val="${base}"/>${starts.join('')}` }];
  });
  const next = Math.max(...children.filter(({ name: kind }) => kind === 'num').map(({ xml }) => Number(attributesOf(xml)['w:numId']))) + 1, added = [];
  return {
    letter(text, number) {
      if (!number) return text;
      const mine = new Map(own.map(({ id }, i) => [id, next + (number - 1) * own.length + i]));
      for (const { id, xml } of own) added.push(`<w:num w:numId="${mine.get(id)}">${xml}</w:num>`);
      return text.replace(/(<w:numId w:val=")(\d+)"/g, (all, start, id) => (mine.has(id) ? `${start}${mine.get(id)}"` : all));
    },
    finish() { file.write(name, numbering.replace(/(?=<w:numIdMacAtCleanup\b|<\/w:numbering>)/, added.join(''))); },
  };
}

/** A chart belongs to one place in a document only, for it can be changed there. */
const charts = (file) => ({
  letter: (text, number) => (number ? text.replace(/(<c:chart\b[^>]*?\br:id=")([^"]*)"/g, (_, start, id) => `${start}${file.add(id, number + 1, file.read(file.partOf(id)))}"`) : text),
});

/** Bookmarks, pictures and the like must not be there twice under one name or number. */
function names(file, body) {
  const places = [...new Set(Array.from(body.matchAll(/<w:bookmarkStart\b[^>]*?w:name="([^"]*)"/g), ([, name]) => name))].sort((a, b) => b.length - a.length);
  const any = places.map((name) => name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|');
  const mostOf = (pattern) => Math.max(0, ...Array.from(body.matchAll(pattern), ([, id]) => Number(id))) + 1;
  const numbers = mostOf(/\bw:id="(\d+)"/g), drawings = mostOf(/<wp:docPr\b[^>]*?\bid="(\d+)"/g);
  return {
    letter(text, number) {
      if (!number) return text;
      const own = (name) => `${name.slice(0, 39 - String(number).length)}_${number}`; // Word takes no more than 40 letters
      const result = text.replace(/ w14:(?:paraId|textId)="[^"]*"/g, '').replace(/<w:id w:val="-?\d+"\s*\/>/g, '')
        .replace(/(<w:(?!footnoteReference|endnoteReference)\w+\b[^>]*?\bw:id=")(\d+)"/g, (_, start, id) => `${start}${Number(id) + number * numbers}"`)
        .replace(/(<wp:docPr\b[^>]*?\bid=")(\d+)"/g, (_, start, id) => `${start}${Number(id) + number * drawings}"`);
      if (!any) return result;
      return result.replace(new RegExp(`(<w:bookmarkStart\\b[^>]*?w:name="|\\bw:anchor=")(${any})"`, 'g'), (_, start, name) => `${start}${own(name)}"`)
        .replace(/(<w:instrText\b[^>]*>|\bw:instr=")([^<"]*)/g, (_, start, code) => start + code.replace(new RegExp(`(?<![\\p{L}\\p{M}\\p{N}_])(${any})(?![\\p{L}\\p{M}\\p{N}_])`, 'gu'), own));
    },
  };
}
