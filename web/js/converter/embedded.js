// Other files inside a file, like a sheet of Excel on a slide. x2t would take the documents and sheets among them apart and write
// them anew, with less in them, and make a docx of a doc. So it gets a stand-in for each, and the files themselves go past it:
// in the media of the open file each has the name of the picture that shows it, like image3.bin beside image3.png.
import { attributesOf } from './xml.js';
import { changeEntries, readDirectory, renameEntries, rewrite, unpack } from './zip.js';

const TYPES = '[Content_Types].xml', RELATION = /<(?:\w+:)?Relationship\s[^>]*>/g, STAND_IN = 'Stand-in of Daftar ';
const read = (content) => new TextDecoder().decode(content);
const sameAs = ({ crc, size }) => `${crc}-${size}`; // as a zip file tells its entries apart
const folderOf = (name) => name.replace(/[^/]*$/, '');

/**
 * @param {Uint8Array} bytes  a docx, xlsx or pptx
 * @returns {{bytes: Uint8Array, files: Uint8Array[], known: Record<string, {ext: string, type: string, isPackage: boolean}>}}
 *   bytes: with stand-ins. known: what each file was, for nameFiles()
 */
export function setAside(bytes) {
  const entries = readDirectory(bytes), find = (name) => entries.find((entry) => entry.name === name), text = (name) => (find(name) ? read(unpack(bytes, find(name))) : '');
  const files = [], known = {}, changed = {}, standIns = new Map();
  if (!entries.some(({ name }) => /\/embeddings\//.test(name))) return { bytes, files, known };
  const types = text(TYPES);
  for (const { name } of entries) {
    const [, folder, part] = name.match(/^(.*\/)_rels\/([^/]+)\.rels$/) ?? [];
    if (!part || folder.endsWith('/charts/')) continue; // the numbers of a chart, which the engine needs
    const before = text(name);
    if (!before.includes('embeddings/')) continue;
    const equations = equationsIn(text(folder + part));
    const after = before.replace(RELATION, (relation) => {
      const { Id, Type, Target, TargetMode } = attributesOf(relation), [, kind] = Type.match(/\/(oleObject|package)$/) ?? [];
      if (!kind || TargetMode === 'External' || equations.has(Id)) return relation;
      const place = placeOf(folder, Target), entry = find(place);
      if (!entry) return relation;
      if (!standIns.has(place)) {
        const standIn = `daftar${files.push(unpack(bytes, entry))}.bin`, ext = place.split('.').pop();
        standIns.set(place, standIn);
        changed[folderOf(place) + standIn] = new TextEncoder().encode(STAND_IN + files.length);
        known[sameAs(entry)] = { ext, type: typeOf(types, place, ext), isPackage: kind === 'package' };
      }
      return relation.replace(Type, Type.replace(/package$/, 'oleObject')).replace(Target, folderOf(Target) + standIns.get(place));
    });
    if (after !== before) changed[name] = new TextEncoder().encode(after);
  }
  if (files.length) changed[TYPES] = new TextEncoder().encode(withDefault(types, 'bin', 'application/vnd.openxmlformats-officedocument.oleObject'));
  return { bytes: files.length ? changeEntries(bytes, changed) : bytes, files, known };
}

/** The equations of older versions of Office are files as well. They become equations that can be edited here. @returns {Set<string>} the ids of their relationships */
function equationsIn(xml) {
  const all = [...xml.matchAll(/<(?:\w+:)?(?:OLEObject|oleObj|oleObject)\s[^>]*>/g)].map(([tag]) => attributesOf(tag));
  return new Set(all.filter(({ ProgID, progId }) => (ProgID ?? progId ?? '').includes('Equation')).map((attributes) => attributes[Object.keys(attributes).find((key) => key.endsWith(':id'))]));
}

/** ppt/slides/ and ../embeddings/a.docx → ppt/embeddings/a.docx */
function placeOf(folder, target) {
  const place = [];
  for (const step of decodeURI(target.startsWith('/') ? target.slice(1) : folder + target).split('/')) if (step === '..') place.pop(); else if (step !== '.') place.push(step);
  return place.join('/');
}

const isFor = (tag, key, value) => attributesOf(tag)[key]?.toLowerCase() === value.toLowerCase();
const tagsOf = (types, name) => [...types.matchAll(new RegExp(`<(?:\\w+:)?${name}\\s[^>]*>`, 'g'))].map(([tag]) => tag);
const typeOf = (types, place, ext) => attributesOf(tagsOf(types, 'Override').find((tag) => isFor(tag, 'PartName', `/${place}`)) ?? tagsOf(types, 'Default').find((tag) => isFor(tag, 'Extension', ext)) ?? '<none/>').ContentType;
const withDefault = (types, ext, type) => (tagsOf(types, 'Default').some((tag) => isFor(tag, 'Extension', ext)) ? types : types.replace(/<(\w+:)?Types\b[^>]*>/, `$&<$1Default Extension="${ext}" ContentType="${type}"/>`));

/** Puts the files themselves where the converter has put their stand-ins. */
export function putAside(media, files) {
  for (const name in media) if (name.endsWith('.bin') && media[name].length < 40 && read(media[name]).startsWith(STAND_IN)) media[name] = files[read(media[name]).slice(STAND_IN.length) - 1];
}

// What a file is by what its first part is, without ".main+xml".
const OFFICE = 'application/vnd.openxmlformats-officedocument.', KINDS = {
  [`${OFFICE}wordprocessingml.document`]: 'docx', [`${OFFICE}spreadsheetml.sheet`]: 'xlsx', [`${OFFICE}presentationml.presentation`]: 'pptx',
  'application/vnd.ms-word.document.macroEnabled': 'docm', 'application/vnd.ms-excel.sheet.macroEnabled': 'xlsm', 'application/vnd.ms-powerpoint.presentation.macroEnabled': 'pptm',
};

/** For one that came with something pasted from another file. */
function kindOf(content) {
  if (content[0] !== 0x50 || content[1] !== 0x4b) return null; // PK
  try {
    const types = read(unpack(content, readDirectory(content).find(({ name }) => name === TYPES))), [, type] = types.match(/ContentType="([^"]*)\.main\+xml"/) ?? [];
    return KINDS[type] ? { ext: KINDS[type], type: type.endsWith('macroEnabled') ? `${type}.12` : type, isPackage: true } : null;
  } catch {
    return null; // some other zip file
  }
}

/** The converter calls each of them oleObject1.bin, but Office opens a document only if the file says that it is one. @param known  from setAside() */
export function nameFiles(bytes, known = {}) {
  const names = new Map(), kinds = {};
  for (const entry of readDirectory(bytes)) {
    if (!/\/embeddings\/[^/]*\.bin$/.test(entry.name)) continue;
    const kind = known[sameAs(entry)] ?? kindOf(unpack(bytes, entry));
    if (!kind?.type || kind.ext === 'bin') continue;
    names.set(entry.name, entry.name.replace(/bin$/, kind.ext));
    kinds[entry.name.split('/').pop()] = kind;
  }
  if (!names.size) return bytes;
  return rewrite(renameEntries(bytes, names), (name) => {
    if (name === TYPES) return (types) => [...names.keys()].reduce((all, old) => {
      const { ext, type } = kinds[old.split('/').pop()], override = tagsOf(all, 'Override').find((tag) => isFor(tag, 'PartName', `/${old}`));
      return withDefault(override ? all.replace(override, '') : all, ext, type);
    }, types);
    return name.endsWith('.rels') ? (relations) => relations.replace(RELATION, (relation) => {
      const { Type, Target } = attributesOf(relation), [, file] = Target.match(/embeddings\/([^/]*)$/) ?? [], kind = kinds[file];
      return kind ? relation.replace(Target, Target.replace(/bin$/, kind.ext)).replace(Type, kind.isPackage ? Type.replace(/oleObject$/, 'package') : Type) : relation;
    }) : null;
  });
}
