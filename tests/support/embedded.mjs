// Files with other files inside: a sheet, a document, an old document and an equation of an old Office, all with the same picture.
import { readFileSync } from 'node:fs';
import { changeEntries } from '../../web/js/converter/zip.js';
import { strToU8 } from '../../web/js/vendor/fflate.js';
import { unzip } from './office.mjs';
import { png } from './picture.mjs';

const fixture = (name) => new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));
const compound = (text) => new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...strToU8(text.repeat(100))]);
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', KINDS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument';

/** What is put in: [the program, name, kind of relationship, content type, bytes] */
export const FILES = [
  ['Excel.Sheet.12', 'Microsoft_Excel_Worksheet1.xlsx', 'package', `${OFFICE}.spreadsheetml.sheet`, fixture('simpler.xlsx')],
  ['Package', 'oleObject1.bin', 'oleObject', `${OFFICE}.oleObject`, compound('nobody knows ')],
  ['Word.Document.12', 'Microsoft_Word_Document1.docx', 'package', `${OFFICE}.wordprocessingml.document`, fixture('simpler.docx')],
  ['Word.Document.8', 'Microsoft_Word_97_-_2003_Document1.doc', 'oleObject', 'application/msword', compound('an old document ')],
];

const V = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const blip = (id) => `<a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch>`, box = (y) => `<a:xfrm><a:off x="0" y="${y}"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
const INTO = {
  word: {
    base: 'sample.docx', part: 'word/document.xml', end: '</w:body>', before: /<w:sectPr\b(?![^]*<w:sectPr\b)/,
    object: (program, i) => `<w:p><w:r><w:object w:dxaOrig="1440" w:dyaOrig="720"><v:shape ${V} id="_x0000_i10${50 + i}" style="width:72pt;height:36pt" o:ole=""><v:imagedata ${R} r:id="rIdPicture" o:title=""/></v:shape>`
      + `<o:OLEObject ${V} ${R} Type="Embed" ProgID="${program}" ShapeID="_x0000_i10${50 + i}" DrawAspect="Content" ObjectID="_170000000${i}" r:id="rIdFile${i}"/></w:object></w:r></w:p>`,
  },
  slide: {
    base: 'sample.pptx', part: 'ppt/slides/slide1.xml', before: /<\/p:spTree>/,
    object: (program, i) => `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${90 + i}" name="Object ${i}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="${i * 600000}"/><a:ext cx="914400" cy="457200"/></p:xfrm>`
      + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Object" ${R} r:id="rIdFile${i}" imgW="914400" imgH="457200" progId="${program}"><p:embed/>`
      + `<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>${blip('rIdPicture')}</p:blipFill><p:spPr>${box(i * 600000)}</p:spPr></p:pic></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`,
  },
  cell: {
    base: 'simpler.xlsx', part: 'xl/worksheets/sheet1.xml', before: /<\/worksheet>/, around: ['<legacyDrawing r:id="rIdDrawing"/><oleObjects>', '</oleObjects>'],
    object: (program, i) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" Requires="x14">`
      + `<oleObject progId="${program}" shapeId="${1025 + i}" r:id="rIdFile${i}"><objectPr defaultSize="0" r:id="rIdPicture"><anchor moveWithCells="1">${corner('from', i * 4)}${corner('to', i * 4 + 3)}</anchor></objectPr></oleObject></mc:Choice>`
      + `<mc:Fallback><oleObject progId="${program}" shapeId="${1025 + i}" r:id="rIdFile${i}"/></mc:Fallback></mc:AlternateContent>`,
  },
};
const corner = (name, row) => `<${name} xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:col>${name === 'from' ? 4 : 6}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></${name}>`;
const vml = (count) => `<xml ${V} xmlns:x="urn:schemas-microsoft-com:office:excel">${Array.from({ length: count }, (_, i) => `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t75" style="position:absolute;margin-left:200pt;margin-top:${i * 60}pt;width:72pt;height:36pt" filled="t">`
  + `<v:imagedata o:relid="rId1" o:title=""/><x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>4, 0, ${i * 4}, 0, 6, 0, ${i * 4 + 3}, 0</x:Anchor><x:CF>Pict</x:CF><x:AutoPict/></x:ClientData></v:shape>`).join('')}</xml>`;

/** A docx, xlsx or pptx with these files on its first page, sheet or slide. */
export function withFiles(type, files = FILES) {
  const { base, part, before, object, around: [open, close] = ['', ''] } = INTO[type], bytes = fixture(base), { names, xml } = unzip(bytes), folder = part.split('/')[0], up = type === 'word' ? '' : '../';
  const relations = part.replace(/[^/]*$/, '_rels/$&.rels'), relation = (id, kind, target) => `<Relationship Id="${id}" Type="${KINDS}/${kind}" Target="${up}${target}"/>`;
  const links = [relation('rIdPicture', 'image', 'media/shown.png'), ...files.map(([, name, kind], i) => relation(`rIdFile${i}`, kind, `embeddings/${name}`)), ...(type === 'cell' ? [relation('rIdDrawing', 'vmlDrawing', 'drawings/old.vml')] : [])].join('');
  const known = names.includes(relations) ? xml(relations) : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  const defaults = Object.entries({ png: 'image/png', vml: `${OFFICE}.vmlDrawing`, ...Object.fromEntries(files.map(([, name, , of]) => [name.split('.').pop(), of])) })
    .filter(([ext]) => !new RegExp(`Extension="${ext}"`).test(xml('[Content_Types].xml'))).map(([ext, of]) => `<Default Extension="${ext}" ContentType="${of}"/>`).join('');
  // The ending can already stand for something else: a presentation has the settings of its printer in a .bin.
  const own = files.filter(([, name, , of]) => { const known = new RegExp(`Extension="${name.split('.').pop()}" ContentType="([^"]*)"`).exec(xml('[Content_Types].xml'))?.[1]; return known && known !== of; })
    .map(([, name, , of]) => `<Override PartName="/${folder}/embeddings/${name}" ContentType="${of}"/>`).join('');
  const text = xml(part).replace(/<worksheet\b(?![^>]*xmlns:r=)/, `$& ${R}`).replace(before, (end) => `${open}${files.map(([program], i) => object(program, i)).join('')}${close}${end}`);
  return changeEntries(bytes, {
    [part]: strToU8(text), [relations]: strToU8(known.replace('</Relationships>', `${links}</Relationships>`)),
    '[Content_Types].xml': strToU8(xml('[Content_Types].xml').replace(/<Types\b[^>]*>/, `$&${defaults}`).replace('</Types>', `${own}</Types>`)), [`${folder}/media/shown.png`]: png(80, 40),
    ...(type === 'cell' && { 'xl/drawings/old.vml': strToU8(vml(files.length)), 'xl/drawings/_rels/old.vml.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${KINDS}/image" Target="../media/shown.png"/></Relationships>`) }),
    ...Object.fromEntries(files.map(([, name, , , content]) => [`${folder}/embeddings/${name}`, content])),
  });
}

/** What is there: [the program, ending, kind of relationship, content type, which of FILES it is, or how many bytes], in the order of the programs. */
export function filesIn(bytes) {
  const { names, xml, bytes: read } = unzip(bytes), types = xml('[Content_Types].xml'), found = [];
  for (const part of names) {
    const objects = /^(word|ppt\/slides|xl\/worksheets)\/[^/]*\.xml$/.test(part) ? [...xml(part).matchAll(/<(?:\w+:)?(?:OLEObject|oleObj|oleObject) [^>]*>/g)] : [];
    for (const [tag] of new Map(objects.map(([tag]) => [/ r:id="[^"]*"/.exec(tag)?.[0] ?? tag, [tag]])).values()) {
      const program = / progId="([^"]*)"/i.exec(tag)[1], id = / r:id="([^"]*)"/.exec(tag)?.[1];
      const link = xml(part.replace(/[^/]*$/, '_rels/$&.rels')).match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`))?.[0] ?? '', name = `${part.split('/')[0]}/${/embeddings\/[^"]*/.exec(link)?.[0]}`, ext = name.split('.').pop();
      const of = (types.match(new RegExp(`<Override [^>]*PartName="/${name}"[^>]*>`)) ?? types.match(new RegExp(`<Default [^>]*Extension="${ext}"[^>]*>`)))?.[0].match(/ContentType="([^"]*)"/)?.[1], content = names.includes(name) ? read(name) : null;
      found.push([program, ext, /\/(\w+)"/.exec(link.match(/Type="[^"]*"/)?.[0] ?? '')?.[1], of, FILES.find(([, , , , one]) => content && Buffer.from(one).equals(Buffer.from(content)))?.[0] ?? `${content?.length} bytes`]);
    }
  }
  return found.sort(([a], [b]) => (a < b ? -1 : 1));
}

export const EXPECTED = FILES.map(([program, name, kind, of]) => [program, name.split('.').pop(), kind, of, program]).sort(([a], [b]) => (a < b ? -1 : 1));
