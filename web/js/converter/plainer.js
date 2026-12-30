// x2t leaves some things out when it writes odt, odp and rtf. Here they are put into the docx or pptx in a way that it does take over.
import { escape } from './office.js';
import { attributesOf, TAG } from './xml.js';
import { changeEntries, readDirectory, rewrite, unpack } from './zip.js';

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PICTURE = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

// ---- charts ----

const GRAPHIC = /<a:graphicData\b[^>]*>[^]*<\/a:graphicData>/;
const fillWith = (id) => `<a:blip xmlns:r="${RELATIONSHIPS}" r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch>`, BOX = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';

// Where drawings are in each kind of file, and how one becomes a picture of the same size at the same place.
const PLACES = {
  word: {
    parts: /^word\/[^/]+\.xml$/, media: 'media/', drawing: /<w:drawing>(?:(?!<w:drawing>)[^])*?<\/w:drawing>/g,
    toPicture(drawing, id) {
      const { cx, cy } = attributesOf(drawing.match(/<wp:extent\b[^>]*>/)[0]);
      return drawing.replace(GRAPHIC, `<a:graphicData uri="${PICTURE}"><pic:pic xmlns:pic="${PICTURE}"><pic:nvPicPr><pic:cNvPr id="0" name=""/><pic:cNvPicPr/></pic:nvPicPr>`
        + `<pic:blipFill>${fillWith(id)}</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>${BOX}</pic:spPr></pic:pic></a:graphicData>`);
    },
  },
  slide: {
    parts: /^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/, media: '../media/', drawing: /<p:graphicFrame\b(?:(?!<p:graphicFrame\b)[^])*?<\/p:graphicFrame>/g,
    toPicture(drawing, id) {
      const [, said] = drawing.match(/(<p:cNvPr\b(?:[^>]*\/>|[^]*?<\/p:cNvPr>))/), [, place] = drawing.match(/<p:xfrm\b[^>]*>([^]*?)<\/p:xfrm>/);
      return `<p:pic><p:nvPicPr>${said}<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>${fillWith(id)}</p:blipFill><p:spPr><a:xfrm>${place}</a:xfrm>${BOX}</p:spPr></p:pic>`;
    },
  },
};

/**
 * Charts become pictures: x2t writes only the words "Excel.Chart" to an rtf, wrong names and colours to an odt, and none of the numbers to an odp.
 * @param {Uint8Array} bytes  a docx or pptx
 * @param {{name: string, title: string, picture: Uint8Array}[]} charts  name: that of the drawing in this file. title: what it was called. picture: a png
 */
export function withPictures(bytes, charts, type) {
  if (!charts.length) return bytes;
  const text = (name) => new TextDecoder().decode(unpack(bytes, entries.find((entry) => entry.name === name)));
  const entries = readDirectory(bytes), parts = {}, encode = (xml) => new TextEncoder().encode(xml), { parts: ofIt, media, drawing: DRAWING, toPicture } = PLACES[type];
  for (const { name } of entries) {
    if (!ofIt.test(name)) continue;
    const links = [], folder = name.split('/')[0];
    const after = text(name).replace(DRAWING, (drawing) => {
      const number = charts.findIndex((chart) => drawing.includes(` name="${chart.name}"`));
      if (number < 0) return drawing;
      const { name: given, title, picture } = charts[number], id = `rIdDrawn${number}`;
      links.push(`<Relationship Id="${id}" Type="${RELATIONSHIPS}/image" Target="${media}drawn${number}.png"/>`);
      parts[`${folder}/media/drawn${number}.png`] = picture;
      return toPicture(drawing, id).replace(` name="${given}"`, () => ` name="${escape(title)}"`);
    });
    if (!links.length) continue;
    parts[name] = encode(after);
    const its = name.replace(/[^/]*$/, '_rels/$&.rels'); // it has one: the chart was in it
    parts[its] = encode(text(its).replace('</Relationships>', `${links.join('')}</Relationships>`));
  }
  const types = text('[Content_Types].xml');
  if (!/<Default\b[^>]*Extension="png"/i.test(types)) parts['[Content_Types].xml'] = encode(types.replace(/<Types\b[^>]*>/, '$&<Default Extension="png" ContentType="image/png"/>'));
  return changeEntries(bytes, parts);
}

// ---- the looks of paragraphs ----

const STYLES = 'word/styles.xml', SPACING = /<w:spacing\b[^>]*>/;
/** What stands in the properties of a paragraph, without those that it had before a tracked change, and those of its letters. */
const spacingIn = (properties = '') => attributesOf(properties.replace(/<w:(pPrChange|rPr)\b[^]*$/, '').match(SPACING)?.[0] ?? '<none/>');
const GROUPS = [['w:before', 'w:beforeLines', 'w:beforeAutospacing'], ['w:after', 'w:afterLines', 'w:afterAutospacing'], ['w:line', 'w:lineRule']];
/** @returns {object} of what is given, that about which nothing is said yet */
const missing = (given, said) => Object.fromEntries(GROUPS.filter((names) => !names.some((name) => name in said)).flat().filter((name) => name in given).map((name) => [name, given[name]]));
const write = (spacing) => `<w:spacing${Object.entries(spacing).map(([name, value]) => ` ${name}="${value}"`).join('')}/>`;

/** The same properties with this room. */
function put(properties, extra) {
  const all = { ...spacingIn(properties), ...extra }, inside = (properties ?? '').replace(/<w:(pPrChange|rPr)\b[^]*$/, ''), rest = (properties ?? '').slice(inside.length);
  return SPACING.test(inside) ? inside.replace(SPACING, () => write(all)) + rest : inside + write(all) + rest;
}

/**
 * When a paragraph has the usual style, x2t leaves out what that style gives. To an odt it writes neither what the document gives
 * to all paragraphs nor what the style of a table gives to those in it. So every paragraph gets all this by name.
 */
export function withStyles(docx) {
  const styles = new Map();
  let usual, usualTable;
  const main = rewrite(docx, (name) => name === STYLES && ((xml) => {
    const defaults = spacingIn(xml.match(/<w:pPrDefault>([^]*?)<\/w:pPrDefault>/)?.[1]);
    return xml.replace(/(<w:style\b[^>]*>)([^]*?)<\/w:style>/g, (style, start, content) => {
      const { 'w:type': type, 'w:styleId': id, 'w:default': isDefault } = attributesOf(start), based = content.match(/<w:basedOn\s+w:val="([^"]*)"/)?.[1];
      if (type !== 'paragraph' && type !== 'table') return style;
      const [, properties] = content.replace(/<w:tblStylePr\b[^]*$/, '').match(/<w:pPr>([^]*?)<\/w:pPr>/) ?? [], own = spacingIn(properties);
      styles.set(id, { based, own });
      if (/^(1|true|on)$/.test(isDefault)) type === 'table' ? usualTable = id : usual = id;
      const extra = type === 'paragraph' && !based ? missing(defaults, own) : {};
      if (!Object.keys(extra).length) return style;
      return `${start}${properties === undefined ? `${content}<w:pPr>${write(extra)}</w:pPr>` : content.replace(/<w:pPr>[^]*?<\/w:pPr>/, () => `<w:pPr>${put(properties, extra)}</w:pPr>`)}</w:style>`;
    });
  }));
  const spacingOf = (id, seen = []) => { // a style may be based on itself in a broken file
    const style = styles.get(id);
    if (!style || seen.includes(id)) return {};
    return { ...missing(spacingOf(style.based, [...seen, id]), style.own), ...style.own };
  };
  return rewrite(main, (name) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(name)
    && ((xml) => named(xml, usual, (table) => spacingOf(table ?? usualTable), spacingOf)));
}

const PROPERTIES = /<w:pPr>([^]*?)<\/w:pPr>/y, valueOf = (name, xml) => xml?.match(new RegExp(`<w:${name}\\s+w:val="([^"]*)"`))?.[1];

function named(xml, usual, ofTable, ofParagraph) {
  const around = []; // what gives paragraphs their room here: a table, or nothing within a text box
  let made = '', done = 0;
  for (const { 0: tag, 1: closes, 2: name, 3: isEmpty, index } of xml.matchAll(TAG)) {
    if (name === 'w:tbl' || name === 'w:txbxContent') {
      if (closes) around.pop();
      else if (!isEmpty) around.push(name === 'w:tbl' ? ofTable(valueOf('tblStyle', xml.slice(index, xml.indexOf('</w:tblPr>', index)))) : null);
    }
    if (name !== 'w:p' || closes) continue;
    const to = index + tag.length;
    PROPERTIES.lastIndex = to;
    const [whole = '', properties = ''] = isEmpty ? [] : PROPERTIES.exec(xml) ?? [], style = valueOf('pStyle', properties);
    const extra = missing(around.at(-1) ?? {}, { ...ofParagraph(style ?? usual), ...spacingIn(properties) });
    const own = `${style || !usual ? '' : `<w:pStyle w:val="${usual}"/>`}${Object.keys(extra).length ? put(properties, extra) : properties}`;
    if (own === properties) continue;
    made += `${xml.slice(done, index)}${tag.replace(/\s*\/>$/, '>')}<w:pPr>${own}</w:pPr>${isEmpty ? '</w:p>' : ''}`;
    done = to + whole.length;
  }
  return made + xml.slice(done);
}
