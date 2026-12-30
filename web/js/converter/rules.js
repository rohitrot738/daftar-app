// Rules for looks that depend on what is in the cells, and for what may be typed there. Excel keeps them in the sheet
// itself, and only what came with Excel 2010 in an extension beside it. The converter puts every rule with a look, every bar
// and nearly all that is about typing into the extension, where many other programs do not see them. Here they come back to
// the place that Excel gives them.
import { attributesOf, takeApart } from './xml.js';
import { readDirectory, rewrite, unpack } from './zip.js';

const STYLES = 'xl/styles.xml', SHEET = /^xl\/worksheets\/[^/]+\.xml$/, WORTH = /<x14:(?:conditionalFormattings|dataValidations)/;
const EXTENSION = /<ext\b[^>]*\buri="\{78C0D931-6437-407d-A8EE-F0AAD7539E65\}"[^>]*>\s*<x14:conditionalFormattings>([^]*?)<\/x14:conditionalFormattings>\s*<\/ext>/i;
const RULE = /<x14:cfRule\b([^>]*[^>/])>([^]*?)<\/x14:cfRule>/g, GROUP = /<x14:conditionalFormatting\b([^>]*)>([^]*?)<\/x14:conditionalFormatting>/g;
const CHECKS = /<ext\b[^>]*\buri="\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}"[^>]*>\s*<x14:dataValidations\b([^>]*)>([^]*?)<\/x14:dataValidations>\s*<\/ext>/i;
const CHECK = /<x14:dataValidation\b([^>]*[^>/])>([^]*?)<\/x14:dataValidation>/g;
const LINK = '<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">';
const BEFORE = ['sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting']; // of the parts of a sheet
const BEFORE_LOOKS = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles']; // of the parts of the styles

/** Excel does not take the cells of other sheets for a rule in the sheet itself. */
const isFar = (formula) => formula.replace(/(&quot;|").*?\1/g, '').includes('!');
const written = (attributes) => Object.entries(attributes).map(([name, value]) => ` ${name}="${value}"`).join('');
/** Puts something behind the parts with these names. */
function insert(xml, names, more) {
  const { start, children, end } = takeApart(xml), at = children.findLastIndex(({ name }) => names.includes(name)) + 1;
  return start + [...children.slice(0, at).map(({ xml }) => xml), more, ...children.slice(at).map(({ xml }) => xml)].join('') + end;
}
const cellsOf = (inside) => inside.match(/<xm:sqref>([^]*?)<\/xm:sqref>/)?.[1].trim();
/** The sheet with something else, or nothing, for an extension. */
const withExtension = (xml, old, now) => xml.replace(old, () => now).replace(/<extLst>\s*<\/extLst>(?=\s*<\/worksheet>)/, '');
/** Changes what comes after the cells of a sheet, which can be very many. @param {(parts: string) => string} change  gets the parts within one tag */
function afterCells(xml, change) {
  const from = xml.search(/<\/sheetData>|<sheetData\/>/) + '</sheetData>'.length; // both tags are equally long
  const [end] = xml.slice(from).match(/<\/worksheet>\s*$/);
  return xml.slice(0, from) + change(`<a>${xml.slice(from, -end.length)}</a>`).slice('<a>'.length, -'</a>'.length) + end;
}

/** The simple form of a bar, which every program knows, and what the extension says more about it. */
function plainBar({ id, ...about }, inside) {
  const [, attributes, content] = inside.match(/<x14:dataBar\b([^>]*)>([^]*)<\/x14:dataBar>/), { maxLength, minLength, showValue } = attributesOf(`<a${attributes}>`);
  const limits = [...content.matchAll(/<x14:cfvo\b([^>]*?)(?:\/>|>([^]*?)<\/x14:cfvo>)/g)].map(([, limit, value]) => {
    const { type } = attributesOf(`<a${limit}>`), formula = value?.match(/<xm:f>([^]*?)<\/xm:f>/)?.[1];
    return { type: { autoMin: 'min', autoMax: 'max' }[type] ?? type, ...(formula === undefined ? {} : { val: formula.replaceAll('"', '&quot;') }) };
  });
  const colour = content.match(/<x14:fillColor\b([^>]*?)\/?>/);
  if (!colour || limits.some(({ val = '' }) => isFar(val))) return null;
  const size = Object.fromEntries(Object.entries({ maxLength, minLength, showValue }).filter(([, value]) => value !== undefined));
  return {
    plain: `<cfRule${written(about)}><dataBar${written(size)}>${limits.map((limit) => `<cfvo${written(limit)}/>`).join('')}<color${colour[1]}/></dataBar><extLst>${LINK}<x14:id>${id}</x14:id></ext></extLst></cfRule>`,
    more: `<x14:cfRule type="dataBar" id="${id}">${inside.replace(/<x14:fillColor\b[^>]*?(?:\/>|>\s*<\/x14:fillColor>)/, '')}</x14:cfRule>`,
  };
}

/** @param {(look: string) => number} placeOf  the number of a look among those of the file */
function putIntoSheet(xml, placeOf) {
  const all = xml.match(EXTENSION);
  if (!all) return xml;
  let plain = '';
  const rest = all[1].replace(GROUP, (whole, about, inside) => {
    const cells = cellsOf(inside);
    if (!cells) return whole;
    let own = '';
    const others = inside.replace(RULE, (rule, attributes, content) => {
      const { id, ...said } = attributesOf(`<a${attributes}>`);
      if (said.type === 'dataBar') {
        const bar = plainBar({ id, ...said }, content);
        own += bar?.plain ?? '';
        return bar?.more ?? rule;
      }
      const formulas = [...content.matchAll(/<xm:f>([^]*?)<\/xm:f>/g)].map(([, formula]) => formula), look = content.match(/<x14:dxf>([^]*)<\/x14:dxf>/)?.[1];
      if (look === undefined || formulas.some(isFar)) return rule;
      own += `<cfRule${written(said)} dxfId="${placeOf(look)}">${formulas.map((formula) => `<formula>${formula}</formula>`).join('')}</cfRule>`;
      return '';
    });
    const { pivot } = attributesOf(`<a${about}>`);
    if (own) plain += `<conditionalFormatting${written({ ...(pivot && { pivot }), sqref: cells })}>${own}</conditionalFormatting>`;
    return others.includes('<x14:cfRule') ? `<x14:conditionalFormatting${about}>${others}</x14:conditionalFormatting>` : '';
  });
  if (!plain) return xml;
  return afterCells(withExtension(xml, all[0], rest.trim() ? all[0].replace(all[1], () => rest) : ''), (parts) => insert(parts, BEFORE, plain));
}

/** What may be typed in the cells. */
function putChecks(xml) {
  const all = xml.match(CHECKS);
  if (!all) return xml;
  const [extension, about, inside] = all, plain = [];
  const rest = inside.replace(CHECK, (check, attributes, content) => {
    const cells = cellsOf(content), formulas = [/<x14:formula1>\s*<xm:f>([^]*?)<\/xm:f>/, /<x14:formula2>\s*<xm:f>([^]*?)<\/xm:f>/].map((formula) => content.match(formula)?.[1]);
    if (!cells || formulas.some((formula) => formula && isFar(formula))) return check;
    const { 'xr:uid': id, ...said } = attributesOf(`<a${attributes}>`);
    plain.push(`<dataValidation${written({ ...said, sqref: cells })}>${formulas.map((formula, i) => (formula === undefined ? '' : `<formula${i + 1}>${formula}</formula${i + 1}>`)).join('')}</dataValidation>`);
    return '';
  });
  if (!plain.length) return xml;
  const left = (rest.match(CHECK) ?? []).length, listOf = (attributes, checks) => `<dataValidations${written({ ...attributes, count: checks.length })}>${checks.join('')}</dataValidations>`;
  const others = `<x14:dataValidations${written({ ...attributesOf(`<a${about}>`), count: left })}>${rest}</x14:dataValidations>`;
  return afterCells(withExtension(xml, extension, left ? extension.replace(/<x14:dataValidations\b[^]*<\/x14:dataValidations>/, () => others) : ''), (parts) => {
    const known = takeApart(parts).children.find(({ name }) => name === 'dataValidations');
    if (known) return parts.replace(known.xml, () => listOf(attributesOf(known.xml), [...takeApart(known.xml).children.map((check) => check.xml), ...plain]));
    const { count, disablePrompts, xWindow, yWindow } = attributesOf(`<a${about}>`);
    return insert(parts, BEFORE, listOf(Object.fromEntries(Object.entries({ count, disablePrompts, xWindow, yWindow }).filter(([, value]) => value !== undefined)), plain));
  });
}

/** @param {Uint8Array} bytes  an xlsx from the converter */
export function putRules(bytes) {
  const styles = readDirectory(bytes).find(({ name }) => name === STYLES);
  if (!styles) return bytes;
  const known = takeApart(new TextDecoder().decode(unpack(bytes, styles)))?.children.find(({ name }) => name === 'dxfs'), before = known ? takeApart(known.xml).children.length : 0, looks = [];
  const placeOf = (look) => { if (!looks.includes(look)) looks.push(look); return before + looks.indexOf(look); };
  const changed = rewrite(bytes, (name) => SHEET.test(name) && ((xml) => putChecks(putIntoSheet(xml, placeOf))), WORTH);
  if (!looks.length) return changed;
  return rewrite(changed, (name) => name === STYLES && ((xml) => {
    const more = looks.map((look) => `<dxf>${look}</dxf>`).join(''), count = before + looks.length;
    if (!known) return insert(xml, BEFORE_LOOKS, `<dxfs count="${count}">${more}</dxfs>`);
    return xml.replace(known.xml, () => `<dxfs count="${count}">${takeApart(known.xml).children.map((look) => look.xml).join('')}${more}</dxfs>`);
  }));
}
