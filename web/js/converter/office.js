// Writes a small docx or xlsx out of nothing.
import { pack } from './zip.js';

export const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const FORBIDDEN = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g; // in XML, whichever way they are written
/** Text for XML. */
export const escape = (text) => text.replace(FORBIDDEN, '').replace(/[&<>"]/g, (sign) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[sign]);

/**
 * @param {string} name  of the main part, like word/document.xml
 * @param {[kind: string, name: string, type: string, xml: string][]} others  the parts that belong to it. Names as seen from the main part
 * @returns {Uint8Array}
 */
export function packOffice(name, type, xml, others) {
  const [folder, file] = name.split('/');
  const links = others.map(([kind, target], i) => `<Relationship Id="rId${i + 1}" Type="${RELATIONSHIPS}/${kind}" Target="${target}"/>`).join('');
  const types = [[name, type], ...others.map(([, target, ofPart]) => [`${folder}/${target}`, ofPart])].map(([part, ofPart]) => `<Override PartName="/${part}" ContentType="${ofPart}"/>`).join('');
  const parts = {
    '[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${types}</Types>`,
    '_rels/.rels': `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${RELATIONSHIPS}/officeDocument" Target="${name}"/></Relationships>`,
    [name]: xml,
    [`${folder}/_rels/${file}.rels`]: `<Relationships xmlns="${PACKAGE}/relationships">${links}</Relationships>`,
    ...Object.fromEntries(others.map(([, target, , content]) => [`${folder}/${target}`, content])),
  };
  return pack(Object.entries(parts).map(([part, content]) => ({ name: part, content: new TextEncoder().encode(HEAD + content) })));
}
