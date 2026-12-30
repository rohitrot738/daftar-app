// A text file as a docx. x2t could do it too, but loses what stands beside a & or a <, and every tab.
import { escape, packOffice } from './office.js';

const MAIN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

/** @param {string} text @returns {Uint8Array} the docx, with a paragraph for each line */
export function documentOf(text) {
  const run = (piece) => piece && `<w:t xml:space="preserve">${escape(piece)}</w:t>`;
  const lines = text.split(/\r\n|\r|\n|\f/);
  if (lines.length > 1 && lines.at(-1) === '') lines.pop(); // the end of the last line
  const paragraphs = lines.map((line) => (line ? `<w:p><w:r>${line.split('\t').map(run).join('<w:tab/>')}</w:r></w:p>` : '<w:p></w:p>')).join('');
  return packOffice('word/document.xml', `${TYPE}.document.main+xml`, `<w:document xmlns:w="${MAIN}"><w:body>${paragraphs}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`, [
    ['styles', 'styles.xml', `${TYPE}.styles+xml`, `<w:styles xmlns:w="${MAIN}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Mangal"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-IN" w:bidi="hi-IN"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>`],
  ]);
}
