// The pages of an open file as drawing commands, of which the converter makes a PDF.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { packOffice } from '../../web/js/converter/office.js';
import { openEditor } from '../support/editor.mjs';

const TYPES = { docx: 'word', xlsx: 'cell', pptx: 'slide' };
const opened = [];
const folder = mkdtempSync(join(tmpdir(), 'daftar-pdf-'));
after(async () => {
  rmSync(folder, { recursive: true });
  for (const editor of opened) assert.deepEqual(editor.problems, []);
  await Promise.all(opened.map((editor) => editor.close()));
});

async function open(name, { bytes = readFileSync(`tests/fixtures/${name}`), ...options } = {}) {
  const type = TYPES[name.split('.').pop()];
  const editor = await openEditor(type, toEditor(await loadX2t(), bytes, type), options);
  opened.push(editor);
  return editor;
}
const pages = (page) => page.evaluate(() => window.engine.pages().toBase64());
const names = (data) => Buffer.from(data, 'base64').toString('latin1').replaceAll('\0', '').match(/media\/[\w.-]+|blob:/g) ?? [];

for (const [file, pictures] of Object.entries({
  'sample.docx': ['media/image1.png'],
  'sample.pptx': ['media/image1.png'],
  'drawings.xlsx': 4,
  'drawings.docx': 4,
}))
  test(`the pages of ${file} name its pictures`, async () => {
    const { page } = await open(file);
    const found = names(await pages(page));
    assert.ok(!found.includes('blob:'), 'an address that only the page knows');
    if (typeof pictures === 'number') assert.equal(new Set(found).size, pictures);
    else assert.deepEqual(found, pictures);
    assert.equal(await page.evaluate(() => 'native' in window), false, 'window.native is left behind');
    assert.equal(await page.evaluate(() => window.engine.isModified()), false);
  });

test('from the phone view come the pages as they are printed, and the view stays', async () => {
  const [phone, printed] = [await open('sample.docx', { phoneView: true }), await open('sample.docx')];
  const look = () => phone.page.evaluate(() => {
    const { m_oLogicDocument: file } = window.engine.api.WordControl ?? {};
    return { selection: window.engine.selection(), modified: window.engine.isModified(), pages: window.engine.api.getCountPages?.() ?? null, file: !!file };
  });
  const before = await look();
  assert.equal(await pages(phone.page), await pages(printed.page));
  await phone.page.waitForTimeout(500);
  assert.deepEqual(await look(), before);
});

// ---- the PDF, read by another program (poppler) ----

/** → {path, text, pages, fonts: [{name, embedded, letters}]} letters: whether the PDF tells which ones its shapes stand for */
const pdfOf = async (name, change, options) => pdfFrom(await open(name, options), name, change);
async function pdfFrom({ page }, name, change) {
  // The pages are asked for at once after the change, before the engine has had time for anything else.
  const pages = await page.evaluateHandle(`{ (${change ?? (() => {})})(); window.engine.pages(); }`);
  const data = await page.evaluate(async (pages) => {
    const { createConverter } = await import('/js/converter/client.js');
    const { engine } = window;
    return (await createConverter().toPdf(pages, await engine.media(), engine.fonts())).toBase64();
  }, pages);
  const path = join(folder, `${name}.pdf`);
  writeFileSync(path, Buffer.from(data, 'base64'));
  const run = (program, ...args) => execFileSync(program, args, { encoding: 'utf8' });
  return {
    path,
    text: run('pdftotext', '-layout', path, '-').replace(/[ \t]+/g, ' '),
    pages: Number(run('pdfinfo', path).match(/Pages:\s+(\d+)/)[1]),
    size: run('pdfinfo', path).match(/Page size:\s+(.*) pts/)[1],
    fonts: run('pdffonts', path).trim().split('\n').slice(2).map((line) => line.match(/^(.+?)\s+(?:CID )?TrueType.*?(yes|no)\s+(yes|no)\s+(yes|no)/).slice(1))
      .map(([font, embedded, , letters]) => ({ font, embedded, letters })),
  };
}

/** The colours of the first page, the most frequent first, as '30,120,200'. */
function colours(path, page) {
  const image = execFileSync('pdftoppm', ['-r', '40', '-f', page, '-l', page, path], { maxBuffer: 1e8 });
  const head = image.toString('latin1', 0, 40).match(/^P6\s+\d+\s+\d+\s+255\s/)[0].length, found = {};
  for (let at = head; at + 2 < image.length; at += 3) {
    const colour = image.subarray(at, at + 3).join();
    found[colour] = (found[colour] ?? 0) + 1;
  }
  return Object.keys(found).sort((a, b) => found[b] - found[a]);
}

/** The blue of the test picture. The converter puts pictures in as JPEG, which moves a colour a little. */
const isBlue = (colour) => colour.split(',').every((part, i) => Math.abs(part - [30, 120, 200][i]) <= 2);

test('the PDF of a document has its page, its words letter for letter, its picture and its fonts', async () => {
  const pdf = await pdfOf('sample.docx', undefined, { phoneView: true });
  assert.equal(pdf.pages, 1);
  assert.equal(pdf.size, '612 x 792');
  for (const words of ['ऊपर की पंक्ति', 'मासिक रिपोर्ट', 'यह एक परीक्षण दस्तावेज़ है। मोटा और तिरछा text in English.', 'दूसरा', 'दिल्ली'])
    assert.ok(pdf.text.includes(words), `"${words}" in ${pdf.text}`);
  const [paper, picture] = colours(pdf.path, '1');
  assert.equal(paper, '255,255,255');
  assert.ok(isBlue(picture), picture);
  assert.ok(pdf.fonts.length > 0);
  for (const font of pdf.fonts) assert.deepEqual({ ...font, font: '' }, { font: '', embedded: 'yes', letters: 'yes' }, font.font);
});

test('the PDF of a sheet and of slides has all pages', async () => {
  const sheet = await pdfOf('sample.xlsx');
  assert.equal(sheet.pages, 3); // the table, the chart beside it, and the second sheet
  for (const words of ['फ़रवरी', '1,500.50', 'मार्च', '7201']) assert.ok(sheet.text.includes(words), `"${words}" in ${sheet.text}`);
  const slides = await pdfOf('sample.pptx');
  assert.equal(slides.pages, 2);
  for (const words of ['नमस्ते भारत', 'दूसरी पंक्ति', 'पहला बिंदु']) assert.ok(slides.text.includes(words), `"${words}" in ${slides.text}`);
  const [, picture] = colours(slides.path, '2');
  assert.ok(isBlue(picture), picture);
});

test('all pages of a long document are there, also right after it was written', async () => {
  const pdf = await pdfOf('sample.docx', () => { window.engine.paste('लंबा पाठ '.repeat(6000) + 'आख़िर'); });
  assert.ok(pdf.pages >= 8, `${pdf.pages} pages`);
  assert.ok(pdf.text.includes('आख़िर'));
});

test('without pages there is an error and no empty PDF', async () => {
  const { page } = await open('sample.docx');
  const code = await page.evaluate(async () => {
    const { createConverter } = await import('/js/converter/client.js');
    return createConverter().toPdf(new Uint8Array(0), {}, window.engine.fonts()).then(() => 'none', (error) => error.code);
  });
  assert.equal(code, 'failed');
});

test('the PDF of a sheet has only the part that the person has chosen for printing', async () => {
  const pdf = await pdfOf('sample.xlsx', () => {
    window.Asc.editor.asc_findCell('A1:B2');
    window.Asc.editor.asc_ChangePrintArea(window.Asc.c_oAscChangePrintAreaType.set);
  });
  assert.ok(pdf.text.includes('1200') && !pdf.text.includes('1,500.50'), pdf.text);
});

test('what is too long for a phone, or has no page, gives an error, and the work goes on', async () => {
  const { page } = await open('sample.xlsx');
  const codeOf = (action) => page.evaluate(`(async () => { ${action} })().then(() => 'none', (error) => error.code)`);
  const shown = () => page.evaluate(() => [window.Asc.editor.asc_getZoom(), devicePixelRatio]);
  const before = await shown();
  assert.equal(await codeOf('Daftar.mostOfPages = 1000; engine.pages();'), 'tooLong');
  assert.deepEqual(await shown(), before);
  assert.equal(await codeOf('Daftar.mostOfPages = 64e6; engine.pages();'), 'none');
  const slides = await open('sample.pptx');
  assert.equal(await slides.page.evaluate(async () => {
    const { createConverter } = await import('/js/converter/client.js');
    window.Asc.editor.SelectAllSlides?.();
    window.Asc.editor.DeleteSlide?.();
    return createConverter().toPdf(window.engine.pages(), {}, window.engine.fonts()).then(() => 'none', (error) => error.code);
  }), 'empty');
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

test('an equation has its letters and signs', async () => {
  const sum = '<m:r><m:t>x+\u03b1=\u222b</m:t></m:r><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>y</m:t></m:r></m:e></m:rad>';
  const bytes = packOffice('word/document.xml', `${TYPE}.document.main+xml`,
    `<w:document ${W} xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><m:oMath>${sum}</m:oMath></w:p></w:body></w:document>`, []);
  const pdf = await pdfFrom(await open('equation.docx', { bytes }), 'equation.docx');
  for (const sign of ['\u{1d465}', '+', '\u{1d6fc}', '=', '\u222b', '\u{1d466}']) assert.ok(pdf.text.includes(sign), `${sign} in ${pdf.text}`);
  assert.ok(pdf.fonts.some(({ font }) => font.endsWith('STIX Two Math')), JSON.stringify(pdf.fonts));
});

test('words are divided at the end of a line where the file asks for it, in Hindi and in English', async () => {
  const run = (text, more = '') => `<w:p><w:r><w:rPr><w:sz w:val="28"/><w:szCs w:val="28"/>${more}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const page = '<w:sectPr><w:pgSz w:w="4600" w:h="16000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
  const text = run('international documentation representative organization administration '.repeat(4), '<w:lang w:val="en-IN"/>')
    + run('अंतरराष्ट्रीय विश्वविद्यालय प्रतिनिधिमंडल कार्यान्वयन '.repeat(4), '<w:lang w:val="hi-IN" w:bidi="hi-IN"/>');
  const file = (settings) => packOffice('word/document.xml', `${TYPE}.document.main+xml`, `<w:document ${W}><w:body>${text}${page}</w:body></w:document>`,
    [['settings', 'settings.xml', `${TYPE}.settings+xml`, `<w:settings ${W}>${settings}</w:settings>`]]);
  const endings = async (settings) => {
    const editor = await open('hyphens.docx', { bytes: file(settings) });
    await editor.page.waitForTimeout(1500); // the lists are read when they are needed
    return (await pdfFrom(editor, 'hyphens.docx')).text.split('\n').filter((line) => /[-\u2010\u00ad]\s*$/.test(line));
  };
  assert.deepEqual(await endings(''), []);
  const divided = await endings('<w:autoHyphenation/>');
  assert.ok(divided.some((line) => /[a-z]/.test(line)) && divided.some((line) => /[\u0900-\u097f]/.test(line)), divided.join('\n'));
});

test('a comment leaves no trace in the PDF, and the marker under it stays', async () => {
  const mark = (then) => `() => {
    const { api } = window.engine;
    api.asc_showComments(true);
    api.asc_EditSelectAll();
    api.put_LineHighLight(true, 0, 255, 0);
    ${then}
  }`;
  const seen = [];
  for (const [i, then] of ['', "window.engine.setWriter('राम'); window.engine.addComment('क्यों?');"].entries()) {
    const { path } = await pdfOf('sample.docx', mark(then));
    seen.push(execFileSync('pdftoppm', ['-r', '60', path]).toString('base64'));
    if (!i) assert.ok(colours(path, '1').includes('0,255,0'));
  }
  assert.ok(seen[0] === seen[1], 'the pages look the same');
});
