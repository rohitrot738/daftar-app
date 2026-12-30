// Marks in a PDF: tests/fixtures/pages.pdf has six pages (make_fixtures.py says what is on them).
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fixture, newPhoneForEachTest, openFile, page, phone, ready } from '../support/app.mjs';

newPhoneForEachTest();

test('probe: marked text gets into the file', async (t) => {
  const bytes = fixture('pages.pdf');
  await openFile('pdf', await phone.addFile('a.pdf', bytes));
  await ready();
  const made = await page.evaluate(async (file) => {
    const { Asc, Daftar } = window, api = Asc.editor, said = [];
    Daftar.chooseAllInPdf(api);
    await new Promise((resolve) => { setTimeout(resolve, 1500); });
    said.push(api.asc_GetSelectedText().length);
    api.SetMarkerFormat(8, true, 100, 255, 230, 0);
    api.SetMarkerFormat(8, false);
    const changes = Daftar.pdfChanges(api);
    said.push(changes?.length);
    const { createConverter } = await import('/js/converter/client.js');
    try {
      const marked = await createConverter().markPdf(Uint8Array.fromBase64(file), changes);
      return { said, marked: marked.toBase64() };
    } catch (error) {
      return { said, error: String(error.stack ?? error) };
    }
  }, bytes.toString('base64'));
  t.diagnostic(JSON.stringify([made.said, made.error, bytes.length, made.marked?.length]));
  const marked = Buffer.from(made.marked ?? '', 'base64');
  t.diagnostic(`same beginning: ${marked.subarray(0, bytes.length).equals(Buffer.from(bytes))}`);
  t.diagnostic(marked.subarray(bytes.length).toString('latin1').replaceAll(/[^\x20-\x7e\n]+/g, '~').slice(0, 5000));
  await openFile('pdf', await phone.addFile('b.pdf', marked));
  await ready();
  const found = await page.evaluate(() => window.inside.Asc.editor.DocumentRenderer.getPDFDoc().annots.map((one) => [one.GetType(), one.GetPage()]));
  t.diagnostic(JSON.stringify(found));
  assert.ok(found.some(([type]) => type === 8));
});
