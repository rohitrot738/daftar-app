import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { loadX2t } from '../../converter/node.mjs';
import { toEditor } from '../../web/js/converter/core.js';
import { drawings } from '../support/office.mjs';
import { openEditor } from '../support/editor.mjs';
import { DRAWINGS, findPicture } from '../support/picture.mjs';

for (const [type, name] of [['word', 'drawings.docx'], ['cell', 'drawings.xlsx'], ['slide', 'drawings.pptx']])
  test(`drawings that Windows programs make are shown, and stay in the file as they were: ${name}`, async () => {
    const file = new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));
    const editor = await openEditor(type, toEditor(await loadX2t(), file, type));
    await editor.wait();
    for (const colour of DRAWINGS) assert.ok(await findPicture(editor.page, colour), `the drawing in ${colour} can be seen`);
    assert.deepEqual(drawings(await editor.save()), drawings(file));
    assert.deepEqual(editor.problems, []);
    await editor.close();
  });
