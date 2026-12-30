// A comment that a person takes away is not a loss: the file is saved without a question.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { FILE, dialog, newPhoneForEachTest, page, phone, saveFile, startNew, write } from '../support/app.mjs';
import { unzip } from '../support/office.mjs';

newPhoneForEachTest();

const commentFiles = async (type) => unzip((await phone.files())[FILE[type]]).names.filter((name) => /comments?\d*\.xml$/i.test(name)).length;

for (const type of ['word', 'cell', 'slide']) test(`${type}: the only comment is taken away`, async () => {
  await startNew(type);
  await write(type, 'राम');
  await page.evaluate((type) => {
    const { Asc } = window, data = type === 'word' ? new Asc.asc_CCommentDataWord(null) : new Asc.asc_CCommentData(null);
    data.asc_putText('कल पूछना है');
    if (type === 'cell') data.asc_putDocumentFlag(false);
    if (type === 'word') Asc.editor.asc_EditSelectAll();
    window.commentId = null;
    Asc.editor.asc_registerCallback('asc_onAddComment', (id) => { window.commentId = id; });
    Asc.editor.asc_addComment(data);
  }, type);
  await saveFile();
  assert.ok(await commentFiles(type) > 0);
  await page.evaluate(() => window.Asc.editor.asc_removeComment(window.commentId));
  await saveFile();
  assert.equal(await dialog().count(), 0);
  assert.equal(await commentFiles(type), 0);
});
