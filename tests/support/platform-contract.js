// What every version of the Platform interface must do. The same suite runs against the
// fake in Node, the browser version in Chromium and the real one inside the Android app,
// so it is a plain script without imports.
//
// `given` prepares files that only a test can prepare: readonly(), gone() and full()
// each resolve to the id of such a file.
globalThis.platformContract = (platform, given) => {
  const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  function same(actual, expected, what) {
    const [a, b] = [actual, expected].map((value) => JSON.stringify(value));
    if (a !== b) throw new Error(`${what}: expected ${b}, got ${a}`);
  }
  function sameBytes(actual, expected, what) {
    if (actual?.length !== expected.length || !actual.every((byte, i) => byte === expected[i]))
      throw new Error(`${what}: ${expected.length} bytes expected, got ${actual?.length} or different ones`);
  }
  async function failsWith(code, action) {
    try {
      await action();
    } catch (error) {
      if (error.code === code) return;
      throw error;
    }
    throw new Error(`should have failed with "${code}"`);
  }
  function randomBytes(length) {
    const bytes = new Uint8Array(length);
    for (let at = 0; at < length; at += 65536) crypto.getRandomValues(bytes.subarray(at, at + 65536));
    return bytes;
  }
  const utf8 = (text) => new TextEncoder().encode(text);

  return [
    ['a created file keeps its exact name and bytes', async () => {
      const name = 'बिल #1 100% "नया" 😀.docx', bytes = randomBytes(3_000_000);
      const file = await platform.createFile(name, DOCX);
      same([file.name, file.writable], [name, true], 'new file');
      await platform.writeFile(file.id, bytes);
      sameBytes(await platform.readFile(file.id), bytes, 'content');
      same(await platform.describeFile(file.id), { ...file, size: bytes.length }, 'description');
    }],
    ['a shorter version leaves nothing of the longer one behind', async () => {
      const file = await platform.createFile('छोटा.docx', DOCX);
      await platform.writeFile(file.id, randomBytes(100_000));
      const shorter = randomBytes(10_000);
      await platform.writeFile(file.id, shorter);
      sameBytes(await platform.readFile(file.id), shorter, 'content');
    }],
    ['a second file with the same name leaves the first one alone', async () => {
      const [first, second] = [await platform.createFile('दो.docx', DOCX), await platform.createFile('दो.docx', DOCX)];
      await platform.writeFile(first.id, utf8('एक'));
      await platform.writeFile(second.id, utf8('दो'));
      sameBytes(await platform.readFile(first.id), utf8('एक'), 'first file');
      sameBytes(await platform.readFile(second.id), utf8('दो'), 'second file');
    }],
    ['a read-only file can be read, and writing says "readonly"', async () => {
      const id = await given.readonly(), before = await platform.readFile(id);
      same((await platform.describeFile(id)).writable, false, 'writable');
      await failsWith('readonly', () => platform.writeFile(id, utf8('x')));
      sameBytes(await platform.readFile(id), before, 'content');
    }],
    ['a deleted file is described as null, and reading and writing say "gone"', async () => {
      const id = await given.gone();
      same(await platform.describeFile(id), null, 'description');
      await failsWith('gone', () => platform.readFile(id));
      await failsWith('gone', () => platform.writeFile(id, utf8('x')));
    }],
    ['writing to a full phone says "full"', async () => {
      const id = await given.full();
      await failsWith('full', () => platform.writeFile(id, randomBytes(1000)));
    }],
    ['a file goes to Android for sending, and nobody has passed one to us', async () => {
      await platform.sendFile('बिल #1 100% "नया" 😀.docx', DOCX, randomBytes(1_000_000));
      same(await platform.received(), null, 'received');
    }],
    ['the private store keeps bytes under a path', async () => {
      const bytes = randomBytes(200_000);
      await platform.writeStore('contract/a/चित्र 1%.png', bytes);
      sameBytes(await platform.readStore('contract/a/चित्र 1%.png'), bytes, 'content');
      await platform.writeStore('contract/a/चित्र 1%.png', utf8('नया'));
      sameBytes(await platform.readStore('contract/a/चित्र 1%.png'), utf8('नया'), 'new content');
      same(await platform.readStore('contract/a/nothing'), null, 'missing file');
      await platform.removeStore('contract');
    }],
    ['the private store lists and removes a folder, not its neighbours', async () => {
      const start = Date.now() - 2000;
      for (const path of ['contract/one/x', 'contract/one/deep/y', 'contract/one-more/z'])
        await platform.writeStore(path, utf8(path));
      const listed = (await platform.listStore('contract/one')).sort((a, b) => (a.path < b.path ? -1 : 1));
      same(listed.map(({ path, size }) => [path, size]), [['contract/one/deep/y', 19], ['contract/one/x', 14]], 'list');
      same(listed.every(({ modified }) => modified >= start && modified <= Date.now() + 2000), true, 'times');
      await platform.removeStore('contract/one');
      same((await platform.listStore('contract')).map(({ path }) => path), ['contract/one-more/z'], 'after removing');
      await platform.removeStore('contract');
      same(await platform.listStore('contract'), [], 'empty folder');
    }],
    ['store paths cannot leave the store', async () => {
      for (const path of ['../x', '/etc/hosts', 'a/../../b', 'a/..', '', 'a//b', './a'])
        for (const action of ['readStore', 'removeStore', 'writeStore'])
          await failsWith('io', () => platform[action](path, utf8('x')));
    }],
    ['copied text comes back with its formatting', async () => {
      const isTold = await platform.copy('नमस्ते दुनिया', '<b>नमस्ते</b> दुनिया');
      same(typeof isTold, 'boolean', 'whether the phone has said it');
      const { text, html } = await platform.paste();
      same(text, 'नमस्ते दुनिया', 'text');
      same(/<b\b[^>]*>नमस्ते<\/b>/.test(html), true, `html (${html})`);
    }],
    ['the page can have the whole screen, held either way, and give it back', async () => {
      for (const way of ['landscape', 'portrait', null]) await platform.fullScreen(way);
    }],
  ].map(([name, run]) => ({ name, run }));
};
