import assert from 'node:assert/strict';
import { after, before, test } from 'node:test';
import { BARE, openPhone } from '../support/phone.mjs';
import '../support/platform-contract.js';

let phone;

before(async () => {
  phone = await openPhone('/', { html: BARE });
  for (const path of ['tests/support/platform-contract.js', 'tests/support/pretend-android.js']) await phone.page.addScriptTag({ path });
  await phone.page.evaluate(async () => {
    window.control = window.pretendAndroid();
    const { getPlatform } = await import('/js/platform.js');
    window.platform = await getPlatform();
    const bytes = Uint8Array.of(1, 2, 3);
    window.contract = window.platformContract(window.platform, {
      readonly: async () => window.control.add({ name: 'सिर्फ़ पढ़ने के लिए.docx', bytes, writable: false }),
      gone: async () => 'content://pretend/gone',
      full: async () => window.control.add({ name: 'भरा फ़ोन.docx', bytes, full: true }),
    });
  });
});
after(() => phone?.close());

const run = (code, ...args) => phone.page.evaluate(code, ...args);
const failing = (code) => run(`(${code})().then(() => 'nothing went wrong', ({ name, code }) => [name, code])`);

globalThis.platformContract().forEach(({ name }, index) =>
  test(`Android platform: ${name}`, () => run((i) => window.contract[i].run(), index)));

test('a chosen file arrives, and going back gives nothing', async () => {
  assert.deepEqual(await run(async () => {
    window.control.picks.push(window.control.add({ name: 'बिल #1 100%.docx', bytes: Uint8Array.of(7, 8, 9) }));
    const file = await window.platform.pickFile('document');
    return [file.name, [...await window.platform.readFile(file.id)], await window.platform.pickFile('image')];
  }), ['बिल #1 100%.docx', [7, 8, 9], null]);
});

test('several files can be chosen at once, and going back gives none', async () => {
  assert.deepEqual(await run(async () => {
    window.control.picks.push(['क.png', 'ख.png'].map((name) => window.control.add({ name, bytes: Uint8Array.of(1) })));
    return [(await window.platform.pickFiles('image')).map(({ name }) => name), await window.platform.pickFiles('image')];
  }), [['क.png', 'ख.png'], []]);
});

test('a long file goes over in pieces, so that the page can go on in between', async () => {
  const pieces = await run(async () => {
    window.control.pieces = [];
    await window.platform.writeStore('long', new Uint8Array(3_000_000));
    return window.control.pieces;
  });
  assert.ok(pieces.length >= 3 && pieces.every((length) => length <= 1024 * 1024), String(pieces));
  assert.equal(pieces.reduce((sum, length) => sum + length), 3_000_000);
});

test('when the phone takes no more pieces, none follows, and the reason comes', async () => {
  await run(() => { window.control.uploadsStopAfter = 1; window.control.pieces = []; });
  assert.deepEqual(await failing("() => window.platform.writeStore('long', new Uint8Array(5_000_000))"), ['PlatformError', 'full']);
  assert.equal(await run(() => window.control.pieces.length), 2);
  await run(() => { window.control.uploadsStopAfter = Infinity; });
});

test('reading that breaks off is a fault, not a short file', async () => {
  await run(() => { window.control.brokenReads = true; });
  assert.deepEqual(await failing("() => window.platform.readFile('content://pretend/any')"), ['PlatformError', 'io']);
  await run(() => { window.control.brokenReads = false; });
});

test('what is sent and printed arrives whole, and a file from another app makes itself heard', async () => {
  assert.deepEqual(await run(async () => {
    await window.platform.sendFile('बिल.docx', 'application/x', Uint8Array.of(1, 2));
    await window.platform.printPdf('बिल', Uint8Array.of(3, 4));
    window.platform.onReceived(() => { window.heard = true; });
    window.daftarReceived();
    window.control.received = window.control.add({ name: 'चिट्ठी.docx', bytes: Uint8Array.of(5) });
    return [window.control.sent, window.control.printed, window.heard, (await window.platform.received()).name];
  }), [{ name: 'बिल.docx', mime: 'application/x', bytes: [1, 2] }, { name: 'बिल', bytes: [3, 4] }, true, 'चिट्ठी.docx']);
});

// Afterwards the answers no longer come to window.platform.
test('an answer that was meant for the page before reaches nobody', async () => {
  const [first, second] = await run(async () => {
    const { createPlatform } = await import('/js/platform-android.js');
    const calls = [];
    for (let page = 0; page < 2; page++) {
      await createPlatform().paste();
      calls.push(window.control.lastCall);
    }
    window.daftarAnswer(12345, true, null);
    return calls;
  });
  assert.ok(Number.isInteger(first) && first < 2 ** 31 && second < 2 ** 31, String([first, second])); // an Int in Kotlin
  assert.ok(Math.abs(first - second) > 100, String([first, second]));
});

test('nothing went wrong on the page', () => assert.deepEqual(phone.problems, []));
