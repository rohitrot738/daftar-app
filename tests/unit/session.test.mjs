import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { afterEach, beforeEach, mock, test } from 'node:test';
import { ConvertError } from '../../web/js/converter/error.js';
import { sheetsOf } from '../../web/js/converter/list.js';
import { rewrite } from '../../web/js/converter/zip.js';
import { createDrafts } from '../../web/js/drafts.js';
import { createSession } from '../../web/js/editor/session.js';
import { TYPES } from '../../web/js/files.js';
import { createRecents } from '../../web/js/recents.js';
import { compound } from '../support/compound.mjs';
import { createFakePlatform } from '../support/fake-platform.mjs';

const encode = (text) => new TextEncoder().encode(text);
const decode = (bytes) => new TextDecoder().decode(bytes);
const settle = async () => { for (let i = 0; i < 20; i++) await new Promise(setImmediate); };

// A document is a line of text here. In a file it is "docx:<text>:<parts>".
const protectedFile = () => compound([['Root Entry', 5, -1, -1, 1], ['EncryptedPackage', 2]]);
const docx = (text, parts = 'word/document.xml') => encode(`docx:${text}:${parts}`);

let passwords, askedPassword;
let platform, control, engine, converter, drafts, recents, session, calls, answers, asked, putBack;

function createFakeEngine() {
  let content = '', saved = '', media = {}, changed = () => {};
  return {
    async open(bin, pictures) {
      calls.push('open');
      content = saved = decode(bin);
      media = { ...pictures };
    },
    bytes: () => encode(content),
    media: async () => ({ ...media }),
    finishTyping: () => true,
    isModified: () => content !== saved,
    pages: () => encode(`pages of ${content}`),
    fonts: () => ['000'],
    markSaved() { saved = content; changed(false); },
    markUnsaved() { saved = null; changed(true); },
    onChange(fn) { changed = fn; },
    // for the tests
    type(text) { content += text; changed(this.isModified()); },
    undo() { content = saved; changed(false); },
    comments: 0, // places with comments
    counts() { return { comments: this.comments, slicers: 0 }; },
    groups: [], // the sections of a presentation
    slides() { return ['', '', '']; },
    ownShows() { return []; },
    openOwnShows() {},
    sections() { return this.groups; },
    openSections(all) { this.groups = all; },
    addPicture(name) { media[name] = encode(name); this.type(`[${name}]`); },
    get text() { return content; },
  };
}

function createFakeConverter() {
  return {
    isHeavy: (bytes) => bytes[0] !== 0x50 && bytes.length > 1000,
    // What lock() makes is a compound file as formatOf() knows it, with the password and the file at its end.
    async lock(bytes, password) {
      calls.push('lock');
      return Uint8Array.of(...protectedFile(), ...encode(`|${password}|${converter.lockedBadly ? 'x' : ''}`), ...bytes);
    },
    async toModern(bytes, { ext }, password) {
      calls.push('toModern');
      if (ext === 'docm') return bytes;
      if (ext !== 'locked') return docx(`${ext} ${decode(bytes)}`);
      const start = protectedFile().length + 1, end = bytes.indexOf('|'.charCodeAt(0), start), right = decode(bytes.subarray(start, end));
      if (password === undefined) throw new ConvertError('password');
      if (password !== right) throw new ConvertError('wrongPassword');
      return bytes.slice(end + 1);
    },
    async fromEditor(bin, media, type, kept) {
      calls.push('fromEditor');
      putBack.push(kept);
      return docx(decode(bin));
    },
    async toList(bytes) {
      calls.push('toList');
      if (decode(bytes).startsWith('damaged:')) throw new ConvertError('damaged');
      return [{ name: 'सूची', rows: [[decode(bytes)]] }];
    },
    async letters(bytes, people, { isOneEach }) {
      calls.push('letters');
      if (!people.length) throw new ConvertError('nobody');
      return { bytes: encode(`${decode(bytes)} ${people.join(isOneEach ? '|' : ',')}`), count: people.length };
    },
    async toPdf(pages, media, fonts) {
      calls.push('toPdf');
      return encode(`%PDF ${decode(pages)} with ${Object.keys(media)} and ${fonts}`);
    },
    async toEditor(bytes) {
      calls.push('toEditor');
      if (bytes[0] === 0x50 && bytes[1] === 0x4b) return { bin: encode('मैक्रो वाली'), media: {}, parts: ['word/document.xml', 'word/vbaProject.bin'], kept: {} };
      const [kind, text, parts] = decode(bytes).split(':');
      if (kind !== 'docx') throw new ConvertError(kind);
      return { bin: encode(text), media: {}, parts: parts.split(','), kept: { designs: { text } } };
    },
  };
}

beforeEach(() => {
  mock.timers.enable({ apis: ['setTimeout', 'Date'], now: 1000 });
  ({ platform, control } = createFakePlatform());
  calls = [];
  answers = [];
  asked = [];
  putBack = [];
  passwords = [];
  askedPassword = [];
  engine = createFakeEngine();
  converter = createFakeConverter();
  drafts = createDrafts(platform);
  recents = createRecents(platform);
  const { writeFile } = platform;
  platform.writeFile = async (id, bytes) => { calls.push('writeFile'); return writeFile(id, bytes); };
  session = newSession();
});
afterEach(() => mock.timers.reset());

const newSession = (type = 'word') => createSession({
  type, engine, converter, platform, drafts, recents,
  ask: async (kind, data) => { asked.push([kind, data]); return answers.shift() ?? 'cancel'; },
  askPassword: async (question) => { askedPassword.push(question); return passwords.shift() ?? null; },
});
const onPhone = (name) => decode([...control.files.values()].find((file) => file.name === name).bytes);
async function openOne(text = 'पहले से', options) {
  const id = control.addFile('रिपोर्ट.docx', docx(text), options);
  assert.equal(await session.openFile(await platform.describeFile(id)), true);
  calls.length = 0;
  return id;
}

test('a new file asks where to save, once', async () => {
  await session.openNew('नया दस्तावेज़', encode(''));
  engine.type('क');
  assert.equal(await session.save(), 'saved');
  assert.equal(control.files.size, 1);
  engine.type('ख');
  assert.equal(await session.save(), 'saved');
  assert.equal(control.files.size, 1);
  assert.equal(onPhone('नया दस्तावेज़.docx'), 'docx:कख:word/document.xml');
  assert.deepEqual((await recents.list()).map(({ name, type }) => [name, type]), [['नया दस्तावेज़.docx', 'word']]);
  assert.equal(session.state.name, 'नया दस्तावेज़');
});

test('going back from "where to save" saves nothing and loses nothing', async () => {
  await session.openNew('नया', encode(''));
  engine.type('क');
  control.cancelCreate = true;
  assert.equal(await session.save(), 'cancelled');
  assert.equal(session.state.modified, true);
  assert.equal(session.state.problem, null);
  assert.equal((await drafts.list()).length, 1);
});

test('a blank document that nobody touched leaves no backup when saving is cancelled', async () => {
  await session.openNew('नया', encode(''));
  control.cancelCreate = true;
  assert.equal(await session.save(), 'cancelled');
  assert.equal(session.state.modified, false);
  assert.deepEqual(await drafts.list(), []);
});

test('a file that is heavy for a phone is opened only after asking', async () => {
  const file = await platform.describeFile(control.addFile('सूची.docx', docx('क'.repeat(1000))));
  assert.equal(await session.openFile(file), false);
  assert.deepEqual(asked, [['heavy', { name: 'सूची.docx' }]]);
  assert.deepEqual(calls, []);
  assert.equal(session.state.problem, null);
  assert.deepEqual(await recents.list(), []);
  answers = ['open'];
  assert.equal(await session.openFile(file), true);
  assert.equal(engine.text, 'क'.repeat(1000));
});

test('the file is converted, opened again and only then written', async () => {
  await openOne();
  engine.type(' और नया');
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(calls, ['fromEditor', 'toEditor', 'writeFile']);
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:पहले से और नया:word/document.xml');
  assert.equal(session.state.modified, false);
});

test('what the engine does not carry goes into each file that is saved, also after a backup, and into a copy', async () => {
  await openOne('पहले');
  engine.type(' नया');
  await session.save();
  engine.type(' और');
  await session.backup();
  const [{ id }] = await drafts.list();
  session = newSession();
  await session.openDraft(id);
  await session.save();
  await session.saveCopy();
  engine.type(' फिर');
  await session.recover();
  assert.deepEqual(putBack, Array(4).fill({ designs: { text: 'पहले' } }));
});

test('a new file gets what its template has', async () => {
  await session.openNew('नया', encode(''), { designs: { template: 1 } });
  engine.type('क');
  await session.save();
  assert.deepEqual(putBack, [{ designs: { template: 1 } }]);
});

test('sections go to the engine, and as they are at that moment into the backup and the file', async () => {
  const { toEditor } = converter, sections = [{ name: 'A &amp; B', id: '{1}', slides: [0] }, { name: 'C', id: '{2}', slides: [1, 2] }];
  converter.toEditor = async (bytes) => ({ ...await toEditor(bytes), kept: { sections } });
  session = newSession('slide');
  await openOne();
  assert.deepEqual(engine.groups.map(({ name }) => name), ['A & B', 'C']);
  engine.groups = [{ name: 'A & B', id: '{1}', slides: [0] }, { name: 'C', id: '{2}', slides: [2] }]; // the second slide is new
  engine.type('!');
  await session.backup();
  const [{ id }] = await drafts.list();
  assert.deepEqual((await drafts.read(id)).kept.sections, [{ name: 'A &amp; B', id: '{1}', slides: [0, 1] }, { name: 'C', id: '{2}', slides: [2] }]);
  engine.groups = [];
  await session.save();
  assert.deepEqual(putBack.map((kept) => kept.sections), [undefined]);
});

test('a saved file that does not open again is never written', async () => {
  await openOne();
  engine.type(' नया');
  converter.fromEditor = async () => encode('damaged::');
  assert.equal(await session.save(), 'failed');
  assert.equal(session.state.problem, 'failed');
  assert.equal(session.state.modified, true);
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:पहले से:word/document.xml');
});

test('saving without a change does not touch the file', async () => {
  await openOne();
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(calls, []);
});

test('a read-only file asks and saves a copy', async () => {
  await openOne('पहले से', { writable: false });
  engine.type('!');
  assert.equal(await session.save(), 'cancelled');
  assert.equal(session.state.modified, true);
  answers = ['copy'];
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(asked.map(([kind]) => kind), ['readonly', 'readonly']);
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:पहले से:word/document.xml');
  assert.equal(onPhone('रिपोर्ट (कॉपी).docx'), 'docx:पहले से!:word/document.xml');
  engine.type('?');
  assert.equal(await session.save(), 'saved', 'from now on the copy is the file');
  assert.equal(onPhone('रिपोर्ट (कॉपी).docx'), 'docx:पहले से!?:word/document.xml');
  assert.equal(asked.length, 2);
});

test('a file deleted meanwhile keeps the work', async () => {
  const id = await openOne();
  engine.type('!');
  control.files.delete(id);
  assert.equal(await session.save(), 'failed');
  assert.equal(session.state.problem, 'gone');
  assert.equal(session.state.modified, true);
  assert.equal(decode((await drafts.read((await drafts.list())[0].id)).bin), 'पहले से!');
  assert.equal(await session.saveCopy(), 'saved', 'it can still be saved somewhere else');
  assert.equal(onPhone('रिपोर्ट (कॉपी).docx'), 'docx:पहले से!:word/document.xml');
  assert.equal(session.state.problem, null);
});

test('a full phone keeps the work and the old file', async () => {
  const id = await openOne();
  control.files.get(id).full = true;
  engine.type('!');
  assert.equal(await session.save(), 'failed');
  assert.equal(session.state.problem, 'full');
  assert.equal(session.state.modified, true);
  assert.equal((await drafts.list()).length, 1);
});

test('when the backup before a save fails, the file is not touched', async () => {
  await openOne();
  engine.type('!');
  control.failWhen = (path) => path.startsWith('drafts/');
  assert.equal(await session.save(), 'failed');
  assert.ok(!calls.includes('writeFile'));
  assert.equal(session.state.modified, true);
});

test('a file that would lose Power Query is only saved as a copy, after asking, and the original stays as it was', async () => {
  const id = control.addFile('हिसाब.docx', docx('कुल', 'word/document.xml,xl/connections.xml'));
  await session.openFile(await platform.describeFile(id));
  engine.type('!');
  assert.equal(await session.save(), 'cancelled');
  assert.deepEqual(asked, [['loss', { name: 'हिसाब.docx', features: ['powerquery'] }]]);
  answers = ['copy'];
  assert.equal(await session.save(), 'saved');
  assert.equal(onPhone('हिसाब.docx'), 'docx:कुल:word/document.xml,xl/connections.xml');
  assert.equal(onPhone('हिसाब (कॉपी).docx'), 'docx:कुल!:word/document.xml');
});

const WITH_COMMENTS = 'word/document.xml,word/comments.xml';

test('who takes the last comment away hears no warning, also after a backup', async () => {
  const id = control.addFile('योजना.docx', docx('एक', WITH_COMMENTS));
  engine.comments = 1;
  await session.openFile(await platform.describeFile(id));
  engine.comments = 0;
  engine.type('!');
  await session.backup();
  assert.notEqual(await session.forSending(), null);
  session = newSession();
  await session.openDraft((await drafts.list())[0].id);
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(asked, []);
});

test('comments that the engine has and the new file has not are a loss, and so are those that it never had', async () => {
  for (const [name, then, now] of [['क.docx', 1, 1], ['ख.docx', 0, 0]]) {
    session = newSession();
    const id = control.addFile(name, docx('एक', WITH_COMMENTS));
    engine.comments = then;
    await session.openFile(await platform.describeFile(id));
    engine.comments = now;
    engine.type('!');
    assert.equal(await session.save(), 'cancelled');
  }
  assert.deepEqual(asked.map(([kind, { features }]) => [kind, features]), [['loss', ['comments']], ['loss', ['comments']]]);
});

test('a file that another app changed meanwhile is not overwritten', async () => {
  const id = await openOne();
  control.files.get(id).bytes = docx('किसी और ने बदला');
  engine.type('!');
  answers = ['copy'];
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(asked.map(([kind]) => kind), ['changed']);
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:किसी और ने बदला:word/document.xml');
  assert.equal(onPhone('रिपोर्ट (कॉपी).docx'), 'docx:पहले से!:word/document.xml');
});

test('typing while a save runs stays unsaved', async () => {
  await openOne();
  engine.type('1');
  const { fromEditor } = converter;
  converter.fromEditor = async (bin) => { engine.type('2'); return fromEditor(bin); };
  assert.equal(await session.save(), 'saved');
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:पहले से1:word/document.xml');
  assert.equal(session.state.modified, true);
  mock.timers.tick(3000);
  await settle();
  assert.equal(decode((await drafts.read((await drafts.list())[0].id)).bin), 'पहले से12');
});

test('a backup that comes due while a save runs is made afterwards', async () => {
  await openOne();
  engine.type('1');
  const { fromEditor } = converter;
  converter.fromEditor = async (bin) => {
    engine.type('2');
    mock.timers.tick(3000);
    return fromEditor(bin);
  };
  await session.save();
  mock.timers.tick(3000);
  await settle();
  assert.equal(decode((await drafts.read((await drafts.list())[0].id)).bin), 'पहले से12');
});

test('two quick taps on Save write once', async () => {
  await openOne();
  engine.type('!');
  assert.deepEqual(await Promise.all([session.save(), session.save()]), ['saved', 'saved']);
  assert.equal(calls.filter((call) => call === 'writeFile').length, 1);
});

test('a change is backed up after 3 seconds', async () => {
  await session.openNew('नया', encode(''));
  engine.type('क');
  mock.timers.tick(2900);
  await settle();
  assert.deepEqual(await drafts.list(), []);
  mock.timers.tick(100);
  await settle();
  assert.equal((await drafts.list()).length, 1);
});

test('someone who never stops typing is backed up every 15 seconds', async () => {
  await session.openNew('नया', encode(''));
  for (let second = 0; second < 15; second++) {
    engine.type('क');
    mock.timers.tick(1000);
  }
  await settle();
  const [draft] = await drafts.list();
  assert.ok(draft);
  assert.equal(decode((await drafts.read(draft.id)).bin).length, 15);
});

test('backup() works at once and only when there is something to keep', async () => {
  await openOne();
  await session.backup();
  assert.deepEqual(await drafts.list(), []);
  engine.type('!');
  await session.backup();
  assert.equal((await drafts.list()).length, 1);
});

test('a backup that fails is shown, and the next one that works takes the mark away', async () => {
  await session.openNew('नया', encode(''));
  control.failWhen = () => true;
  engine.type('क');
  await session.backup();
  assert.equal(session.state.backupFailed, true);
  control.failWhen = null;
  await session.backup();
  assert.equal(session.state.backupFailed, false);
});

test('the backup goes away after a save, and after undoing everything', async () => {
  await openOne();
  engine.type('!');
  await session.backup();
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(await drafts.list(), []);
  engine.type('?');
  await session.backup();
  engine.undo();
  mock.timers.tick(3000);
  await settle();
  assert.deepEqual(await drafts.list(), []);
});

test('an opened draft saves back to its own file, with its pictures', async () => {
  const id = await openOne();
  engine.addPicture('added1.png');
  await session.backup();
  const [draft] = await drafts.list();

  engine = createFakeEngine();
  session = newSession();
  assert.equal(await session.openDraft(draft.id), true);
  assert.equal(engine.text, 'पहले से[added1.png]');
  assert.deepEqual(Object.keys(await engine.media()), ['added1.png']);
  assert.equal(session.state.modified, true);
  assert.equal(session.state.name, 'रिपोर्ट');
  assert.equal(await session.save(), 'saved');
  assert.equal(decode(control.files.get(id).bytes), 'docx:पहले से[added1.png]:word/document.xml');
  assert.deepEqual(asked, []);
  assert.deepEqual(await drafts.list(), []);
});

test('an old draft does not overwrite what was saved in its file later', async () => {
  const id = await openOne();
  engine.type('!');
  await session.backup();
  control.files.get(id).bytes = docx('बाद में बदला');
  const [draft] = await drafts.list();
  engine = createFakeEngine();
  session = newSession();
  await session.openDraft(draft.id);
  assert.equal(await session.save(), 'cancelled');
  assert.deepEqual(asked.map(([kind]) => kind), ['changed']);
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:बाद में बदला:word/document.xml');
});

for (const code of ['password', 'damaged', 'unsupported']) {
  test(`a file that is "${code}" reports it and opens nothing`, async () => {
    const id = control.addFile('बंद.docx', encode(`${code}::`));
    assert.equal(await session.openFile(await platform.describeFile(id)), false);
    assert.equal(session.state.problem, code);
    assert.ok(!calls.includes('open'));
    assert.deepEqual(await drafts.list(), []);
    assert.deepEqual(await recents.list(), []);
  });
}

test('a file that the engine cannot open is a failure, not a crash', async () => {
  engine.open = async () => { throw new Error('the engine stopped'); };
  const id = control.addFile('अजीब.docx', docx('x'));
  assert.equal(await session.openFile(await platform.describeFile(id)), false);
  assert.equal(session.state.problem, 'failed');
});

test('an error that nobody expected is a failure too, and can be found in the log', async (context) => {
  const log = context.mock.method(console, 'error', () => {});
  await openOne();
  engine.type(' नया');
  platform.writeFile = async () => { throw new DOMException('no more room', 'QuotaExceededError'); }; // its code is a number
  assert.equal(await session.save(), 'failed');
  assert.equal(session.state.problem, 'failed');
  assert.equal(log.mock.callCount(), 1);
});

test('what breaks off because the person has gone back meanwhile is no problem', async (context) => {
  const log = context.mock.method(console, 'error', () => {});
  const file = await platform.describeFile(control.addFile('रिपोर्ट.docx', docx('पहले से')));
  converter.toEditor = async () => {
    session.giveUp();
    throw new TypeError('Failed to fetch');
  };
  assert.equal(await session.openFile(file), false);
  assert.equal(session.state.problem, null);
  assert.equal(log.mock.callCount(), 0);
});

test('when the engine cannot give the document, the save says so and the work stays', async (context) => {
  context.mock.method(console, 'error', () => {});
  const id = await openOne();
  engine.type(' नया');
  engine.bytes = () => { throw new Error('the engine is broken'); };
  assert.equal(await session.save(), 'failed');
  assert.equal(session.state.problem, 'failed');
  assert.equal(session.state.modified, true);
  assert.equal(session.state.saving, false);
  assert.equal(decode(control.files.get(id).bytes), 'docx:पहले से:word/document.xml');
  answers.push('stay');
  assert.equal(await session.leave(), false);
});

test('a new attempt forgets the old problem', async () => {
  const id = await openOne();
  engine.type(' नया');
  control.files.get(id).full = true;
  assert.equal(await session.save(), 'failed');
  assert.equal(session.state.problem, 'full');
  answers.push('stay');
  assert.equal(await session.leave(), false);
  assert.equal(session.state.problem, null);
});

test('after a fault in the engine the work opens again with its last change', async () => {
  await openOne('क');
  engine.type('ख');
  const { complete, query } = await session.recover();
  assert.equal(complete, true);
  session = newSession();
  assert.equal(await session.openDraft(query.draft), true);
  assert.equal(engine.text, 'कख');
});

test('after a fault an open cell is finished at once, while the engine still takes changes', async () => {
  await openOne('क');
  engine.finishTyping = () => { engine.type('ख'); return true; };
  const recovered = session.recover();
  assert.equal(engine.text, 'कख');
  const { complete, query } = await recovered;
  assert.equal(complete, true);
  assert.equal(decode((await drafts.read(query.draft)).bin), 'कख');
});

test('after a fault it is told when an open cell could not be finished', async () => {
  for (const finishTyping of [() => false, () => { throw new Error('the engine is broken'); }]) {
    session = newSession();
    await openOne('क');
    engine.finishTyping = finishTyping;
    assert.equal((await session.recover()).complete, false);
  }
});

test('what the engine gives after a fault replaces the last backup only if it can be opened', async () => {
  await openOne('क');
  engine.type('ख');
  await session.backup();
  engine.type('ग');
  converter.toEditor = async () => { throw new ConvertError('damaged'); };
  const { complete, query } = await session.recover();
  assert.equal(complete, false);
  mock.timers.tick(60000);
  await settle();
  assert.equal(decode((await drafts.read(query.draft)).bin), 'कख');
});

test('after a fault without a change the file itself opens again, or a new one', async () => {
  const id = await openOne('क');
  assert.deepEqual(await session.recover(), { complete: true, query: { file: id } });
  session = newSession();
  await session.openNew('नया', encode(''));
  assert.deepEqual(await session.recover(), { complete: true, query: { new: '' } });
});

test('leaving without a change asks nothing', async () => {
  await openOne();
  assert.equal(await session.leave(), true);
  assert.deepEqual(asked, []);
});

test('leaving with unsaved work asks: save, discard or stay', async () => {
  await openOne();
  engine.type('!');
  answers = ['stay'];
  assert.equal(await session.leave(), false);
  answers = ['save'];
  assert.equal(await session.leave(), true);
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:पहले से!:word/document.xml');
  engine.type('?');
  await session.backup();
  answers = ['discard'];
  assert.equal(await session.leave(), true);
  assert.deepEqual(await drafts.list(), []);
  assert.deepEqual(asked.map(([kind]) => kind), ['unsaved', 'unsaved', 'unsaved']);
});

test('nothing is backed up again after "discard"', async () => {
  await openOne();
  engine.type('!');
  answers = ['discard'];
  await session.leave();
  mock.timers.tick(20000);
  await session.backup();
  await settle();
  assert.deepEqual(await drafts.list(), []);
});

/** Writing takes until the returned function is called. */
function slowWriting() {
  const { writeFile } = platform;
  let finish;
  const finished = new Promise((resolve) => { finish = resolve; });
  platform.writeFile = async (...file) => { await finished; return writeFile(...file); };
  return finish;
}

test('leaving while a save runs waits until the file is written', async () => {
  await openOne();
  engine.type('!');
  const finish = slowWriting();
  const saving = session.save();
  await settle();
  let left = 'waiting';
  const leaving = session.leave().then((may) => { left = may; });
  await settle();
  assert.equal(left, 'waiting');
  assert.equal((await drafts.list()).length, 1);
  finish();
  assert.equal(await saving, 'saved');
  await leaving;
  assert.equal(left, true);
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:पहले से!:word/document.xml');
  assert.deepEqual(await drafts.list(), []);
});

test('a copy that is asked for while a save runs is made after it', async () => {
  await openOne();
  engine.type('!');
  const finish = slowWriting();
  const results = [session.save(), session.saveCopy()];
  await settle();
  finish();
  assert.deepEqual(await Promise.all(results), ['saved', 'saved']);
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:पहले से!:word/document.xml');
  assert.equal(onPhone('रिपोर्ट (कॉपी).docx'), 'docx:पहले से!:word/document.xml');
});

test('leaving stays when something was typed during the save', async () => {
  await openOne();
  engine.type('1');
  const { fromEditor } = converter;
  converter.fromEditor = async (bin) => { engine.type('2'); return fromEditor(bin); };
  answers = ['save'];
  assert.equal(await session.leave(), false);
});

test('leaving stays when the save does not work', async () => {
  const id = await openOne();
  engine.type('!');
  control.files.delete(id);
  answers = ['save'];
  assert.equal(await session.leave(), false);
});

test('a formula with a mistake stops the save before anything is written', async () => {
  await openOne();
  engine.type('!');
  engine.finishTyping = () => false;
  assert.equal(await session.save(), 'cancelled');
  assert.deepEqual(calls, []);
  assert.equal(session.state.modified, true);
});

test('the page hears of every change of state', async () => {
  const seen = [];
  await openOne();
  session.onState(({ modified, saving }) => seen.push(`${modified ? 'modified' : 'clean'}${saving ? ' saving' : ''}`));
  engine.type('!');
  await session.save();
  assert.equal(seen[0], 'modified');
  assert.ok(seen.includes('clean saving') || seen.includes('modified saving'));
  assert.equal(seen.at(-1), 'clean');
});

// ---- sending ----

const sent = ({ name, mime, bytes }) => [name, mime.split('.').at(-1), decode(bytes)];

test('an unchanged file is sent as it is on the phone, byte for byte', async () => {
  const id = control.addFile('बिल.docx', docx('एक', 'word/document.xml,word/vbaProject.bin'));
  await session.openFile(await platform.describeFile(id));
  assert.deepEqual(sent(await session.forSending()), ['बिल.docx', 'document', 'docx:एक:word/document.xml,word/vbaProject.bin']);
  assert.ok(!calls.includes('fromEditor'));
  assert.deepEqual(asked, []);
});

test('changes go with the file that is sent, and are not saved by it', async () => {
  const id = control.addFile('बिल.docx', docx('एक'));
  await session.openFile(await platform.describeFile(id));
  engine.type(' दो');
  assert.deepEqual(sent(await session.forSending()), ['बिल.docx', 'document', 'docx:एक दो:word/document.xml']);
  assert.equal(session.state.modified, true);
  assert.equal(decode(control.files.get(id).bytes), 'docx:एक:word/document.xml');
});

test('a new document can be sent without being saved', async () => {
  await session.openNew('नया: दस्तावेज़', encode('एक'));
  assert.deepEqual(sent(await session.forSending()), ['नया दस्तावेज़.docx', 'document', 'docx:एक:word/document.xml']);
  assert.equal(control.files.size, 0);
});

test('what goes out is what is on the screen, also when another app has changed the file since', async () => {
  const id = control.addFile('बिल.docx', docx('एक'));
  await session.openFile(await platform.describeFile(id));
  control.files.get(id).bytes = docx('किसी और का');
  assert.equal(sent(await session.forSending())[2], 'docx:एक:word/document.xml');
  control.files.delete(id);
  assert.equal(sent(await session.forSending())[2], 'docx:एक:word/document.xml');
  assert.equal(session.state.problem, null);
});

test('before a file goes out without some of its parts, the person is asked', async () => {
  const id = control.addFile('बिल.docx', docx('एक', 'word/document.xml,word/vbaProject.bin'));
  await session.openFile(await platform.describeFile(id));
  engine.type(' दो');
  assert.equal(await session.forSending(), null);
  assert.deepEqual(asked, [['send', { name: 'बिल', features: ['macros'] }]]);
  answers.push('send');
  assert.equal(sent(await session.forSending())[2], 'docx:एक दो:word/document.xml');
});

test('a PDF has the pages, the pictures and the name of the document, and saves nothing', async () => {
  const id = control.addFile('बिल.docx', docx('एक'));
  await session.openFile(await platform.describeFile(id));
  engine.addPicture('a.png');
  assert.deepEqual(sent(await session.pdf()), ['बिल.pdf', 'application/pdf', '%PDF pages of एक[a.png] with a.png and 000']);
  assert.equal(session.state.modified, true);
});

test('neither is made while the open cell holds something wrong', async () => {
  await session.openNew('शीट', encode('एक'));
  engine.finishTyping = () => false;
  assert.equal(await session.pdf(), null);
  assert.equal(await session.forSending(), null);
  assert.equal(session.state.problem, null);
});

test('what goes wrong while a file or a PDF is made is known', async () => {
  await session.openNew('नया', encode('एक'));
  converter.toPdf = converter.fromEditor = async () => { throw new ConvertError('memory'); };
  for (const make of [session.pdf, session.forSending]) {
    assert.equal(await make(), null);
    assert.equal(session.state.problem, 'memory');
  }
});

test('a file that another app has passed for now only is not among the recent ones', async () => {
  const id = control.addFile('बिल.docx', docx('एक'));
  await session.openFile({ ...await platform.describeFile(id), passing: true });
  assert.deepEqual(await recents.list(), []);
});

// ---- files in other formats ----

/** A real docm: what kind of file it is stands in it. */
const withMacros = () => rewrite(new Uint8Array(readFileSync('tests/fixtures/sample.docx')),
  (part) => part === '[Content_Types].xml' && ((types) => types.replace('vnd.openxmlformats-officedocument.wordprocessingml.document.main', 'vnd.ms-word.document.macroEnabled.main')));

async function openOld(name = 'पुरानी.txt', content = 'नमस्ते', options) {
  const id = control.addFile(name, typeof content === 'string' ? encode(content) : content, options);
  const opened = await session.openFile(await platform.describeFile(id));
  calls.length = 0;
  return opened && id;
}

test('changes to a file in another format go to a new file, and Save goes on there', async () => {
  const id = await openOld();
  assert.equal(engine.text, 'txt नमस्ते');
  assert.equal(session.state.name, 'पुरानी');
  engine.type('!');
  answers = ['copy'];
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(asked, [['converted', { name: 'पुरानी.txt', features: [] }]]);
  assert.equal(onPhone('पुरानी.docx'), 'docx:txt नमस्ते!:word/document.xml');
  assert.equal(decode(control.files.get(id).bytes), 'नमस्ते');
  engine.type('?');
  assert.equal(await session.save(), 'saved');
  assert.equal(asked.length, 1);
  assert.equal(control.files.size, 2);
});

test('a copy of a file in another format needs no other name', async () => {
  await openOld();
  assert.equal(await session.saveCopy(), 'saved');
  assert.deepEqual(asked, []);
  assert.equal(onPhone('पुरानी.docx'), 'docx:txt नमस्ते:word/document.xml');
});

test('a file with macros stays as it is, and the question names them', async () => {
  const id = await openOld('m.docm', withMacros());
  engine.type('!');
  await session.save();
  assert.deepEqual(asked, [['converted', { name: 'm.docm', features: ['macros'] }]]);
  assert.deepEqual(control.files.get(id).bytes, withMacros());
});

test('a file in another format goes out as it came, and with changes as a new one', async () => {
  await openOld('a.txt', 'क');
  assert.deepEqual(await session.forSending(), { name: 'a.txt', mime: 'text/plain', bytes: encode('क') });
  engine.type('!');
  const { name, mime, bytes } = await session.forSending();
  assert.deepEqual([name, mime, decode(bytes)], ['a.docx', TYPES.word.mime, 'docx:txt क!:word/document.xml']);
});

test('work on a file in another format, opened again from its backup, still does not go into that file', async () => {
  const id = await openOld();
  engine.type('!');
  await session.backup();
  const [{ id: draft }] = await drafts.list();
  session = newSession();
  await session.openDraft(draft);
  answers = ['copy'];
  assert.equal(await session.save(), 'saved');
  assert.equal(asked[0][0], 'converted');
  assert.equal(decode(control.files.get(id).bytes), 'नमस्ते');
});

test('a sheet does not open as a document', async () => {
  assert.equal(await openOld('a.csv', 'क,ख'), false);
  assert.equal(session.state.problem, 'unsupported');
});

// ---- passwords ----

async function openLocked(password = 'राज़', text = 'गुप्त', options) {
  passwords = [password];
  return openOld('तनख़्वाह.docx', await converter.lock(docx(text), password), options);
}

test('a file with a password opens with the right one, which is asked for until it comes', async () => {
  const bytes = await converter.lock(docx('गुप्त'), 'राज़');
  passwords = ['ग़लत', 'फिर ग़लत', 'राज़'];
  assert.ok(await openOld('तनख़्वाह.docx', bytes));
  assert.deepEqual(askedPassword, [false, true, true].map((wrong) => ({ name: 'तनख़्वाह.docx', wrong })));
  assert.equal(engine.text, 'गुप्त');
  assert.equal(session.state.hasPassword, true);
});

test('giving up on the password opens nothing and is no problem', async () => {
  passwords = ['ग़लत'];
  assert.equal(await openOld('a.docx', await converter.lock(docx('क'), 'ख')), false);
  assert.equal(session.state.problem, null);
  assert.ok(!calls.includes('open'));
});

test('it is saved with its password, into the same file', async () => {
  const id = await openLocked();
  engine.type('!');
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(asked, []);
  assert.deepEqual(control.files.get(id).bytes, await converter.lock(docx('गुप्त!'), 'राज़'));
  engine.type('?');
  assert.equal(await session.save(), 'saved'); // nobody else has changed it
  assert.deepEqual(asked, []);
});

test('what does not come out of the protected file as it went in is not written', async () => {
  const id = await openLocked(), before = control.files.get(id).bytes;
  engine.type('!');
  converter.lockedBadly = true;
  assert.equal(await session.save(), 'failed');
  assert.deepEqual(control.files.get(id).bytes, before);
  assert.equal(session.state.modified, true);
});

test('the password is still there after the app was closed, and gone from the phone once the file is saved', async () => {
  const id = await openLocked();
  engine.type('!');
  await session.backup();
  const [{ id: draft }] = await drafts.list();
  session = newSession();
  await session.openDraft(draft);
  assert.equal(session.state.hasPassword, true);
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(control.files.get(id).bytes, await converter.lock(docx('गुप्त!'), 'राज़'));
  assert.deepEqual(await platform.listStore('drafts'), []);
  assert.ok(!decode(await platform.readStore('recents.json')).includes('राज़'));
});

test('a protected file goes out protected, with or without changes', async () => {
  const id = await openLocked();
  assert.deepEqual((await session.forSending()).bytes, control.files.get(id).bytes);
  engine.type('!');
  assert.deepEqual((await session.forSending()).bytes, await converter.lock(docx('गुप्त!'), 'राज़'));
});

test('a password can be set, changed and taken off, and counts as a change', async () => {
  const id = await openOne('क');
  session.setPassword('एक');
  assert.equal(session.state.hasPassword, true);
  assert.equal(session.state.modified, true);
  assert.equal(await session.save(), 'saved');
  assert.deepEqual(control.files.get(id).bytes, await converter.lock(docx('क'), 'एक'));
  session.setPassword('दो');
  await session.save();
  assert.deepEqual(control.files.get(id).bytes, await converter.lock(docx('क'), 'दो'));
  session.setPassword(null);
  assert.equal(session.state.hasPassword, false);
  await session.save();
  assert.deepEqual(control.files.get(id).bytes, docx('क'));
});

test('of a file in another format with a password the new one has it, too', async () => {
  passwords = ['राज़'];
  await openOld('m.docm', await converter.lock(withMacros(), 'राज़'));
  engine.type('!');
  answers = ['copy'];
  assert.equal(await session.save(), 'saved');
  assert.equal(asked[0][0], 'converted');
  assert.equal([...control.files.values()].at(-1).name, 'm.docx');
  assert.equal((await converter.toModern([...control.files.values()].at(-1).bytes, { ext: 'locked' }, 'राज़').then(decode)).slice(0, 5), 'docx:');
});

// ---- another file beside this one ----

test('another file is read, and this one stays as it is', async () => {
  await openOne('पहले से');
  const other = control.addFile('दूसरी.docx', docx('दूसरी')), names = [];
  control.picks = [other];
  const { name, bin } = await session.readAnother((name) => names.push(name));
  assert.deepEqual([name, decode(bin), names], ['दूसरी.docx', 'दूसरी', ['दूसरी.docx']]);
  assert.equal(engine.text, 'पहले से');
  assert.equal(session.state.name, 'रिपोर्ट');
  assert.deepEqual((await recents.list()).map(({ name }) => name), ['रिपोर्ट.docx']);
});

test('one with a password asks for it, and without it nothing happens', async () => {
  await openOne();
  const locked = control.addFile('बंद.docx', await converter.lock(docx('बंद'), 'राज़'));
  control.picks = [locked, locked];
  passwords = ['ग़लत', 'राज़'];
  assert.equal(decode((await session.readAnother(() => {})).bin), 'बंद');
  assert.equal(await session.readAnother(() => {}), null);
  assert.equal(session.state.hasPassword, false);
});

test('nobody has chosen another file', async () => {
  await openOne();
  control.picks = [];
  assert.equal(await session.readAnother(() => assert.fail('nothing was chosen')), null);
});

test('when another file cannot be read, the fault says why and this one has no problem', async () => {
  await openOne();
  control.picks = [control.addFile('टूटी.docx', encode('damaged:')), control.addFile('चित्र.docx', encode('unsupported:'))];
  await assert.rejects(session.readAnother(() => {}), { problem: 'damaged', file: 'टूटी.docx' });
  await assert.rejects(session.readAnother(() => {}), { problem: 'unsupported', file: 'चित्र.docx' });
  assert.equal(session.state.problem, null);
});

// ---- a letter to many people ----

test('a list comes from a sheet or from a document, and the letter stays as it is', async () => {
  await openOne('चिट्ठी');
  const names = [];
  control.picks = [control.addFile('लोग.csv', encode('नाम,शहर\nराम,पटना')), control.addFile('लोग.docx', docx('टेबल'))];
  const { id, ...list } = await session.readList((name) => names.push(name));
  assert.deepEqual(list, { name: 'लोग.csv', sheets: [{ name: 'सूची', rows: [['docx:csv नाम,शहर\nराम,पटना:word/document.xml']] }] });
  assert.equal((await session.readList((name) => names.push(name))).name, 'लोग.docx');
  assert.equal((await session.readList((name) => names.push(name), id)).name, 'लोग.csv'); // the same one again
  assert.deepEqual(names, ['लोग.csv', 'लोग.docx', 'लोग.csv']);
  assert.equal(engine.text, 'चिट्ठी');
  assert.equal(await session.readList(() => assert.fail('nothing was chosen')), null);
});

test('a list that cannot be read says why', async () => {
  await openOne();
  control.picks = [control.addFile('टूटी.docx', encode('damaged:'))];
  await assert.rejects(session.readList(() => {}), { problem: 'damaged', file: 'टूटी.docx' });
  await assert.rejects(session.readList(() => {}, 'no such file'), { problem: 'gone', file: undefined });
});

test('the letters come into a new file of their own', async () => {
  await openOne('प्रिय');
  engine.type(' नाम');
  const made = await session.letters('चिट्ठियाँ', ['राम', 'गीता'], { isOneEach: true });
  assert.deepEqual([made.name, made.count, onPhone(made.name)], ['चिट्ठियाँ.docx', 2, 'docx:प्रिय नाम:word/document.xml राम|गीता']);
  assert.equal(session.state.modified, true); // the letter itself is not saved
  assert.equal(onPhone('रिपोर्ट.docx'), 'docx:प्रिय:word/document.xml');
  assert.deepEqual((await recents.list()).map(({ name }) => name), ['चिट्ठियाँ.docx', 'रिपोर्ट.docx']);
});

test('the letters have the password of the letter', async () => {
  await openOne('प्रिय');
  session.setPassword('राज़');
  const { name } = await session.letters('चिट्ठियाँ', ['राम'], { isOneEach: true });
  assert.match(onPhone(name), /\|राज़\|docx:प्रिय/);
});

test('without a place there are no letters, and without people the state says so', async () => {
  await openOne();
  control.cancelCreate = true;
  assert.equal(await session.letters('चिट्ठियाँ', ['राम'], { isOneEach: true }), null);
  assert.equal(session.state.problem, null);
  control.cancelCreate = false;
  assert.equal(await session.letters('चिट्ठियाँ', [], { isOneEach: true }), null);
  assert.equal(session.state.problem, 'nobody');
});

test('a new list is a sheet that has only its head', async () => {
  await openOne();
  const { id, name } = await session.newList('सूची', ['नाम', 'शहर']);
  assert.equal(name, 'सूची.xlsx');
  assert.deepEqual(sheetsOf(await platform.readFile(id))[0].rows, [['नाम', 'शहर']]);
  assert.deepEqual((await recents.list()).map(({ type }) => type), ['cell', 'word']);
});
