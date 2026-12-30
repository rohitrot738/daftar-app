// Opening, saving and backing up one document. The rules that keep work from being lost are
// all here; the engine, the converter and the phone only do what they are told.
import { ConvertError } from '../converter/error.js';
import { formatOf, isForeign, mimeOf } from '../converter/foreign.js';
import { arrange, sectionsOf, showsOf } from '../converter/keep.js';
import { lostFeatures } from '../converter/parts.js';
import { sheetOf } from '../converter/table.js';
import { baseName, PDF, pdfName, safeName, TYPES } from '../files.js';
import { PlatformError } from '../platform.js';
import { t } from '../strings.js';

const QUIET = 3000; // a backup follows when nothing has changed for this long,
const LONGEST = 15000; // or when changes have gone on for this long

/**
 * @param {object} options
 * @param {(kind: string, data: object) => Promise<string>} options.ask puts a question to the user:
 *   'unsaved' → 'save' | 'discard' | 'stay'
 *   'heavy' the phone may have trouble with the file → 'open' | 'cancel'
 *   'readonly' the file may only be read, 'changed' another app has changed it since,
 *   'signed' somebody has signed it, and the signature is for the file as it was → 'copy' | 'cancel'
 *   'loss' {features} it has parts that the engine does not keep → 'copy' | 'cancel'
 *   'converted' {features} it is in another format, which the app does not write → 'copy' | 'cancel'
 *   'send' {features} the file that goes out will be without these parts → 'send' | 'cancel'
 * @param {(question: {name: string, wrong: boolean}) => Promise<string|null>} options.askPassword  wrong: the last one was
 */
export function createSession({ type, engine, converter, platform, drafts, recents, ask, askPassword }) {
  let id = newId(); // of the backup
  let file = null; // where it is on the phone; null for a new document
  let original = null; // {digest, parts, counts, ext, isSigned} of that file when it was opened or last saved. counts: what the engine had. ext: only of another format
  let password; // of that file, or the one that it gets
  let kept; // what the engine does not carry (converter/keep.js)
  let closed = false;
  let saving = null;
  let listener = () => {};
  const state = { name: '', file: null, modified: false, saving: false, problem: null, backupFailed: false, hasPassword: false };

  function keep(ofFile) {
    kept = ofFile;
    if (type !== 'slide') return;
    engine.openOwnShows(showsOf(kept));
    engine.openSections(sectionsOf(kept));
  }

  /** The document at this moment, and what belongs to it that the engine does not carry. */
  const content = () => ({ bin: engine.bytes(), kept: type === 'slide' ? arrange(kept, { count: engine.slides().length, shows: engine.ownShows(), sections: engine.sections() }) : kept });

  function show(changes) {
    Object.assign(state, changes, { file, modified: engine.isModified(), hasPassword: password !== undefined });
    listener(state);
  }

  // ---- opening ----

  async function open(load) {
    try {
      if (await load() === false) return false; // nobody wants it any more
    } catch (error) {
      if (!closed) show({ problem: problemOf(error) });
      return false;
    }
    engine.onChange(changed);
    show({ problem: null });
    return true;
  }

  const openNew = (name, bin, ofTemplate) => open(async () => {
    await engine.open(bin, {});
    keep(ofTemplate);
    state.name = name;
  });

  const openFile = (info) => open(async () => {
    const found = await platform.readFile(info.id);
    const modern = await modernOf(info.name, found);
    if (!modern) return false;
    const { bytes, ext } = modern;
    if (converter.isHeavy(bytes, type) && await ask('heavy', { name: info.name }) !== 'open') return false;
    const { bin, media, parts, kept: ofFile } = await converter.toEditor(bytes, type);
    if (await engine.open(bin, media) === false) return false;
    keep(ofFile);
    file = info;
    ({ password } = modern);
    original = { digest: await digest(found), parts, counts: engine.counts(), ext, isSigned: engine.isSigned?.() };
    state.name = baseName(info.name);
    if (!info.passing) await recents.add(info, type).catch(() => {});
  });

  /**
   * The docx, xlsx or pptx that the engine can take, once the person has given the right password.
   * @param {string[]} [types]  what it may be
   * @returns {Promise<{bytes: Uint8Array, ext?: string, password?: string}|null>} ext: of a file in another format. null: they have no password
   */
  async function modernOf(name, bytes, types = [type]) {
    const format = formatOf(name, bytes);
    if (format?.type && !types.includes(format.type)) throw new ConvertError('unsupported', `this is a ${format.type}, not a ${types.join(' or a ')}`);
    if (!format || !isForeign(format.ext)) return { bytes };
    for (let given, wrong = false; ;) {
      try {
        const modern = await converter.toModern(bytes, format, given);
        const { ext } = format.ext === 'locked' ? formatOf(name, modern) ?? {} : format; // what was protected can be anything again
        return { bytes: modern, password: given, ...(ext && isForeign(ext) && { ext }) };
      } catch (error) {
        if (!['password', 'wrongPassword'].includes(error.code)) throw error;
        wrong = error.code === 'wrongPassword';
      }
      given = await askPassword({ name, wrong });
      if (given === null) return null;
    }
  }

  /**
   * Something of another file.
   * @param {(name: string) => void} chosen  as soon as it is known which one
   * @param {string[]} types  what it may be
   * @param {(bytes: Uint8Array) => Promise<object>} take  gets the docx, xlsx or pptx
   * @param {string} [id]  of a file that was chosen before. Without it the person chooses one
   * @returns {Promise<{id: string, name: string}|null>} with what take() gives. null: they have gone back
   * @throws an error with a `problem`, like the state has one
   */
  async function another(chosen, types, take, id) {
    let info;
    try {
      info = await (id ? platform.describeFile(id) : platform.pickFile('document'));
      if (!info && id) throw new PlatformError('gone');
      if (!info) return null;
      chosen(info.name);
      const modern = await modernOf(info.name, await platform.readFile(info.id), types);
      return modern && { id: info.id, name: info.name, ...await take(modern.bytes) };
    } catch (error) {
      throw Object.assign(error, { problem: problemOf(error), file: info?.name });
    }
  }

  /** @returns {Promise<{id: string, name: string, bin: Uint8Array, media: Record<string, Uint8Array>, designs: object[]}|null>} as the engine takes it, and for addDesigns(). See another() */
  const readAnother = (chosen) => another(chosen, [type], async (bytes) => {
    const { bin, media, kept: { designs } } = await converter.toEditor(bytes, type);
    return { bin, media, designs };
  });

  /** What the engine does not carry of themes that come from another file. */
  function addDesigns(designs) {
    kept = { settings: {}, ...kept, designs: [...kept?.designs ?? [], ...designs.filter(({ id }) => !kept?.designs?.some((known) => known.id === id))] };
  }

  /** @returns {Promise<{id: string, name: string, sheets: object[]}|null>} a list of people: a sheet, or a table in a document. See another() and list.js */
  const readList = (chosen, id) => another(chosen, ['cell', 'word'], async (bytes) => ({ sheets: await converter.toList(bytes) }), id);

  const openDraft = (draftId) => open(async () => {
    const draft = await drafts.read(draftId);
    if (!draft) throw new ConvertError('damaged', 'the backup is gone');
    await engine.open(draft.bin, draft.media);
    id = draftId;
    ({ file, original, password, name: state.name } = draft);
    keep(draft.kept);
    engine.markUnsaved();
  });

  // ---- backups ----

  let timer = null, changingSince = null;
  let storing = Promise.resolve(); // one after the other: they write to the same place

  function changed() {
    show({});
    if (closed) return;
    changingSince ??= Date.now();
    clearTimeout(timer);
    timer = setTimeout(backup, Math.min(QUIET, changingSince + LONGEST - Date.now()));
  }

  function store(now, media) {
    storing = storing.catch(() => {}).then(() => drafts.write({ id, type, name: state.name, file, original, password, ...now, media }));
    return storing;
  }

  function forget() {
    storing = storing.catch(() => {}).then(() => drafts.remove(id));
    return storing.catch(() => {});
  }

  async function backup() {
    clearTimeout(timer);
    changingSince = null;
    if (closed || saving) return;
    if (!engine.isModified()) {
      await forget();
      return;
    }
    try {
      await store(content(), await engine.media());
      if (state.backupFailed) show({ backupFailed: false });
    } catch {
      show({ backupFailed: true });
    }
  }

  /**
   * After a fault in the engine: finishes the open cell, which only works right when the fault is
   * reported, for the engine takes no changes after that. Then backs up what the engine still gives.
   * @returns {Promise<{query: object, complete: boolean}>} query: how the page opens the work again.
   *   complete: with every change
   */
  async function recover() {
    let complete;
    try {
      complete = engine.finishTyping();
    } catch {
      complete = false;
    }
    await saving;
    clearTimeout(timer);
    closed = true;
    if (engine.isModified()) {
      try {
        const now = content(), media = await engine.media();
        await reopen(await converter.fromEditor(now.bin, media, type, now.kept)); // the last backup must not give way to something broken
        await store(now, media);
      } catch {
        complete = false;
      }
    } else {
      await forget();
    }
    const isStored = (await drafts.list()).some((draft) => draft.id === id);
    return { complete, query: isStored ? { draft: id } : file ? { file: file.id } : { new: '' } };
  }

  // ---- saving ----

  function save({ elsewhere = false } = {}) {
    saving ??= write(elsewhere).finally(() => {
      saving = null;
      state.saving = false;
      changed(); // a backup that came due meanwhile was put off
    });
    return saving;
  }

  async function write(elsewhere) {
    if (!engine.finishTyping()) return 'cancelled';
    const wasModified = engine.isModified();
    if (file && !wasModified && !elsewhere) return 'saved';

    const undone = async () => (wasModified ? engine.markUnsaved() : forget());
    try {
      const now = content(), counts = engine.counts(), secret = password;
      engine.markSaved(); // of this moment; what is typed from now on is unsaved again
      show({ saving: true, problem: null });
      const media = await engine.media();
      await store(now, media);
      const bytes = await converter.fromEditor(now.bin, media, type, now.kept);
      const { parts } = await reopen(bytes);
      const target = await choosePlace(parts, elsewhere);
      if (!target) {
        await undone();
        return 'cancelled';
      }
      const written = await protect(bytes, secret);
      await platform.writeFile(target.id, written);
      file = target;
      original = { digest: await digest(written), parts, counts };
      show({ name: baseName(target.name) });
      await recents.add(target, type).catch(() => {});
      if (!engine.isModified()) await forget();
      return 'saved';
    } catch (error) {
      await undone();
      show({ problem: problemOf(error) });
      return 'failed';
    }
  }

  async function reopen(bytes) {
    try {
      return await converter.toEditor(bytes, type);
    } catch (error) {
      throw new ConvertError(error.code === 'memory' ? 'memory' : 'failed', `the new file does not open: ${error.message}`);
    }
  }

  /** Puts the password on, if there is one, and makes sure that it opens the file again. */
  async function protect(bytes, secret) {
    if (secret === undefined) return bytes;
    const locked = await converter.lock(bytes, secret);
    const inside = await converter.toModern(locked, { ext: 'locked', type }, secret);
    if (await digest(inside) !== await digest(bytes)) throw new ConvertError('failed', 'the password does not give the same file back');
    return locked;
  }

  /** @param {string|null} value  null: none */
  function setPassword(value) {
    password = value ?? undefined;
    engine.markUnsaved();
    changed();
  }

  /** The file to write to, or null when the user decided against it. */
  async function choosePlace(parts, elsewhere) {
    const { mime } = TYPES[type];
    if (!file) return platform.createFile(safeName(state.name, type), mime);
    if (!elsewhere) {
      const reason = await reasonAgainst(parts);
      if (!reason) return file;
      const [kind, data] = reason;
      if (await ask(kind, { name: file.name, ...data }) !== 'copy') return null;
    }
    return platform.createFile(safeName(original.ext ? state.name : t('copyName', { name: state.name }), type), mime);
  }

  /** What a new file lacks that the old one had. */
  const lostIn = (parts) => lostFeatures(original.parts, parts, [original.counts, engine.counts()]);

  /** Why the file must not be overwritten. */
  async function reasonAgainst(parts) {
    const features = lostIn(parts);
    if (original.ext) return ['converted', { features }];
    if (!file.writable) return ['readonly', {}];
    if (await digest(await platform.readFile(file.id)) !== original.digest) return ['changed', {}];
    if (original.isSigned) return ['signed', {}];
    return features.length ? ['loss', { features }] : null;
  }

  // ---- what goes out ----

  /**
   * Makes something of the document as it is on the screen. Saves nothing.
   * @returns {Promise<{name: string, mime: string, bytes: Uint8Array}|null>} null: the person does not want it,
   *   or state.problem says why there is none
   */
  async function prepare(action) {
    await saving;
    show({ problem: null });
    if (!engine.finishTyping()) return null;
    try {
      return await action();
    } catch (error) {
      show({ problem: problemOf(error) });
      return null;
    }
  }

  const forSending = () => prepare(async () => {
    const { mime } = TYPES[type];
    if (file && !engine.isModified()) { // then nothing of it is lost
      const bytes = await platform.readFile(file.id).catch(() => null);
      if (bytes && await digest(bytes) === original.digest) return { name: file.name, mime: original.ext ? mimeOf(original.ext) : mime, bytes };
    }
    const now = content();
    const bytes = await converter.fromEditor(now.bin, await engine.media(), type, now.kept);
    const { parts } = await reopen(bytes);
    const features = original ? lostIn(parts) : [];
    if (features.length && await ask('send', { name: state.name, features }) !== 'send') return null;
    return { name: safeName(state.name, type), mime, bytes: await protect(bytes, password) };
  });

  const pdf = () => (type === 'pdf' ? forSending() : prepare(async () => {
    const pages = engine.pages(safeName(state.name, type));
    return { name: pdfName(state.name), mime: PDF, bytes: await converter.toPdf(pages, await engine.media(), engine.fonts()) };
  }));

  /**
   * The file for people with another program, or as a template. It never has the password.
   * @param {'odt'|'rtf'|'txt'|'dotx'|'ods'|'csv'|'xltx'|'odp'|'ppsx'|'potx'} ext
   */
  const as = (ext) => prepare(async () => {
    const name = `${baseName(safeName(state.name, type))}.${ext}`, mime = mimeOf(ext);
    if (ext === 'txt' || ext === 'csv') return { name, mime, bytes: new TextEncoder().encode(`\ufeff${ext === 'txt' ? engine.plainText() : engine.sheetText()}`) }; // Windows needs the sign at the beginning
    const now = content(), { bin, charts } = ['odt', 'rtf', 'odp'].includes(ext) ? await engine.plainer() : { bin: now.bin };
    return { name, mime, bytes: await converter.toOther(await converter.fromEditor(bin, await engine.media(), type, now.kept), type, ext, charts) };
  });

  // ---- a letter to many people ----

  /**
   * Asks where to put a new file, and writes it. This document stays as it is.
   * @returns {Promise<{id: string, name: string}|null>} null: nowhere
   */
  async function writeNew(name, bytes, ofType) {
    const target = await platform.createFile(safeName(name, ofType), TYPES[ofType].mime);
    if (!target) return null;
    await platform.writeFile(target.id, bytes);
    await recents.add(target, ofType).catch(() => {});
    return target;
  }

  /**
   * Makes a file with a letter to each of these people, from the document as it is on the screen.
   * @param {string} name
   * @param {import('../converter/letter-fields.js').Receiver[]} people
   * @param {{isOneEach: boolean}} options  see letters.js
   * @returns {Promise<{id: string, name: string, count: number}|null>} null: as for prepare()
   */
  const letters = (name, people, options) => prepare(async () => {
    const now = content();
    const { bytes, count } = await converter.letters(await converter.fromEditor(now.bin, await engine.media(), type, now.kept), people, options);
    const target = await writeNew(name, await protect(bytes, password), type);
    return target && { id: target.id, name: target.name, count };
  });

  /** A sheet for a new list. It only has the names of the columns. */
  const newList = (name, columns) => prepare(() => writeNew(name, sheetOf([columns]), 'cell'));

  // ---- leaving ----

  /** @returns {Promise<boolean>} whether the page may go */
  async function leave() {
    await saving; // it has marked everything as saved, but may not have written it yet
    show({ problem: null });
    if (engine.finishTyping() && !engine.isModified()) return close();
    const answer = await ask('unsaved', { name: state.name });
    if (answer === 'discard') return close();
    return answer === 'save' && await save() === 'saved' && !engine.isModified();
  }

  async function close() {
    closed = true;
    clearTimeout(timer);
    await forget();
    return true;
  }

  return {
    openNew,
    openFile,
    readAnother,
    addDesigns,
    readList,
    letters,
    newList,
    openDraft,
    /** @returns {Promise<'saved'|'cancelled'|'failed'>} */
    save: () => save(),
    async saveCopy() {
      await saving;
      return save({ elsewhere: true });
    },
    setPassword,
    forSending,
    pdf,
    as,
    backup,
    recover,
    leave,
    /** The person has gone back while the file was opening. What breaks off from now on is no problem. */
    giveUp() { closed = true; },
    state,
    onState(fn) { listener = fn; },
  };
}

function problemOf(error) {
  if (error instanceof ConvertError || error instanceof PlatformError) return error.code;
  console.error(error);
  return 'failed';
}

const newId = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;

async function digest(bytes) {
  return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', bytes)), (byte) => byte.toString(16).padStart(2, '0')).join('');
}
