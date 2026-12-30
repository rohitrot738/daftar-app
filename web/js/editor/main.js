// The editor page. Its address says what to open: ?type=word|cell|slide and new=1, file=<id> or draft=<id>.
import { createConverter } from '../converter/client.js';
import { createDrafts } from '../drafts.js';
import { TYPES } from '../files.js';
import { getPlatform } from '../platform.js';
import { openFound } from '../opening.js';
import { createRecents } from '../recents.js';
import { createSettings } from '../settings.js';
import { setLanguage, t } from '../strings.js';
import { ask, askPassword, closeTopmost, make, openSheet, showTexts, toast } from '../ui.js';
import { createEngine } from './engine.js';
import { openFileSheet } from './file-sheet.js';
import { createFileWork } from './file-work.js';
import { chooseMedia, chooseShortSound } from './media.js';
import { choosePicture, choosePictures } from './pictures.js';
import { createCopying } from './copying.js';
import { isOff, whyOff } from './lock.js';
import { askUntilRight } from './protect-dialogs.js';
import { createPost, readList } from './mail-files.js';
import { openLink } from './open-link.js';
import { stopPath } from './path-drawing.js';
import { createPopup } from './popup.js';
import { createSearch } from './search.js';
import { createSession } from './session.js';
import { createCellChecks } from './cell-checks.js';
import { createFormulaHelp } from './sheet-help.js';
import { kindOfProblem } from './problems.js';
import { createSheetTabs } from './sheet-tabs.js';
import { createSlideShow } from './slide-show.js';
import { createToolbar } from './toolbar.js';
import { createCellTools } from './tools-cell.js';
import { createSlideTools } from './tools-slide.js';
import { createWordTools } from './tools-word.js';

const $ = (id) => document.getElementById(id);
const query = new URLSearchParams(location.search);
const type = query.get('type');

const goHome = () => location.replace('/index.html');

let session; // as soon as the engine is there
const platform = await getPlatform();
function giveUp() {
  session?.giveUp();
  goHome();
}
platform.onBack(() => { // while the file opens
  if (!closeTopmost()) giveUp();
  return true;
});
platform.onReceived(giveUp); // the first page opens it
const settings = createSettings(platform);
setLanguage(await settings.get('language'));
showTexts();

// ---- questions ----

const button = (id) => ({ id, label: t(`button.${id}`) });
const ANSWERS = { heavy: ['open', 'cancel'], unsaved: ['save', 'discard', 'stay'], readonly: ['copy', 'cancel'], changed: ['copy', 'cancel'], converted: ['copy', 'cancel'], loss: ['copy', 'cancel'], send: ['send', 'cancel'] };

function askBefore(kind, { name, features = [] }) {
  const values = { name, format: TYPES[type].ext, features: features.map((feature) => t(`feature.${feature}`)).join(', ') };
  const more = kind === 'converted' && features.length ? ` ${t('ask.converted.without', values)}` : '';
  return ask({ title: t(`ask.${kind}`), text: t(`ask.${kind}.text`, values) + more, buttons: ANSWERS[kind].map(button) });
}

async function askForPassword({ name, wrong }) {
  const { answer, password } = await askPassword({ title: t('password.needed'), text: wrong ? t('password.wrong', { name }) : t('password.needed.text', { name }), buttons: ['open', 'cancel'].map(button) });
  return answer === 'open' ? password : null;
}

/** @param {string} yes  the button that says yes */
const agrees = async (question, yes, values) => await ask({
  title: t(`ask.${question}`, values), text: t(`ask.${question}.text`), buttons: [yes, 'keep'].map(button),
}) === yes;

/** One column is chosen. @returns {Promise<'widen'|'onlyChosen'|null>} whether the cells beside it go along */
async function askWide() {
  const answer = await ask({ title: t('ask.widen'), text: t('ask.widen.text'), buttons: ['widen', 'onlyChosen', 'cancel'].map(button) });
  return answer === 'cancel' ? null : answer;
}

/** What the engine asks, by its names, and the names of our words for it. */
const QUESTIONS = { ConfirmReplaceRange: 'replace', ConfirmReplaceFormulaInTable: 'headFormulas' };

// ---- state ----

function statusOf({ file, modified, saving, backupFailed }) {
  if (saving) return 'saving';
  if (backupFailed) return 'noBackup';
  if (modified) return 'unsaved';
  return file ? 'saved' : 'new';
}

const can = { undo: false, redo: false };
/** In a file that is only for reading the engine takes nothing back. */
function showHistory() {
  const isReading = ['readOnly', 'viewing', 'reading', 'letter'].includes(tools.state.now.lock);
  for (const id of ['undo', 'redo']) $(id).ariaDisabled = String(!can[id] || isReading);
}

function showState(state) {
  const status = statusOf(state), { tracking, lock, waits, refused } = tools.state.now;
  $('name').textContent = state.name;
  $('status').textContent = [t(`status.${status}`), ...(lock ? [t(`status.${lock}`)] : tracking ? [t('status.tracking')] : []), ...(refused?.sheet ? [t('status.sheet')] : []), ...(waits ? [t('status.waits')] : [])].join(', ');
  $('file').dataset.status = status;
  showHistory();
}

// ---- saving and leaving ----

let running = null; // a save and the message about it
let leaving = false;

function save(action) {
  return running = attempt(action).finally(() => { running = null; });
}

async function attempt(action) {
  const result = await action();
  if (result === 'saved') {
    toast(t('saved'));
    recent = await recents.list();
  }
  if (result === 'failed') await explain();
}

async function saveCopy() {
  await running;
  await save(session.saveCopy);
}

async function explain() {
  const { problem, name } = session.state;
  const elsewhere = problem === 'gone' || problem === 'readonly';
  const answer = await ask({ title: t('notSaved', { name }), text: t(`save.${problem}`), buttons: (elsewhere ? ['copy', 'cancel'] : ['ok']).map(button) });
  if (answer === 'copy') await attempt(session.saveCopy);
}

/** @param {() => void} go  where to */
async function leave(go) {
  if (leaving) return;
  leaving = true;
  await running;
  if (await session.leave()) return go();
  leaving = false;
  await platform.received(); // a file from another app has to come again: this one stays
  if (session.state.problem) await explain();
}

/** The engine has met a fault of its own and takes no more changes. */
async function openAgain() {
  const { query, complete } = await session.recover();
  const answer = await ask({
    title: t('ask.fault'), text: complete ? t('ask.fault.text') : t('ask.fault.lost'), buttons: [button('again'), button('home')],
  });
  if (answer === 'again') location.replace(`?${new URLSearchParams({ type, ...query })}`);
  else goHome();
}

// ---- buttons ----

/** @param {object} [box] the empty box of a slide that it is for */
async function addPicture(box) {
  try {
    const picture = await choosePicture(platform);
    if (picture) await engine.addPicture(picture, box);
  } catch {
    toast(t('noPicture'));
  }
}

/** Several pictures at once, each on a slide of its own. */
async function addPictureSlides() {
  const { pictures, areAll } = await choosePictures(platform);
  if (pictures.length) await engine.addPictureSlides(pictures);
  if (!areAll) toast(pictures.length ? t('noPictures') : t('noPicture'));
}

/** @param {'video'|'sound'} kind */
async function addMedia(kind) {
  try {
    const media = await chooseMedia(platform, kind);
    if (!media) return;
    await engine.addMedia(media);
    if (!media.isForOffice) toast(t('mediaForPhone'));
  } catch (error) {
    toast(error.code === 'large' ? t('mediaTooLarge') : t('noMedia'));
  }
}

/** For a transition. See chooseShortSound() */
async function chooseSound() {
  try {
    return await chooseShortSound(platform);
  } catch (error) {
    toast(error.code === 'large' ? t('soundTooLong') : t('noMedia'));
    return null;
  }
}

/** Saves sound or a video of the presentation as a file of its own. */
async function keepMedia({ film, ending, isVideo }) {
  const file = await platform.createFile(`${isVideo ? t('media.video') : t('media.sound')}.${ending}`, film.type || 'application/octet-stream');
  if (!file) return;
  try {
    await platform.writeFile(file.id, new Uint8Array(await film.arrayBuffer()));
    toast(t('mediaSaved'));
  } catch {
    toast(t('mediaNotSaved'));
  }
}

/** Saves a picture of its own that was a part of the file. */
async function keepPicture(address) {
  const picture = await (await fetch(address)).arrayBuffer();
  const file = await platform.createFile(`${t('picture.name')}.png`, 'image/png');
  if (!file) return;
  try {
    await platform.writeFile(file.id, new Uint8Array(picture));
    toast(t('pictureSaved'));
  } catch {
    toast(t('pictureNotSaved'));
  }
}

/** Closing the sheet calls it off, as long as nothing has changed. */
async function compare(isCombining, what) {
  const isDone = await withAnother(t('compare.waiting'), (other) => {
    engine.finishTyping();
    return engine.compare(other, { what, isCombining, mayAccept: () => agrees('accept', 'accept') });
  });
  if (isDone) toast(engine.changes().length ? t('compare.found') : t('compare.same'));
}

/**
 * Lets the person choose another file of the same type and does something with it.
 * @param {string} waiting  what stands there until it is done
 * @param {(other: object) => Promise<unknown>} act  gets what session.readAnother() gives
 * @returns {Promise<unknown>} what act() gives, or undefined when nothing has come of it
 */
async function withAnother(waiting, act) {
  const text = make('p', { className: 'waiting', role: 'status', textContent: waiting });
  let close = () => {}, result, problem = null;
  try {
    const other = await session.readAnother(() => { close = openSheet(waiting, text); });
    if (other && text.isConnected) result = await act(other);
  } catch (error) {
    if (!error.problem) throw error; // of the engine, see openAgain()
    if (text.isConnected || !error.file) problem = error;
  } finally {
    if (text.isConnected) close();
  }
  if (problem) await ask({ title: problem.file ? t('notOpened', { name: problem.file }) : t('fileNotOpened'), text: t(`open.${problem.problem}`), buttons: [button('ok')] });
  return result;
}

/** @param {string|null} id  of a theme of the app, or null for that of another presentation on the phone  @param {boolean} isAll  not only for the chosen slides */
async function takeDesign(id, isAll) {
  const put = async ({ designs, ...file }) => {
    session.addDesigns(designs);
    await engine.setDesign(file, isAll);
  };
  if (!id) return withAnother(t('design.waiting'), put);
  const [bin, more] = await Promise.all([fetch(`/designs/${id}.bin`), fetch(`/designs/${id}.json`)]), { designs, media } = await more.json();
  return put({ designs, bin: new Uint8Array(await bin.arrayBuffer()), media: Object.fromEntries(media.map(([name, content]) => [name, Uint8Array.from(atob(content), (letter) => letter.charCodeAt(0))])) });
}

/** Who writes comments and makes changes: the person gives the name once. */
const writer = {
  name: await settings.get('writer') ?? '',
  rename(name) {
    writer.name = name;
    engine.setWriter(name || t('writer.unknown'));
    settings.set('writer', name);
  },
};

/** The page of a document on the screen, for all files. */
const paper = {
  isDark: await settings.get('darkPage') === true,
  turn(isDark) {
    paper.isDark = isDark;
    engine.setDark(isDark);
    settings.set('darkPage', isDark);
  },
};

/** The line above the cells, for all files. While a cell is open it is there in any case: it has the buttons that end that. */
const line = {
  isShown: await settings.get('formulaLine') !== false,
  show(isShown) {
    line.isShown = isShown;
    document.documentElement.dataset.line = isShown;
    settings.set('formulaLine', isShown);
  },
};

/** The pens as the person has set them, for all files. */
const pens = { kept: await settings.get('pens'), keep: (now) => settings.set('pens', now) };

const openOther = (type, file) => leave(() => location.replace(`?${new URLSearchParams({ type, file })}`));

/** What the menu "file" can do. */
const fileMenu = () => ({
  ...work,
  state: session.state,
  save: () => running ?? save(session.save),
  saveCopy,
  recent: () => recent.filter(({ id }) => id !== session.state.file?.id),
  async openRecent({ id, type, name }) {
    if (await platform.describeFile(id)) openOther(type, id);
    else toast(t('missing', { name }));
  },
  openNew: (type) => leave(() => location.replace(`?${new URLSearchParams({ type, new: 1 })}`)),
  openAnother: () => openFound(platform, () => platform.pickFile('document'), (type, { id }) => openOther(type, id), { isTrusted: false }),
  close: () => leave(goHome),
});

/** Of a sheet from a large screen nearly all may stay in place here, and then nothing can be moved. */
const tellOfRoom = () => engine.sheetView($('menu').offsetHeight).hasRoom || toast(t('freeze.noRoom'));

const createTools = {
  word() {
    const phoneView = $('holder').clientWidth < 600; // on a wider screen a page can be read as it is
    if (phoneView) engine.setPhoneView(true);
    if (paper.isDark) engine.setDark(true);
    return createWordTools(engine, { phoneView, paper, addPicture, choosePicture: () => choosePicture(platform), keepPicture, search: search.open, copying, writer, compare, post, file: fileMenu(), pens });
  },
  async cell() {
    const functionTexts = await import('../function-texts.js'), used = { last: await settings.get('functions') ?? [], keep: (names) => settings.set('functions', names) };
    const tools = createCellTools(engine, {
      functionTexts, usedFunctions: used,
      search: search.open, copying, file: fileMenu(), addPicture, choosePicture: () => choosePicture(platform), keepPicture,
      mayMerge: () => agrees('merge', 'merge'), mayDelete: (name) => agrees('deleteSheet', 'delete', { name }), mayReplace: () => agrees('replace', 'ok'), askWide,
      readList: () => readList(session), writer, line,
    });
    document.documentElement.dataset.line = line.isShown;
    tools.state.onChange(({ editing, isFormula }) => { Object.assign(document.documentElement.dataset, { editing, formula: isFormula }); });
    createSheetTabs($('tabs'), engine, () => toolbar.openPage(tools.pages.sheet()), tools.state);
    createFormulaHelp({ helps: $('helps'), hint: $('hint') }, engine, functionTexts);
    $('functions').onclick = () => toolbar.openPage(tools.pages.functions());
    $('formula').placeholder = t('formula');
    $('cancel').onclick = engine.cancelTyping;
    $('done').onclick = engine.finishTyping;
    $('formula-row').onmousedown = (event) => event.target === $('formula') || event.preventDefault();
    engine.on('asc_onActiveSheetChanged', tellOfRoom);
    engine.on('asc_onConfirmAction', async (kind, answer) => {
      if (kind !== engine.Asc.c_oAscConfirm.ConfirmChangeProtectRange) return answer(await agrees(QUESTIONS[Object.keys(QUESTIONS).find((name) => engine.Asc.c_oAscConfirm[name] === kind)] ?? 'change', 'ok'));
      const isRight = await askUntilRight({ title: t('openCell.ask'), text: t('openCell.text'), yes: 'open' }, engine.openCell);
      answer(isRight, !isRight);
    });
    return tools;
  },
  slide: () => createSlideTools(engine, { holder: $('holder'), writer, addPicture, addPictureSlides, addMedia, keepMedia, choosePicture: () => choosePicture(platform), takeDesign, chooseSound, keepPicture, search: search.open, openPage: (part) => toolbar.openPage(part), copying, file: fileMenu(), startShow: createSlideShow(engine, platform) }),
};

// ---- opening ----

/** @returns {Promise<{opened: boolean, name?: string, problem?: string|null}>} problem: why not. null: nobody wants it any more */
async function open() {
  if (query.has('draft')) return { opened: await session.openDraft(query.get('draft')), name: session.state.name };
  if (query.has('new')) {
    const name = t(`new.${type}`);
    const [blank, kept] = await Promise.all([fetch(`/blank/${type}.bin`), fetch(`/blank/${type}.json`)]);
    return { opened: await session.openNew(name, new Uint8Array(await blank.arrayBuffer()), await kept.json()), name };
  }
  const file = await platform.describeFile(query.get('file'));
  $('cover-name').textContent = file?.name ?? '';
  if (!file) return { opened: false, problem: 'gone' };
  return { opened: await session.openFile(file), name: file.name };
}

function start() {
  $('cover').hidden = true;
  tools.state.onChange(() => showState(session.state));
  const pages = Object.fromEntries(Object.entries(tools.pages ?? {}).map(([id, page]) => [id, () => toolbar.openPage(page())]));
  const open = (address) => address && openLink(platform, address);
  if (type !== 'cell') engine.on('asc_onHyperlinkClick', open); // of a file that is only read. A tap on a cell shows the menu instead
  const popup = createPopup(engine, { ...copying, ...pages, open: () => open(engine.followLink()) }, (needs) => !isOff({ needs }, tools.state.now), $('holder'));
  const checks = type === 'cell' ? createCellChecks(engine, $('holder')) : null;
  if (type === 'cell') {
    const openPage = (page) => { popup.close(); toolbar.openPage(page); };
    engine.on('asc_onSetAFDialog', (options) => { // the button of a filter was touched
      engine.takeFilter(options);
      openPage(tools.pages.filter());
    });
    engine.on('asc_onValidationListMenu', () => openPage(tools.pages.values())); // and that of a list
    tellOfRoom();
  }
  engine.on('asc_onError', (code, level, about) => {
    const { EditingError, DataValidate } = engine.Asc.c_oAscError.ID;
    if (code === EditingError) openAgain();
    else if (code === DataValidate) checks.refuse(about);
    else toast(t(`problem.${kindOfProblem(engine.Asc, code)}`, { code }));
  });
  for (const id of ['undo', 'redo']) $(id).onclick = () => $(id).ariaDisabled === 'true' || engine[id]();
  $('save').onclick = () => running ?? save(session.save);
  $('file').onclick = () => openFileSheet(work, session.state, saveCopy);
  $('back').onclick = () => leave(goHome);
  // A tap on a button must not take the keyboard away from the document.
  document.querySelector('header').onmousedown = (event) => event.preventDefault();
  platform.onBack(() => {
    if (!closeTopmost() && !stopPath() && !popup.close() && !search.close() && !toolbar.back()) leave(goHome);
    return true;
  });
  platform.onReceived(() => leave(goHome));
  platform.onPause(() => {
    engine.finishTyping();
    session.backup();
  });
}

const engine = await createEngine({ type, holder: $('holder'), formulaInput: $('formula') });
engine.setWriter(writer.name || t('writer.unknown'));
const recents = createRecents(platform);
let recent = []; // the files of the last time
session = createSession({
  type, engine, platform, converter: createConverter(), drafts: createDrafts(platform), recents, ask: askBefore, askPassword: askForPassword,
});
engine.onHistory((now) => {
  Object.assign(can, now);
  showHistory();
});
const work = createFileWork({ session, platform, settled: async () => { await running; } });
const post = createPost({ session, settings, last: await settings.get('list'), sender: await settings.get('sender'), openOther });
const search = createSearch($('search'), engine, type, () => (isOff({}, tools.state.now) ? whyOff({}, tools.state.now) : undefined)), copying = createCopying(engine, platform);
const tools = await createTools[type]();
session.onState(showState);
const toolbar = createToolbar({ bar: $('toolbar'), panel: $('panel'), menu: $('menu'), file: $('holder') }, tools, engine);

const { opened, name, problem = session.state.problem } = await open();
if (opened) {
  recent = await recents.list();
  start();
} else {
  if (problem) await ask({ title: name ? t('notOpened', { name }) : t('fileNotOpened'), text: t(`open.${problem}`), buttons: [button('home')] });
  goHome();
}
