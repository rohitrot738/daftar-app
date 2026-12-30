// The page of a PDF. Its address says which one: ?type=pdf and file=<id> or draft=<id>.
import { createConverter } from '../converter/client.js';
import { createDrafts } from '../drafts.js';
import { createClip } from '../editor/clip.js';
import { createFileWork } from '../editor/file-work.js';
import { openLink } from '../editor/open-link.js';
import { button, createQuestions, createSaving, statusOf } from '../editor/saving.js';
import { createSearch } from '../editor/search.js';
import { createSession } from '../editor/session.js';
import { baseName } from '../files.js';
import { getPlatform } from '../platform.js';
import { createRecents } from '../recents.js';
import { createSettings } from '../settings.js';
import { setLanguage, t } from '../strings.js';
import { ask, closeTopmost, make, showTexts, toast } from '../ui.js';
import { createDocument } from './document.js';
import { showEarly } from './early.js';
import { fontFiles, fontFor, loadViewer, openPdf } from './engine.js';
import { createFingers } from './fingers.js';
import { createForm } from './form.js';
import { createFrame } from './frame.js';
import { OVER, createLooks } from './looks.js';
import { createPen } from './pen.js';
import { createPictures } from './pictures.js';
import { createPlaces } from './places.js';
import { createPopup } from './popup.js';
import { openAbout, openContents, openFileSheet, openMarks, openPages } from './sheets.js';
import { createSigns } from './signs.js';
import { createTalk } from './talk.js';
import { createTools } from './tools.js';
import { createWriting } from './write.js';

const $ = (id) => document.getElementById(id);
const type = 'pdf', query = new URLSearchParams(location.search);
const goHome = () => location.replace('/index.html');
const pictures = createPictures({ pickFont: fontFor }); // all three get ready side by side: this one, the engine, and the file
loadViewer().catch(() => {}); // whoever needs it hears of a fault

let session, pdf = null, early, lastPage = 0; // pdf: as soon as the file is open. early: what is seen of it before. lastPage: where somebody was in it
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
$('back').onclick = giveUp;
const settings = createSettings(platform), places = createPlaces(platform), questions = createQuestions(type);
setLanguage(await settings.get('language'));
showTexts();
let isDark = Boolean(await settings.get('pdfNight'));
const showNight = () => document.documentElement.toggleAttribute('data-night', isDark);
showNight();

const can = { undo: false, redo: false };
function showState(state) {
  const status = statusOf(state);
  for (const element of document.querySelectorAll('[data-name]')) element.textContent = state.name;
  $('status').textContent = t(`status.${status}`);
  $('file').dataset.status = status;
  Object.assign(can, pdf?.can());
  for (const id of ['undo', 'redo']) $(id).ariaDisabled = String(!can[id]);
}

const { engine, converter } = createDocument(async (bytes, password) => {
  const askPassword = (wrong) => questions.askPassword({ name: session.state.file?.name ?? $('cover-name').textContent, wrong });
  pdf = await openPdf({
    holder: $('holder'), bytes, password, askPassword, pictures,
    onPages(pages) { early = showEarly({ cover: $('cover'), holder: $('holder'), pictures, pages, first: lastPage }); },
  });
  return pdf;
}, createConverter(), fontFiles);
session = createSession({ type, engine, converter, platform, drafts: createDrafts(platform), recents: createRecents(platform), ...questions });

/** @returns {Promise<{opened: boolean, name?: string, problem?: string|null}>} problem: why not. null: nobody wants it any more */
async function open() {
  if (query.has('draft')) return { opened: await session.openDraft(query.get('draft')), name: session.state.name };
  const file = await platform.describeFile(query.get('file'));
  $('cover-name').textContent = file?.name ?? '';
  if (!file) return { opened: false, problem: 'gone' };
  $('name').textContent = baseName(file.name);
  lastPage = await places.pageOf(file);
  return { opened: await session.openFile(file), name: file.name };
}

async function start() {
  const writer = {
    name: await settings.get('writer') ?? '',
    rename(name) {
      writer.name = name;
      settings.set('writer', name);
    },
  };
  let { file } = session.state;
  const saving = createSaving({
    type, session, platform, goHome,
    async onSaved() {
      file = await platform.describeFile(session.state.file.id) ?? session.state.file;
      await places.keep(file, pdf.current()); // a file is known by its size, and that is another one now
    },
  });
  const work = createFileWork({ session, platform, settled: saving.settled });

  // ---- marks ----

  const looks = await createLooks(settings), talk = createTalk(pdf, writer), clip = createClip(platform);
  async function copy() {
    const text = pdf.chosenText();
    if (!text) return toast(t('pdf.noText'));
    const html = make('p', { textContent: text }).outerHTML.replaceAll('\n', '<br>');
    try {
      if (!await clip.copy({ text, html, page: html, pictures: {} })) toast(t('copied'));
      pdf.chooseNothing();
    } catch {
      toast(t('notCopied'));
    }
  }
  const comment = () => talk.write(t('tool.comment'), t('tool.commentMake'), (text) => {
    const [id] = pdf.markChosen('highlight', looks.colourOf('highlight'), OVER, talk.by(), text);
    pdf.chooseNothing();
    touch(id ?? null);
  });
  const frame = createFrame(pdf, $('holder'), {
    hold: () => popup.hide(),
    drop(hasMoved) {
      const written = !hasMoved && pdf.marks().find(({ id, isPlain }) => isPlain && id === popup.taken());
      if (written) writing.change(written);
      fingers.update();
    },
  });
  const popup = createPopup(pdf, $('holder'), { copy, comment, talk: talk.open, rewrite: (mark) => writing.change(mark), choose: frame.take }, looks, talk.by), pen = createPen(pdf, $('holder'), looks.pen, talk.by);
  function touch(id) {
    popup.take(id);
    fingers.update();
  }
  /** @returns {boolean} whether it was for something, and not perhaps the first of two that show a place larger */
  function tap(x, y) {
    if (tools.placing()) {
      touch(null);
      if (writing.place(tools.placing(), x, y)) tools.placed();
      return true;
    }
    const id = pdf.markAt(x, y), field = pdf.fieldAt(x, y);
    if (field && form.touch(field, id !== null)) {
      touch(null);
      return true;
    }
    const isNote = id && pdf.marks().find((mark) => mark.id === id)?.kind === 'note';
    touch(isNote ? null : id);
    if (isNote) talk.open(id);
    return Boolean(isNote);
  }
  const writing = createWriting(pdf, $('holder'), { looks, talk, signs: await createSigns(settings), touch }), form = createForm(pdf, $('holder'), writing.signField);
  const fingers = createFingers(pdf, $('holder'), popup, tap);
  function goToMark(id) {
    pdf.goToMark(id);
    touch(id);
  }

  // ---- the page ----

  const search = createSearch($('search'), pdf.search, type);
  let isWhole = false; // whether the whole page is seen
  const tools = createTools($('toolbar'), {
    pdf, looks, pen, hasForm: form.exists, fields: form.start,
    /** Nothing stays chosen when somebody begins to draw or to fill in. */
    begin() {
      fingers.close();
      pdf.chooseNothing();
    },
    search: search.open,
    marks: () => (pdf.marks().length ? openMarks(pdf, goToMark) : toast(t('pdf.noMarks'))),
    contents: () => openContents(pdf),
    page: () => openPages(pdf),
    isWhole: () => isWhole,
    fit() {
      isWhole = !isWhole;
      pdf.fit(isWhole ? 'page' : 'width');
    },
    isDark: () => isDark,
    night() {
      isDark = !isDark;
      showNight();
      settings.set('pdfNight', isDark);
    },
    send: work.send,
  });

  let timer, kept = lastPage || await places.pageOf(file);
  function keepPage() {
    clearTimeout(timer);
    if (kept === pdf.current()) return undefined;
    kept = pdf.current();
    return places.keep(file, kept);
  }
  pdf.onPage(() => {
    tools.update();
    clearTimeout(timer);
    timer = setTimeout(keepPage, 500);
  });
  pdf.onLink((address) => tools.placing() || openLink(platform, address));
  pdf.onFault(saving.openAgain);

  async function leave() {
    await keepPage();
    return saving.leave(goHome);
  }
  session.onState((state) => {
    showState(state);
    fingers.update();
  });
  showState(session.state);
  for (const id of ['undo', 'redo']) $(id).onclick = () => can[id] && pdf[id]();
  $('save').onclick = saving.save;
  $('back').onclick = leave;
  $('file').onclick = () => openFileSheet(session.state.name, {
    copy: saving.saveCopy, send: work.send,
    print: () => (pdf.password() ? toast(t('pdf.locked')) : work.print()), // Android's screen for printing cannot ask for the password
  }, () => openAbout(pdf, file));
  platform.onBack(() => {
    if (!closeTopmost() && !search.close() && !fingers.close() && !tools.back()) leave();
    return true;
  });
  platform.onReceived(leave);
  platform.onPause(() => {
    keepPage();
    session.backup();
  });
  const seen = await early?.end();
  if (seen || (seen === 0 && lastPage)) pdf.scrollTo(seen); // somebody may have gone back to the top already
  else if (kept) pdf.goTo(Math.min(kept, pdf.count() - 1));
  tools.update();
  await pdf.drawn();
  $('cover').hidden = true;
  $('cover').replaceChildren();
  if (form.exists()) toast(t('form.tap'));
}

const { opened, name, problem = session.state.problem } = await open();
if (opened) {
  await start();
} else {
  if (problem) await ask({ title: name ? t('notOpened', { name }) : t('fileNotOpened'), text: t(`open.${problem}`), buttons: [button('home')] });
  goHome();
}
