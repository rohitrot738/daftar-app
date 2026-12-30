// The page of a PDF. Its address says which one: ?type=pdf and file=<id> or draft=<id>.
import { createConverter } from '../converter/client.js';
import { createDrafts } from '../drafts.js';
import { createClip } from '../editor/clip.js';
import { createFileWork } from '../editor/file-work.js';
import { openLink } from '../editor/open-link.js';
import { button, createQuestions, createSaving, statusOf } from '../editor/saving.js';
import { createSearch } from '../editor/search.js';
import { createSession } from '../editor/session.js';
import { getPlatform } from '../platform.js';
import { createRecents } from '../recents.js';
import { createSettings } from '../settings.js';
import { setLanguage, t } from '../strings.js';
import { ask, closeTopmost, make, showTexts, toast } from '../ui.js';
import { createDocument } from './document.js';
import { fontFiles, openPdf } from './engine.js';
import { createFingers } from './fingers.js';
import { createForm } from './form.js';
import { createFrame } from './frame.js';
import { OVER, createLooks } from './looks.js';
import { openPageSheet } from './pages.js';
import { createPen } from './pen.js';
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

let session, pdf = null; // pdf: as soon as the file is open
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
const settings = createSettings(platform), places = createPlaces(platform), questions = createQuestions(type);
setLanguage(await settings.get('language'));
showTexts();

const can = { undo: false, redo: false };
function showState(state) {
  const status = statusOf(state);
  for (const element of document.querySelectorAll('[data-name]')) element.textContent = state.name;
  $('status').textContent = t(`status.${status}`);
  $('file').dataset.status = status;
  Object.assign(can, pdf?.can());
  for (const id of ['undo', 'redo']) $(id).ariaDisabled = String(!can[id]);
}

const { engine, converter, hasRests } = createDocument(async (bytes, password) => {
  const askPassword = (wrong) => questions.askPassword({ name: session.state.file?.name ?? $('cover-name').textContent, wrong });
  pdf = await openPdf({ holder: $('holder'), bytes, password, askPassword });
  return pdf;
}, createConverter(), fontFiles);
session = createSession({ type, engine, converter, platform, drafts: createDrafts(platform), recents: createRecents(platform), ...questions });

/** @returns {Promise<{opened: boolean, name?: string, problem?: string|null}>} problem: why not. null: nobody wants it any more */
async function open() {
  if (query.has('draft')) return { opened: await session.openDraft(query.get('draft')), name: session.state.name };
  const file = await platform.describeFile(query.get('file'));
  $('cover-name').textContent = file?.name ?? '';
  if (!file) return { opened: false, problem: 'gone' };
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
  let { file } = session.state, hasHeard = false; // of what is left in the file
  const saving = createSaving({
    type, session, platform, goHome,
    async onSaved() {
      file = await platform.describeFile(session.state.file.id) ?? session.state.file;
      await places.keep(file, pdf.current()); // a file is known by its size, and that is another one now
      if (!hasRests() || hasHeard) return;
      hasHeard = true;
      ask({ title: t('pages.rests'), text: t('pages.rests.text'), buttons: [button('ok')] });
    },
  });
  const work = createFileWork({
    session, platform, settled: saving.settled,
    mayGo: async () => !hasRests() || await ask({ title: t('pages.rests'), text: t('pages.rests.text'), buttons: ['send', 'cancel'].map(button) }) === 'send',
  });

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
  let isWhole = false, isDark = Boolean(await settings.get('pdfNight')); // isWhole: the whole page is seen
  const showNight = () => document.documentElement.toggleAttribute('data-night', isDark);
  showNight();
  const tools = createTools($('toolbar'), {
    pdf, looks, pen, hasForm: form.exists, fields: form.start,
    /** Nothing stays chosen when somebody begins to draw or to fill in. */
    begin() {
      fingers.close();
      pdf.chooseNothing();
    },
    search: search.open,
    marks: () => (pdf.marks().length ? openMarks(pdf, goToMark) : toast(t('pdf.noMarks'))),
    contents: () => (pdf.contents().length ? openContents(pdf) : toast(t('pdf.noContents'))),
    arrange() {
      fingers.close();
      pdf.chooseNothing();
      search.close();
      openPageSheet(pdf, { platform, work, name: () => session.state.name, askPassword: questions.askPassword, whole: session.forSending, onClose: () => tools.update() });
    },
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

  let timer, kept = await places.pageOf(file);
  if (kept) {
    pdf.goTo(Math.min(kept, pdf.count() - 1));
    tools.update();
  }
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
  $('cover').hidden = true;
  if (form.exists()) toast(t('form.tap'));
}

const { opened, name, problem = session.state.problem } = await open();
if (opened) {
  await start();
} else {
  if (problem) await ask({ title: name ? t('notOpened', { name }) : t('fileNotOpened'), text: t(`open.${problem}`), buttons: [button('home')] });
  goHome();
}
