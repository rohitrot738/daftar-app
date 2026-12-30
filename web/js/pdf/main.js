// The page of a PDF. Its address says which one: ?type=pdf&file=<id>. The file is only read here, and stays as it is.
import { ConvertError } from '../converter/error.js';
import { createFileWork } from '../editor/file-work.js';
import { openLink } from '../editor/open-link.js';
import { createSearch } from '../editor/search.js';
import { PDF, baseName, pdfName } from '../files.js';
import { PlatformError, getPlatform } from '../platform.js';
import { createRecents } from '../recents.js';
import { createSettings } from '../settings.js';
import { setLanguage, t } from '../strings.js';
import { ask, askPassword, closeTopmost, icon, make, showTexts, toast } from '../ui.js';
import { openPdf } from './engine.js';
import { createFingers } from './fingers.js';
import { createPlaces } from './places.js';
import { openAbout, openContents, openFileSheet, openPages } from './sheets.js';

const $ = (id) => document.getElementById(id);
const goHome = () => location.replace('/index.html');

const platform = await getPlatform();
platform.onBack(() => { // while the file opens
  if (!closeTopmost()) goHome();
  return true;
});
platform.onReceived(goHome); // the first page opens it
const settings = createSettings(platform), places = createPlaces(platform);
setLanguage(await settings.get('language'));
showTexts();

const button = (id) => ({ id, label: t(`button.${id}`) });
let file, bytes, isLocked = false;

async function askForPassword(wrong) {
  const { name } = file;
  const { answer, password } = await askPassword({
    title: t('password.needed'), text: wrong ? t('password.wrong', { name }) : t('password.needed.text', { name }), buttons: ['open', 'cancel'].map(button),
  });
  isLocked = true;
  return answer === 'open' ? password : null;
}

/** @returns {Promise<object|null>} null: it is not open, and the person knows why */
async function open() {
  try {
    file = await platform.describeFile(new URLSearchParams(location.search).get('file'));
    if (!file) throw new PlatformError('gone');
    for (const element of document.querySelectorAll('[data-name]')) element.textContent = baseName(file.name);
    bytes = await platform.readFile(file.id);
    return await openPdf({ holder: $('holder'), bytes, askPassword: askForPassword });
  } catch (error) {
    if (!(error instanceof ConvertError || error instanceof PlatformError)) console.error(error);
    await ask({ title: file ? t('notOpened', { name: file.name }) : t('fileNotOpened'), text: t(`open.${error.code ?? 'damaged'}`), buttons: [button('home')] });
    return null;
  }
}

function createWork() {
  const name = baseName(file.name);
  const itself = async () => ({ name: /\.pdf$/i.test(file.name) ? file.name : pdfName(name), mime: PDF, bytes });
  const work = createFileWork({ session: { state: { name, problem: null }, as: itself, pdf: itself, forSending: itself }, platform, settled: async () => {} });
  return {
    copy: () => work.as('pdf'),
    send: work.send,
    print: () => (isLocked ? toast(t('pdf.locked')) : work.print()), // Android's screen for printing cannot ask for the password
  };
}

function start(pdf, page, isDark) {
  if (page) pdf.goTo(Math.min(page, pdf.count() - 1));
  const work = createWork(), fingers = createFingers(pdf, $('holder'), platform), search = createSearch($('search'), pdf.search, 'pdf');

  const tool = (id, label, run, ...content) => {
    const element = make('button', { className: 'tool', ariaLabel: label, onclick: run }, ...content);
    element.dataset.tool = id;
    return element;
  };
  const hasContents = pdf.contents().length > 0;
  const contents = tool('contents', t('pdf.contents'), () => (hasContents ? openContents(pdf) : toast(t('pdf.noContents'))), icon('list'));
  contents.ariaDisabled = String(!hasContents);
  const place = tool('page', t('pdf.goTo'), () => openPages(pdf)), look = tool('fit', '', changeFit), night = tool('night', '', changeNight);
  $('toolbar').append(contents, place, look, night, tool('send', t('button.send'), work.send, icon('share')));

  let isWhole = false; // the whole page is seen
  function showFit() {
    look.ariaLabel = isWhole ? t('pdf.fitWidth') : t('pdf.fitPage');
    look.replaceChildren(isWhole ? icon('arrow-autofit-width') : icon('arrow-autofit-height'));
  }
  function changeFit() {
    isWhole = !isWhole;
    pdf.fit(isWhole ? 'page' : 'width');
    showFit();
  }
  function showNight() {
    document.documentElement.toggleAttribute('data-night', isDark);
    night.ariaLabel = isDark ? t('pdf.day') : t('pdf.night');
    night.replaceChildren(isDark ? icon('sun') : icon('moon'));
  }
  function changeNight() {
    isDark = !isDark;
    showNight();
    settings.set('pdfNight', isDark);
  }
  showFit();
  showNight();

  let timer, kept = page;
  function keepPage() {
    clearTimeout(timer);
    if (kept === pdf.current()) return undefined;
    kept = pdf.current();
    return places.keep(file, kept);
  }
  const showPage = () => { place.textContent = `${pdf.current() + 1}/${pdf.count()}`; };
  showPage();
  pdf.onPage(() => {
    showPage();
    clearTimeout(timer);
    timer = setTimeout(keepPage, 500);
  });
  pdf.onLink((address) => openLink(platform, address));

  async function leave() {
    await keepPage();
    goHome();
  }
  $('status').textContent = t('status.viewing');
  $('back').onclick = leave;
  $('file').onclick = () => openFileSheet(baseName(file.name), work, () => openAbout(pdf, file));
  $('find').onclick = search.open;
  platform.onBack(() => {
    if (!closeTopmost() && !search.close() && !fingers.close()) leave();
    return true;
  });
  platform.onReceived(leave);
  platform.onPause(keepPage);
  $('cover').hidden = true;
}

const pdf = await open();
if (pdf) {
  if (!file.passing) await createRecents(platform).add(file, 'pdf').catch(() => {});
  start(pdf, await places.pageOf(file), Boolean(await settings.get('pdfNight')));
} else {
  goHome();
}
