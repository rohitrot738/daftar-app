import { createDrafts } from './drafts.js';
import { openFound } from './opening.js';
import { getPlatform } from './platform.js';
import { createRecents } from './recents.js';
import { createSettings } from './settings.js';
import { getLanguage, setLanguage, t } from './strings.js';
import { ask, closeTopmost, icon, make, openSheet, showTexts } from './ui.js';
import { install, newVersion, notesOf, sizeOf } from './updates.js';

const $ = (id) => document.getElementById(id);
const button = (id) => ({ id, label: t(`button.${id}`) });

const platform = await getPlatform();
const settings = createSettings(platform), drafts = createDrafts(platform), recents = createRecents(platform);

const editor = (type, what) => `/ui/editor/page/main/index.html?${new URLSearchParams({ type, ...what })}`;

function when(time) {
  const locale = `${getLanguage()}-IN`, date = new Date(time);
  const clock = date.toLocaleTimeString(locale, { timeStyle: 'short' });
  const daysAgo = Math.round((new Date().setHours(0, 0, 0, 0) - new Date(time).setHours(0, 0, 0, 0)) / 86_400_000);
  if (daysAgo === 0) return t('today', { time: clock });
  if (daysAgo === 1) return t('yesterday', { time: clock });
  return date.toLocaleDateString(locale, { dateStyle: 'long' });
}

function row({ type, name, time, href, onOpen, removeLabel, removeIcon, onRemove }) {
  const text = make('span', {}, make('b', { textContent: name }), make('small', { textContent: when(time) }));
  text.firstChild.dataset.name = '';
  const link = make('a', { href, onclick: onOpen }, make('i', { className: 'mini' }), text);
  link.dataset.type = type;
  return make('li', {}, link, make('button', { className: 'icon-button', ariaLabel: removeLabel, onclick: onRemove }, removeIcon));
}

function draftRow({ id, type, name, savedAt }) {
  async function remove() {
    const answer = await ask({ title: t('askDelete', { name }), text: t('askDelete.text'), buttons: [button('delete'), button('keep')] });
    if (answer !== 'delete') return;
    await drafts.remove(id);
    await showFiles();
  }
  return row({ type, name, time: savedAt, href: editor(type, { draft: id }), removeLabel: t('deleteDraft', { name }), removeIcon: icon('trash'), onRemove: remove });
}

function recentRow({ id, type, name, openedAt }) {
  const href = editor(type, { file: id });
  async function open(event) {
    event.preventDefault();
    if (await platform.describeFile(id)) return void (location.href = href);
    const answer = await ask({ title: t('missing', { name }), text: t('missing.text'), buttons: [button('remove'), button('keep')] });
    if (answer === 'remove') await remove();
  }
  async function remove() {
    await recents.remove(id);
    await showFiles();
  }
  return row({ type, name, time: openedAt, href, onOpen: open, removeLabel: t('removeRecent', { name }), removeIcon: icon('x'), onRemove: remove });
}

/** @returns {Promise<boolean>} whether there is unfinished work */
async function showFiles() {
  const [unfinished, recent] = await Promise.all([drafts.list(), recents.list()]);
  $('drafts').replaceChildren(...unfinished.map(draftRow));
  $('unfinished').hidden = !unfinished.length;
  $('recents').replaceChildren(...recent.map(recentRow));
  $('no-recents').hidden = recent.length > 0;
  document.querySelector('main').ariaBusy = 'false';
  return unfinished.length > 0;
}

let update = null; // a new version of the app
function showNews() {
  $('news').hidden = !update;
  if (!update) return;
  $('news-title').textContent = t('update.is', { version: update.version });
  $('news-size').textContent = sizeOf(update);
}
$('news-notes').onclick = () => { openSheet(t('update.news'), make('h2', { textContent: t('update.news') }), make('p', { className: 'notes', textContent: notesOf(update) })); };
$('news-update').onclick = () => install(platform, update);

async function show() {
  setLanguage(await settings.get('language'));
  showTexts();
  showNews();
  return showFiles();
}

/** @param {() => Promise<FileInfo|null>} find */
const openFrom = (find) => openFound(platform, find, (type, { id }) => { location.href = editor(type, { file: id }); });

$('open').onclick = () => openFrom(() => platform.pickFile('document'));

$('language').onclick = async () => {
  await settings.set('language', getLanguage() === 'hi' ? 'en' : 'hi');
  await show();
};

platform.onBack(closeTopmost);
const hasUnfinished = await show();
newVersion(platform, settings).then((found) => { // it may take long, and nothing waits for it
  update = found;
  showNews();
});
if (new URLSearchParams(location.search).has('fault')) { // the Android app had to close the page of an open file
  history.replaceState(null, '', location.pathname);
  await ask({ title: t('closed'), text: t(`closed.${hasUnfinished ? 'draft' : 'saved'}`), buttons: [button('ok')] });
}
const openReceived = () => openFrom(platform.received);
platform.onReceived(openReceived);
await openReceived();
