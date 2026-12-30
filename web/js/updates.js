// New versions of the app. They come from the internet, straight into the hands of Android: no APK is left on the phone.
import { getLanguage, t } from './strings.js';
import { ask, make, openSheet } from './ui.js';
import { version as own } from './version.js';

/** @typedef {{version: string, size: number, notes: {hi: string, en: string}}} Update */

const OFTEN = 12 * 60 * 60_000; // ms between two questions that nobody has asked for
const PROBLEMS = ['offline', 'full', 'damaged'];

/** @returns {boolean} whether a comes after b, as 0.10.0 does after 0.9.1 */
export function isLater(a, b) {
  const [ones, others] = [a, b].map((version) => version.split('.').map(Number)), at = ones.findIndex((number, i) => number !== others[i]);
  return at >= 0 && ones[at] > others[at];
}

/**
 * @param {boolean} [isAsked]  the person wants to know it now, and hears it when there is no answer. Else twice a day is
 *   enough, and what was known before counts for a phone without internet.
 * @returns {Promise<Update|null>}
 */
export async function newVersion(platform, settings, isAsked = false) {
  const known = await settings.get('news');
  if (isAsked || !known || Math.abs(Date.now() - known.at) > OFTEN) {
    try {
      const found = await platform.findUpdate();
      await settings.set('news', { at: Date.now(), found });
      return found;
    } catch (error) {
      if (isAsked) throw error;
    }
  }
  return known?.found && isLater(known.found.version, own) ? known.found : null;
}

/** @param {Update} update */
export const sizeOf = ({ size }) => t('update.size', { size: Math.ceil(size / 1e6) });
/** What is new in it, in the language of the person. @param {Update} update */
export const notesOf = ({ notes }) => notes[getLanguage()] ?? notes.hi;

/** What went wrong, in words. */
export function tellProblem({ code }) {
  const kind = PROBLEMS.includes(code) ? code : 'other';
  return ask({ title: t('update.failed'), text: t(`updateProblem.${kind}`), buttons: [{ id: 'ok', label: t('button.ok') }] });
}

/** Loads it and lets Android put it in the place of this version, which ends the app. Closing the sheet stops it. @param {Update} update */
export async function install(platform, { version }) {
  const bar = make('progress', { max: 100, value: 0, ariaLabel: t('update.loading') }), state = make('p', { role: 'status', textContent: t('update.loading') });
  const title = t('update.title', { version });
  const close = openSheet(title, make('h2', { textContent: title }), state, bar, make('p', { textContent: t('update.after') }));
  platform.onLoaded((percent) => {
    if (bar.isConnected) bar.value = percent;
    else platform.dropUpdate();
  });
  let problem = null;
  try {
    await platform.loadUpdate();
    if (!bar.isConnected) return void await platform.dropUpdate();
    bar.remove();
    state.textContent = t('update.installing');
    await platform.installUpdate(); // comes back only when the person has said no to Android
  } catch (error) {
    if (error.code !== 'stopped') problem = error;
  }
  if (state.isConnected) close();
  if (problem) await tellProblem(problem);
}
