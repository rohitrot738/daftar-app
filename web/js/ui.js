// The texts and icons of a page, questions, sheets and short messages.
import { getLanguage, t } from './strings.js';

/** Fills in the texts a page asks for: data-text="key" in an element, data-label="key" as the name of an icon button. */
export function showTexts() {
  document.documentElement.lang = getLanguage();
  for (const element of document.querySelectorAll('[data-text]')) element.textContent = t(element.dataset.text);
  for (const element of document.querySelectorAll('[data-label]')) element.ariaLabel = t(element.dataset.label);
}

export function make(tag, properties = {}, ...children) {
  const element = Object.assign(document.createElement(tag), properties);
  element.append(...children);
  return element;
}

/**
 * For what takes fingers but cannot be moved by them. Else the browser lets a finger that goes up in full swing throw the page, though
 * nothing can move there, and the next tap, wherever it is, only stops that. No click comes from such an element any more.
 */
export function neverThrows(element) {
  element.addEventListener('touchstart', (event) => event.preventDefault(), { passive: false });
}

export function icon(name) {
  const [svg, use] = ['svg', 'use'].map((tag) => document.createElementNS('http://www.w3.org/2000/svg', tag));
  svg.setAttribute('class', 'icon');
  use.setAttribute('href', `/icons/sprite.svg#${name}`);
  svg.append(use);
  return svg;
}

const shown = []; // questions, sheets and screens, the top one last
const topmost = () => shown.findLast((dialog) => dialog.open) ?? document.body;
let message, timer; // see toast()

function show(dialog) {
  // Keys pressed here are not for the document.
  for (const type of ['keydown', 'keypress', 'keyup']) dialog.addEventListener(type, (event) => event.stopPropagation());
  document.body.append(dialog);
  dialog.showModal();
  shown.push(dialog);
  return new Promise((resolve) => {
    dialog.onclose = () => {
      shown.splice(shown.indexOf(dialog), 1);
      if (dialog.contains(message)) topmost().append(message); // what was said just before can still be read
      dialog.remove();
      resolve(dialog.returnValue);
    };
  });
}

/**
 * Puts a question. The last button is also the answer of the back key.
 * @param {{title: string, text: string, buttons: {id: string, label: string}[]}} question
 * @returns {Promise<string>} the id of a button
 */
export const ask = (question) => show(questionOf(question));

/** Something takes its time, and a button can end it. @returns {{answered: Promise<string>, close: () => void}} close: when it is done */
export function showWaiting(question) {
  const dialog = questionOf(question);
  return { answered: show(dialog), close: () => dialog.close('') };
}

function questionOf({ title, text, buttons }) {
  const answer = ({ id, label }) => make('button', { className: 'button', textContent: label, onclick: () => dialog.close(id) });
  const dialog = make('dialog', { className: 'question', ariaLabel: title, returnValue: buttons.at(-1).id },
    make('h2', { textContent: title }), make('p', { textContent: text }), ...buttons.map(answer));
  return dialog;
}

/**
 * A question with a field for a password. The first button takes what is in the field, and so does the keyboard's own.
 * @param {boolean} [question.isShown] whether the password can be read from the start
 * @returns {Promise<{answer: string, password: string}>}
 */
export async function askPassword({ isShown = false, ...question }) {
  const dialog = questionOf(question), yes = dialog.querySelector('button');
  const field = make('input', { autocomplete: 'off', autocapitalize: 'none', spellcheck: false, maxLength: 255, enterKeyHint: 'done', ariaLabel: t('password') });
  const eye = make('button', { type: 'button', className: 'icon-button', onclick: () => showPassword(field.type === 'password') });
  // The keyboard must stay when the eye is touched.
  eye.onmousedown = (event) => event.preventDefault();
  function showPassword(isReadable) {
    field.type = isReadable ? 'text' : 'password';
    eye.ariaLabel = isReadable ? t('password.hide') : t('password.show');
    eye.replaceChildren(isReadable ? icon('eye-off') : icon('eye'));
  }
  showPassword(isShown);
  const warning = make('p', { className: 'warning', role: 'alert' });
  field.oninput = () => {
    const hasEmoji = /[\ud800-\udfff]/.test(field.value); // x2t cuts a password with one, and then no one can open the file
    yes.disabled = !field.value || hasEmoji;
    warning.textContent = hasEmoji ? t('password.emoji') : '';
  };
  field.oninput();
  field.onkeydown = ({ key, isComposing }) => key === 'Enter' && !isComposing && yes.click();
  yes.before(make('div', { className: 'password' }, field, eye), warning);
  const answered = show(dialog);
  field.focus();
  return { answer: await answered, password: field.value };
}

/** A sheet from the bottom of the screen. The back key or a tap beside it closes it. @returns {() => void} closes it */
export function openSheet(name, ...content) {
  const dialog = make('dialog', { className: 'sheet', ariaLabel: name }, make('div', {}, ...content));
  dialog.addEventListener('click', ({ target }) => target === dialog && dialog.close());
  show(dialog);
  return () => dialog.close();
}

/** Something on the whole screen. The back key closes it. @param {() => void} onClose @returns {() => void} closes it */
export function openScreen(name, content, onClose) {
  const dialog = make('dialog', { className: 'screen', ariaLabel: name }, content);
  show(dialog).then(onClose);
  return () => dialog.close();
}

/** Closes the top question, sheet or screen. @returns {boolean} whether there was one */
export function closeTopmost() {
  const top = shown.findLast((dialog) => dialog.open);
  top?.close();
  return top !== undefined;
}

/** A short message that goes away by itself. */
export function toast(text) {
  message ??= make('div', { className: 'toast', role: 'status' });
  const place = topmost(); // a dialog covers what is not in it
  if (message.parentNode !== place) place.append(message);
  message.textContent = text;
  message.classList.add('shown');
  clearTimeout(timer);
  timer = setTimeout(() => message.classList.remove('shown'), 3000);
}
