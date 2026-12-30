// The sheet behind the name of the file: what is needed most of file-work.js.
import { t } from '../strings.js';
import { icon, make, openSheet } from '../ui.js';

/**
 * @param {object} work  see file-work.js
 * @param {{name: string, hasPassword: boolean}} state  of the session
 * @param {() => void} saveCopy
 */
export function openFileSheet(work, { name, hasPassword }, saveCopy) {
  const choices = [
    [icon('copy-plus'), t('button.copy'), saveCopy],
    [icon('file-type-pdf'), t('button.pdf'), work.pdf],
    [icon('share'), t('button.send'), work.send],
    [icon('share'), t('button.sendPdf'), work.sendPdf],
    [icon('printer'), t('button.print'), work.print],
    [icon('lock'), hasPassword ? t('password.change') : t('password.set'), work.changePassword],
  ];
  const title = make('h2', { textContent: name });
  title.dataset.name = '';
  const close = openSheet(name, title, ...(hasPassword ? [make('p', { textContent: t('password.not.pdf') })] : []), make('div', { className: 'choices' }, ...choices.map(([sign, label, action]) => make('button', {
    onclick() {
      close();
      action();
    },
  }, sign, make('span', { textContent: label })))));
}
