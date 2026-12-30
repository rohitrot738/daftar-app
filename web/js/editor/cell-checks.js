// The words that belong to a cell stand beside it while it is chosen, and a question comes when something is typed that may not stand there.
import { getLanguage, t } from '../strings.js';
import { ask, make } from '../ui.js';
import { isFormula, shownFormula } from './menus/sheet-checks.js';

const GAP = 12; // px between the cell and the words

/** What a rule takes, in a sentence. */
function whatFits(engine, { kind, is, first, second }) {
  if (kind === 'list') return t('fits.list');
  if (kind === 'own') return t('fits.own');
  const shown = (text) => (kind === 'date' && !isFormula(text) ? new Date(text).toLocaleDateString(`${getLanguage()}-IN`, { timeZone: 'UTC' }) : shownFormula(engine, text));
  return t('fits.limits', { kind: t(`checkKind.${kind}`), limits: t(`fits.${is}`, { first: shown(first), second: shown(second) }) });
}

/** @param {HTMLElement} holder  where the cells are */
export function createCellChecks(engine, holder) {
  const words = make('div', { className: 'cell-words', role: 'note', hidden: true });
  holder.append(words);

  engine.on('asc_onInputMessage', (title, text) => {
    words.hidden = !title && !text;
    if (words.hidden) return;
    words.replaceChildren(...(title ? [make('b', { textContent: title })] : []), ...(text ? [make('span', { textContent: text })] : []));
    const [, top, , bottom] = engine.selection()?.box ?? [0, 0, 0, 0], below = holder.clientHeight - bottom;
    words.classList.toggle('above', below < words.offsetHeight + GAP && top > below);
  });

  let isAsking = false;
  return {
    /** The engine has not taken what is typed, and the cell is still open. @param {object} rule  from asc_onError */
    async refuse(rule) {
      if (isAsking) return;
      isAsking = true;
      const broken = engine.brokenRule(rule), { refusal } = broken;
      const answer = await ask({
        title: refusal.title || t('refused'), text: refusal.text || whatFits(engine, broken),
        buttons: [...(refusal.way === 'stop' ? [] : [{ id: 'keep', label: t('button.keepTyped') }]), { id: 'discard', label: t('cell.cancel') }, { id: 'again', label: t('button.retype') }],
      });
      isAsking = false;
      if (answer === 'keep') engine.keepTyped();
      if (answer === 'discard') engine.cancelTyping();
    },
  };
}
