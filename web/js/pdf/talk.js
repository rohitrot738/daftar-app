// What people say about a mark: the sheet that shows it, and the one to write in.
import { saidBy } from '../editor/menus/comments.js';
import { t } from '../strings.js';
import { icon, make, openSheet } from '../ui.js';

/** @param {{name: string, rename(name: string): void}} writer */
export function createTalk(pdf, writer) {
  const by = () => writer.name || t('writer.unknown');

  /** A field for some words, and the button that takes them. Who has no name yet is asked for it when they say something about the file. */
  function field(name, does, take, value = '', isSaid = true) {
    const words = make('textarea', { rows: 3, maxLength: 4000, value, ariaLabel: name }), yes = make('button', { className: 'button', textContent: does });
    const own = writer.name || !isSaid ? null : make('input', { type: 'text', maxLength: 100, autocomplete: 'off', ariaLabel: t('tool.writerName') });
    words.oninput = () => { yes.disabled = !words.value.trim(); };
    words.oninput();
    yes.onclick = () => {
      if (own?.value.trim()) writer.rename(own.value.trim());
      take(words.value.trim());
    };
    return { words, parts: [words, ...(own ? [make('label', {}, t('tool.writerName'), own), make('p', { textContent: t('writer.note') })] : []), yes] };
  }

  /**
   * @param {(text: string) => void} take  gets what was written. Who closes the sheet has nothing to say
   * @param {boolean} [isSaid]  it is a comment or a note. Not: it is written on the page itself
   */
  function write(name, does, take, value, isSaid) {
    const { words, parts } = field(name, does, (text) => {
      close();
      take(text);
    }, value, isSaid);
    const close = openSheet(name, make('div', { className: 'talk' }, make('h2', { textContent: name }), ...parts));
    words.focus();
  }

  function open(id) {
    const mark = pdf.marks().find((one) => one.id === id);
    if (!mark) return;
    const { kind, said } = mark, name = t('tool.comment');
    const change = (text) => {
      pdf.talk(id, text, by());
      if (!('add' in text)) open(id);
    };
    const leaving = (go) => () => {
      close();
      go();
    };
    const lines = said.map(({ by: whose, time, text }, i) => make('div', { className: 'said' },
      make('small', { textContent: saidBy({ by: whose, time: time || null }) }), make('p', { textContent: text }),
      ...(whose === by() ? [make('button', { className: 'icon-button', ariaLabel: t('pdf.changeSaid'), onclick: leaving(() => write(name, t('tool.saidChange'), (words) => change({ said: i, text: words }), text)) }, icon('pencil'))] : []),
      ...(whose === by() && i ? [make('button', { className: 'icon-button', ariaLabel: t('tool.saidRemove'), onclick: leaving(() => change({ said: i, text: null })) }, icon('trash'))] : [])));
    const { parts } = said.length ? field(t('tool.answerText'), t('tool.answerMake'), (text) => { close(); change({ add: text }); }) : field(name, t('tool.commentMake'), (text) => { close(); change({ add: text }); });
    const removes = kind === 'note' ? [t('pdf.removeNote'), () => pdf.removeMarks([id])] : said.length ? [t('pdf.silence'), () => pdf.silence(id)] : null;
    const close = openSheet(name, make('div', { className: 'talk' }, make('h2', { textContent: name }), ...lines, ...parts,
      ...(removes ? [make('button', { className: 'button', textContent: removes[0], onclick: leaving(removes[1]) })] : [])));
  }

  return { by, write, open };
}
