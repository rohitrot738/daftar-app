// The sheets of a PDF: what can become of the file, what it says of itself, its contents, its marks, and the way to a page.
import { getLanguage, t } from '../strings.js';
import { icon, make, openSheet } from '../ui.js';

const heading = (textContent) => make('h2', { textContent });

/** @param {[SVGElement|null, string, () => void][]} choices */
function choose(name, title, choices) {
  const close = openSheet(name, title, make('div', { className: 'choices' }, ...choices.map(([sign, label, action]) => make('button', {
    onclick() {
      close();
      action();
    },
  }, sign, make('span', { textContent: label })))));
}

/** @param {{copy, send, print}} work */
export function openFileSheet(name, work, openAbout) {
  const title = heading(name);
  title.dataset.name = '';
  choose(name, title, [
    [icon('copy-plus'), t('button.copy'), work.copy],
    [icon('share'), t('button.send'), work.send],
    [icon('printer'), t('button.print'), work.print],
    [icon('info-circle'), t('pdf.about'), openAbout],
  ]);
}

function inWords(size) {
  const [unit, count] = size < 1e6 ? ['kilobyte', size / 1e3] : ['megabyte', size / 1e6];
  return new Intl.NumberFormat(`${getLanguage()}-IN`, { style: 'unit', unit, maximumFractionDigits: 1 }).format(count);
}

/** What the file says of itself. Some programs write nothing. */
export function openAbout(pdf, { name, size }) {
  const { Title, Author, Subject, Keywords, Creator, Producer, CreationDate, ModDate } = pdf.about();
  const when = (written) => {
    const time = new Date(written);
    return written && !Number.isNaN(time.getTime()) ? time.toLocaleString(`${getLanguage()}-IN`, { dateStyle: 'long', timeStyle: 'short' }) : '';
  };
  const facts = [
    [t('pdf.about.name'), name], [t('pdf.about.title'), Title], [t('pdf.about.author'), Author], [t('pdf.about.subject'), Subject], [t('pdf.about.keywords'), Keywords],
    [t('pdf.about.pages'), String(pdf.count())], [t('pdf.about.size'), inWords(size)], [t('about.created'), when(CreationDate)], [t('about.changed'), when(ModDate)],
    [t('pdf.about.program'), [Creator, Producer].filter(Boolean).join(', ')],
  ].filter(([, value]) => value);
  openSheet(t('pdf.about'), heading(t('pdf.about')), make('table', { className: 'facts' }, make('tbody', {}, ...facts.map(([textContent, value]) =>
    make('tr', {}, make('th', { scope: 'row', textContent }), make('td', { textContent: value }))))));
}

export function openContents(pdf) {
  const contents = pdf.contents(), top = Math.min(...contents.map(({ level }) => level));
  const close = openSheet(t('pdf.contents'), heading(t('pdf.contents')), make('div', { className: 'choices contents' }, ...contents.map(({ description, level, page, index }) => {
    const row = make('button', {
      onclick() {
        close();
        pdf.goToContent(index);
      },
    }, make('span', { textContent: description }), make('small', { textContent: page >= 0 ? String(page + 1) : '' }));
    row.style.paddingLeft = `${20 + 18 * Math.min(level - top, 6)}px`;
    return row;
  })));
}

const KINDS = { highlight: () => icon('highlight'), underline: () => icon('underline'), squiggly: () => icon('underline'), strikeout: () => icon('strikethrough'), ink: () => icon('ballpen'), note: () => icon('message-plus'), text: () => icon('cursor-text'), other: () => icon('pencil') };

/** All marks in the order of the pages. @param {(id: string) => void} goTo */
export function openMarks(pdf, goTo) {
  const close = openSheet(t('pdf.marks'), heading(t('pdf.marks')), make('div', { className: 'choices contents marks' }, ...pdf.marks().map(({ id, kind, color, page, said, text }) => {
    const dot = make('span', { className: 'dot' });
    dot.style.background = `#${color}`;
    return make('button', {
      onclick() {
        close();
        goTo(id);
      },
    }, dot, KINDS[kind](), make('span', { textContent: text || said[0]?.text || t(`mark.${kind}`) }), make('small', { textContent: String(page + 1) }));
  })));
}

const inLatin = (digits) => digits.replace(/[\u0966-\u096f]/g, (digit) => String(digit.charCodeAt(0) - 0x966));

/** A page is chosen by its number, or by moving over the file, which follows at once. */
export function openPages(pdf) {
  const count = pdf.count(), value = String(pdf.current() + 1);
  const field = make('input', { type: 'text', inputMode: 'numeric', enterKeyHint: 'go', autocomplete: 'off', maxLength: 7, value, ariaLabel: t('pdf.page') });
  const slider = make('input', { type: 'range', min: '1', max: String(count), value, ariaLabel: t('pdf.pages') });
  const warning = make('p', { className: 'warning', role: 'alert' });
  slider.oninput = () => {
    field.value = slider.value;
    warning.textContent = '';
    pdf.goTo(Number(slider.value) - 1);
  };
  field.oninput = () => { warning.textContent = ''; };
  function go() {
    const page = Number(inLatin(field.value.trim()));
    if (!Number.isInteger(page) || page < 1 || page > count) {
      warning.textContent = t('pdf.page.wrong', { count });
      return field.focus();
    }
    close();
    pdf.goTo(page - 1);
  }
  field.onkeydown = ({ key, isComposing }) => { if (key === 'Enter' && !isComposing) go(); };
  const close = openSheet(t('pdf.goTo'), heading(t('pdf.goTo')),
    make('div', { className: 'pages' }, make('p', { textContent: t('pdf.page.of', { count }) }), field, warning, ...(count > 1 ? [slider] : [])),
    make('button', { className: 'button', textContent: t('button.go'), onclick: go }));
}
