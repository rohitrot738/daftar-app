// The group "proofing" of the menu "review" of a document, and the language, which a presentation has, too.
import { getLanguage, t } from '../../strings.js';

// As Windows counts them. First those of most files, then the others of India with letters of their own.
const LANGUAGES = [
  [1081, 'hi-IN'], [16393, 'en-IN'], [1033, 'en-US'], [2057, 'en-GB'],
  [1102, 'mr-IN'], [1093, 'bn-IN'], [1098, 'te-IN'], [1097, 'ta-IN'], [1095, 'gu-IN'], [2080, 'ur-IN'], [1099, 'kn-IN'], [1096, 'or-IN'], [1100, 'ml-IN'], [1094, 'pa-IN'], [1101, 'as-IN'], [1121, 'ne-NP'],
  [1103, 'sa-IN'], [1111, 'kok-IN'],
];
const isComplex = (code) => !code.startsWith('en');

/** The language of the text at the caret, for the spelling. */
export function languagePart(engine) {
  /** The country only where it makes a difference to people here. */
  const nameOf = (code) => new Intl.DisplayNames([getLanguage()], { type: 'language' }).of(/^(?!en).*-(IN|NP)$/.test(code) ? code.split('-')[0] : code);
  return {
    id: 'language',
    value() {
      const { code } = engine.language();
      return code ? nameOf(code) : '–';
    },
    list: () => LANGUAGES.map(([number, code]) => ({ id: `language-${number}`, name: nameOf(code), isOn: () => engine.language().number === number, run: () => engine.setLanguage(number, isComplex(code)) })),
  };
}

const COUNTS = ['words', 'signs', 'signsAll', 'paragraphs', 'pages', 'lines'];

export function proofingGroup(engine) {
  let isAll = false, printed = null; // what is known only after all pages have been laid out

  const asText = (number) => (number === undefined ? '' : number.toLocaleString('en-IN'));

  function rows() {
    const whole = { ...engine.count(isAll), ...(printed && { pages: printed.pages, lines: isAll ? printed.linesAll : printed.lines }) }, chosen = engine.countChosen();
    return [
      ...(chosen ? [['', t('count.chosen'), t('count.whole')]] : []),
      ...COUNTS.map((what) => [t(`count.${what}`), ...(chosen ? [asText(chosen[what])] : []), printed || what in whole ? asText(whole[what]) : '…']),
    ];
  }

  return {
    id: 'proofing',
    parts: [
      {
        id: 'count', icon: 'sum', needs: 'nothing',
        opens() {
          printed = null;
          // The words are there at once, and the phone shows them before it lays out the pages.
          requestAnimationFrame(() => setTimeout(() => {
            printed = engine.countPages();
            engine.refresh();
          }));
        },
        follows: () => JSON.stringify(rows()),
        page: () => [
          { facts: rows() },
          { id: 'countAll', needs: 'nothing', isOn: () => isAll, run() { isAll = !isAll; } },
        ],
      },
      languagePart(engine),
    ],
  };
}
