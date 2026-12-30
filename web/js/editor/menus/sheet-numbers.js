// The group "number" of the menu "home" of a sheet: how the number of a cell is shown.
import { t } from '../../strings.js';
import { belowZero, toCode, withThousands } from '../number-code.js';

const KINDS = ['general', 'number', 'scientific', 'account', 'money', 'date', 'longDate', 'time', 'percent', 'fraction', 'text']; // by the engine's own numbers
const SHOWN = ['general', 'number', 'money', 'account', 'date', 'longDate', 'time', 'percent', 'fraction', 'scientific', 'text']; // as in Excel
const OFFERED = ['general', 'number', 'scientific', 'account', 'money', 'date', 'longDate', 'time', 'percent', 'fraction', 'text']; // by the engine, in this order
const COUNTRIES = { rupee: 16393, dollar: 1033, euro: 1031, pound: 2057, dirham: 14337, riyal: 1025, taka: 1093, nepal: 1121, yen: 1041, yuan: 2052 }; // Windows' numbers for languages
const HINDI = '[$-1010439]', HINDI_DIGITS = '[$-4010439]'; // names of days and months in Hindi, with these digits or with १२३
const DATES = [
  'dd/mm/yyyy;@', 'dd/mm/yy;@', 'd-mmm;@', 'd-mmm-yy;@', 'd mmm yyyy;@', 'd mmmm yyyy;@', 'mmmm d, yyyy;@', 'mmm-yy;@', 'mmmm yyyy;@', 'dddd;@', 'yyyy;@', 'dd-mm-yyyy h:mm;@', 'dd-mm-yyyy h:mm AM/PM;@',
  `${HINDI}d mmmm yyyy;@`, `${HINDI}dddd, d mmmm yyyy;@`, `${HINDI}mmmm yyyy;@`, `${HINDI}dddd;@`, `${HINDI_DIGITS}dd/mm/yyyy;@`, `${HINDI_DIGITS}d mmmm yyyy;@`,
];
const TIMES = ['h:mm;@', 'h:mm AM/PM;@', 'h:mm:ss;@', 'h:mm:ss AM/PM;@', 'mm:ss.0;@', '[h]:mm;@', '[h]:mm:ss;@', 'dd-mm-yyyy h:mm;@'];
const A_NUMBER = 1234.5, DAY = 864e5, FIRST_DAY = Date.UTC(1899, 11, 30);

const today = () => { const now = new Date(); return (Date.UTC(now.getFullYear(), now.getMonth(), now.getDate(), now.getHours(), now.getMinutes()) - FIRST_DAY) / DAY; };

/** What an engine's name for the kind of a format means here. */
export const kindOf = (type) => KINDS[type] ?? 'own';

/** @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells */
export function sheetNumberGroup(engine, cells) {
  const { api, Asc } = engine;
  const put = cells((code) => api.asc_setCellFormat(code));

  /** The codes that the engine offers for a kind, by the name it has for that. undefined: one for each kind. */
  function codesOf(kind, { country = api.asc_getLocale(), digits = 2 } = {}) {
    const wanted = new Asc.asc_CFormatCellsInfo();
    wanted.asc_setType(kind ? Asc.c_oAscNumFormatType[kind] : Asc.c_oAscNumFormatType.None);
    wanted.asc_setDecimalPlaces(digits);
    wanted.asc_setSeparator(true);
    wanted.asc_setSymbol(country);
    return api.asc_getFormatCells(wanted);
  }
  /** A line of a list, with what comes of the number in this cell. For a cell without one that is a usual number. */
  const line = (id, code, name, instead = A_NUMBER) => ({
    id, name, sample: api.asc_getLocaleExample(code, engine.numberHere() ?? instead), isOn: (now) => now.code === code, run: () => put(code),
  });
  /** Lines that say what they are by their sample alone. None comes twice. */
  function samples(id, codes, instead) {
    const seen = new Map();
    for (const [i, code] of codes.entries()) {
      const { sample, ...choice } = line(`${id}-${i}`, code, '', instead);
      if (!seen.has(sample)) seen.set(sample, { ...choice, name: sample });
    }
    return [...seen.values()];
  }

  let code = '', written = null; // the code of the cell; {text, over}: what somebody writes in its place
  const words = () => (written?.over === code ? written.text : code);
  return {
    id: 'number',
    parts: [
      {
        id: 'format',
        value: (now) => t(`numbers.${now.kind}`),
        list() {
          const codes = codesOf(), number = engine.numberHere();
          return SHOWN.map((kind) => ({
            ...line(kind, codes[OFFERED.indexOf(kind)], t(`numbers.${kind}`), ['date', 'longDate', 'time'].includes(kind) ? today() : A_NUMBER), isOn: (now) => now.kind === kind,
            ...(number !== null && number < 0 && ['date', 'longDate', 'time'].includes(kind) && { sample: '' }), // there is no such day
          }));
        },
      },
      {
        row: [
          { id: 'percent', icon: 'percentage', isOn: (now) => now.kind === 'percent', run: (now) => put(now.kind === 'percent' ? 'General' : '0%') },
          { id: 'thousands', text: '1,000', isOn: (now) => now.hasThousands, run: (now) => put(withThousands(now.code, !now.hasThousands)) },
          { id: 'moreDigits', text: '.0 → .00', run: cells(() => api.asc_increaseCellDigitNumbers()) },
          { id: 'fewerDigits', text: '.00 → .0', run: cells(() => api.asc_decreaseCellDigitNumbers()) },
        ],
      },
      {
        id: 'currency', value: () => '',
        list: () => Object.entries(COUNTRIES).map(([id, country]) => line(`currency-${id}`, codesOf('Currency', { country })[0], t(`currency.${id}`))),
      },
      { id: 'negatives', value: () => '', list: (now) => belowZero(now.code).map(({ id, code }) => ({ ...line(`negative-${id}`, code, t(`negative.${id}`)), sample: api.asc_getLocaleExample(code, -Math.abs(engine.numberHere() ?? A_NUMBER)) })) },
      { id: 'dates', value: () => '', list: () => samples('date', [...codesOf('Date').slice(0, 10), ...DATES], today()) },
      { id: 'times', value: () => '', list: () => samples('time', TIMES, today()) },
      { id: 'fractions', value: () => '', list: () => codesOf('Fraction').map((code, i) => line(`fraction-${i}`, code, t(`fraction.${i}`), 0.375)) },
      {
        id: 'code', field: 'text',
        value(now) {
          code = now.code;
          return words();
        },
        set: (text) => { written = { text, over: code }; },
      },
      { note: () => (toCode(words()) ? api.asc_getLocaleExample(toCode(words()), engine.numberHere() ?? A_NUMBER) : t('numbers.notWhole')) },
      { id: 'useCode', icon: 'check', isOff: () => [null, code].includes(toCode(words())), hint: 'hint.writeCode', run: () => put(toCode(words())) },
    ],
  };
}
