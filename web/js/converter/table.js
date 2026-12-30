// Tables that come as text: csv files, and the web pages that banks call xls. They become an ordinary xlsx here, for a
// spreadsheet program is too clever with them: an account number loses its zeros, and 05/03/2026 becomes the 3rd of May.
import { ConvertError } from './error.js';
import { escape, packOffice, RELATIONSHIPS } from './office.js';

// ---- csv ----

/** @returns {string[][]} */
export function rowsOfCsv(text) {
  const named = text.match(/^sep=(.)\r?\n/i); // Excel's own way to say it
  const body = named ? text.slice(named[0].length) : text;
  return split(body, named?.[1] ?? separatorOf(body));
}

/** The one that gives the first lines the most columns, and all of them the same number. */
function separatorOf(text) {
  const start = text.slice(0, 20_000), isWhole = start.length === text.length;
  const score = (separator) => {
    const rows = split(start, separator);
    if (!isWhole && rows.length > 1) rows.pop(); // it breaks off
    const counts = rows.filter((row) => row.length > 1 || row[0]).map((row) => row.length), most = Math.max(0, ...counts);
    return most > 1 ? counts.filter((count) => count === most).length / counts.length + most / 1000 : 0;
  };
  const [best] = ['\t', ',', ';', '|'].map((separator) => [separator, score(separator)]).sort(([, a], [, b]) => b - a);
  return best[1] ? best[0] : null; // there is only one column
}

function split(text, separator) {
  const rows = [];
  let row = [], cell = '', at = 0;
  const end = new RegExp(`[${separator ? `\\${separator}` : ''}\\r\\n]`, 'g');
  while (at < text.length) {
    if (text[at] === '"') { // up to the next quote that does not stand twice
      let next = at + 1;
      for (;;) {
        next = text.indexOf('"', next);
        if (next < 0) next = text.length;
        if (text[next + 1] !== '"') break;
        next += 2;
      }
      cell = text.slice(at + 1, next).replaceAll('""', '"').replaceAll('\r\n', '\n');
      at = next + 1;
    }
    end.lastIndex = at;
    const stop = end.exec(text)?.index ?? text.length;
    cell += text.slice(at, stop);
    row.push(cell);
    cell = '';
    at = stop + 1;
    if (text[stop] === separator) {
      if (at < text.length) continue;
      row.push('');
    }
    if (text[stop] === '\r' && text[at] === '\n') at++;
    rows.push(row);
    row = [];
  }
  if (row.length) rows.push(row);
  return rows;
}

// ---- web pages ----

const SIGNS = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', euro: '€', pound: '£', yen: '¥', copy: '©', reg: '®', ndash: '–', mdash: '—', bull: '•', middot: '·', hellip: '…', lsquo: '‘', rsquo: '’', ldquo: '“', rdquo: '”' };

function readable(html) {
  const text = html.replace(/&(?:#(\d+)|#x([\da-f]+)|(\w+));?/gi, (all, decimal, hex, name) => {
    if (name) return SIGNS[name.toLowerCase()] ?? all;
    const code = decimal ? Number(decimal) : parseInt(hex, 16);
    return code > 0 && code < 0x110000 ? String.fromCodePoint(code) : '';
  });
  return text.split('\n').map((line) => line.trim()).join('\n').trim();
}

/** The lines of all tables, with an empty one between two tables. A cell that says so is a text: {text, isText}. */
export function rowsOfPage(html) {
  const page = html.replace(/<!--.*?-->|<(script|style|title)\b.*?<\/\1\s*>/gis, '');
  const rows = [], open = []; // tables in tables
  let below = []; // cells that reach down into the lines to come: [column, lines]

  function finishCell() {
    const table = open.at(-1);
    if (!table?.cell) return;
    const { text, isText, down, wide } = table.cell;
    table.cell = null;
    if (!table.row) return;
    while (below.some(([column]) => column === table.row.length)) table.row.push('');
    if (down > 1 && open.length === 1) for (let i = 0; i < wide; i++) below.push([table.row.length + i, down]);
    const content = readable(text);
    table.row.push(isText ? { text: content, isText } : content, ...Array(wide - 1).fill(''));
  }
  function finishRow() {
    finishCell();
    const table = open.at(-1);
    if (!table?.row) return;
    if (open.length === 1) below = below.map(([column, lines]) => [column, lines - 1]).filter(([, lines]) => lines > 0);
    if (table.hasTables && !table.row.some((cell) => cell.text ?? cell)) rows.splice(rows.indexOf(table.row), 1); // it only holds other tables
    table.row = null;
  }

  const number = (tag, name) => Math.min(1000, Math.max(1, parseInt(tag.match(new RegExp(`\\b${name}\\s*=\\s*["']?(\\d+)`, 'i'))?.[1] ?? 1, 10)));
  let at = 0;
  for (const { 0: tag, 1: ending, 2: name, index } of page.matchAll(/<(\/?)([a-z]\w*)\b(?:"[^"]*"|'[^']*'|[^"'>])*>/gi)) {
    const table = open.at(-1);
    if (table?.cell) table.cell.text += page.slice(at, index).replace(/\s+/g, ' ');
    at = index + tag.length;
    switch (ending + name.toLowerCase()) {
      case 'table':
        if (table) table.hasTables = true;
        else if (rows.length) rows.push([]);
        open.push({ row: null, cell: null });
        break;
      case '/table':
        finishRow();
        open.pop();
        if (!open.length) below = [];
        break;
      case 'tr':
        if (!table) break;
        finishRow();
        rows.push(table.row = []);
        break;
      case '/tr': finishRow(); break;
      case 'td': case 'th':
        if (!table) break;
        finishCell();
        if (!table.row) rows.push(table.row = []);
        table.cell = { text: '', isText: /mso-number-format:\s*["']?\\?@/i.test(tag), down: number(tag, 'rowspan'), wide: number(tag, 'colspan') };
        break;
      case '/td': case '/th': finishCell(); break;
      case 'br': case '/p': case '/div': case '/li':
        if (table?.cell) table.cell.text += '\n';
        break;
      default:
    }
  }
  while (open.length) {
    finishRow();
    open.pop();
  }
  return rows;
}

// ---- what a cell means ----

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const TIME = String.raw`(?:([ T])(\d\d?):(\d\d)(?::(\d\d)(?:\.\d+)?)?(?: ?([AP]M))?)?`;
const DATE = new RegExp(String.raw`^(\d\d?)([/.-])(\d\d?)\2(\d{4}|\d\d)${TIME}$`, 'i');
const DATE_BY_YEAR = new RegExp(String.raw`^(\d{4})([/-])(\d\d)\2(\d\d)${TIME}$`, 'i');
const DATE_BY_NAME = new RegExp(String.raw`^(\d\d?)([ -])(${MONTHS.join('|')})\2(\d{4}|\d\d)${TIME}$`, 'i');
const NUMBER = /^(-?)(₹ ?)?(\d+|\d{1,3}(?:,\d\d\d?)*,\d{3})(\.\d+)?(%)?$/;

const MOST_DIGITS = 11; // a longer one is the number of an account, and a sheet would show it as 1.2E+12
const BUILT_IN = { General: 0, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10 };

/** @returns {{value: number, code: string}|null} the number that a sheet keeps, and how it shows it. null: it is a text */
function meaningOf(text, monthFirst) {
  const number = text.match(NUMBER);
  if (number) {
    const [, minus, rupees, whole, decimals = '', percent] = number, digits = whole.replaceAll(',', '');
    if (/^0\d/.test(digits) || digits.length + decimals.length > 16 || (digits.length > MOST_DIGITS && digits === whole)) return null;
    const isGrouped = whole !== digits || rupees, places = '0'.repeat(Math.max(0, decimals.length - 1));
    let code = isGrouped ? '#,##0' : '0';
    if (places) code += `.${places}`;
    if (rupees) code = `"₹"${code}`;
    if (percent) code += '%';
    if (!isGrouped && !percent && places.length !== 2) code = 'General';
    return { value: Number(`${minus}${digits}${decimals}${percent ? 'e-2' : ''}`), code };
  }
  const { length } = text;
  if (length < 6 || length > 32) return null;
  let match = text.match(DATE);
  if (match) {
    const [, first, sign, second, year, ...time] = match;
    const inOrder = monthFirst ? [second, first] : [first, second], codes = [['d', 'dd'][first.length - 1], ['m', 'mm'][second.length - 1]];
    if (monthFirst) codes.splice(0, 2, ['m', 'mm'][first.length - 1], ['d', 'dd'][second.length - 1]);
    return date(year, inOrder[1], inOrder[0], [...codes, year.length === 4 ? 'yyyy' : 'yy'].join(sign === '/' ? '/' : `\\${sign}`), time);
  }
  match = text.match(DATE_BY_YEAR);
  if (match) {
    const [, year, sign, month, day, ...time] = match;
    return date(year, month, day, ['yyyy', 'mm', 'dd'].join(sign === '/' ? '/' : `\\${sign}`), time);
  }
  match = text.match(DATE_BY_NAME);
  if (match) {
    const [, day, sign, month, year, ...time] = match;
    return date(year, MONTHS.indexOf(month.toLowerCase()) + 1, day, [['d', 'dd'][day.length - 1], 'mmm', year.length === 4 ? 'yyyy' : 'yy'].join(`\\${sign}`), time);
  }
  return null;
}

function date(yearText, monthText, dayText, code, [between, hourText, minuteText, secondText, half]) {
  const [month, day, hour = 0, minute = 0, second = 0] = [monthText, dayText, hourText, minuteText, secondText].map((part) => (part === undefined ? undefined : Number(part)));
  const year = yearText.length === 4 ? Number(yearText) : Number(yearText) + (Number(yearText) < 30 ? 2000 : 1900);
  const at = new Date(Date.UTC(year, month - 1, day));
  if (at.getUTCMonth() !== month - 1 || at.getUTCDate() !== day || year < 1901 || year > 2200) return null;
  if (hour > (half ? 12 : 23) || (half && hour === 0) || minute > 59 || second > 59) return null;
  const hours = half ? (hour % 12) + (/p/i.test(half) ? 12 : 0) : hour;
  const value = (at - Date.UTC(1899, 11, 30)) / 86_400_000 + (hours * 3600 + minute * 60 + second) / 86_400;
  if (!between) return { value, code };
  return { value, code: `${code} ${['h', 'hh'][hourText.length - 1]}:mm${secondText ? ':ss' : ''}${half ? ' AM/PM' : ''}` };
}

/** Whether 03/05/2026 is the 5th of March: only when the table has dates that cannot be meant otherwise. */
function isMonthFirst(rows) {
  let found = false;
  for (const row of rows) {
    for (const cell of row) {
      const match = typeof cell === 'string' && cell.length < 33 && cell.trim().match(DATE);
      if (!match) continue;
      if (Number(match[1]) > 12) return false;
      found ||= Number(match[3]) > 12;
    }
  }
  return found;
}

// ---- the sheet ----

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const ROWS = 1_048_576, COLUMNS = 16_384, LETTERS = 32_767; // as many as Excel has

function columnName(index) {
  let name = '';
  for (let rest = index + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + ((rest - 1) % 26)) + name;
  return name;
}

/** @param {(string|{text: string, isText: boolean}|undefined)[][]} rows @returns {Uint8Array} the xlsx */
export function sheetOf(rows) {
  if (rows.length > ROWS || rows.some((row) => row.length > COLUMNS)) throw new ConvertError('tooLarge', 'more than a sheet can hold');
  const monthFirst = isMonthFirst(rows), names = [], widths = [], looks = new Map([['General', 0]]);
  const lookOf = (code) => looks.get(code) ?? looks.set(code, looks.size).get(code);

  const cellOf = (cell, row, column) => {
    const text = (cell?.text ?? cell ?? '').trim();
    if (!text) return '';
    if (text.length > LETTERS) throw new ConvertError('tooLarge', 'more letters than a cell can hold');
    const address = `r="${names[column] ??= columnName(column)}${row + 1}"`;
    widths[column] = Math.max(widths[column] ?? 0, Math.min(60, Math.max(...text.split('\n').map(({ length }) => length))));
    const meaning = cell.isText ? null : meaningOf(text, monthFirst);
    if (meaning) return `<c ${address} s="${lookOf(meaning.code)}"><v>${meaning.value}</v></c>`;
    const [, bare = text] = text.match(/^="([^"]*)"$/) ?? []; // how some programs save a number from being shortened
    return `<c ${address}${bare.includes('\n') ? ` s="${lookOf('lines')}"` : ''} t="inlineStr"><is><t xml:space="preserve">${escape(bare)}</t></is></c>`;
  };
  const lines = rows.map((row, i) => {
    const content = row.map((cell, j) => cellOf(cell, i, j)).join('');
    return content && `<row r="${i + 1}">${content}</row>`;
  });

  const columns = Array.from(widths, (width, i) => `<col min="${i + 1}" max="${i + 1}" width="${Math.max(9, (width ?? 0) * 1.1 + 2).toFixed(1)}" customWidth="1"/>`).join('');
  const codes = [...looks.keys()], own = codes.filter((code) => !(code in BUILT_IN) && code !== 'lines');
  const numberFormats = own.map((code, i) => `<numFmt numFmtId="${164 + i}" formatCode="${escape(code)}"/>`).join('');
  const looksXml = codes.map((code) => (code === 'lines' ? '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf>'
    : `<xf numFmtId="${BUILT_IN[code] ?? 164 + own.indexOf(code)}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`)).join('');

  return packOffice('xl/workbook.xml', `${TYPE}.sheet.main+xml`, `<workbook xmlns="${MAIN}" xmlns:r="${RELATIONSHIPS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`, [
    ['worksheet', 'worksheets/sheet1.xml', `${TYPE}.worksheet+xml`, `<worksheet xmlns="${MAIN}">${columns && `<cols>${columns}</cols>`}<sheetData>${lines.join('')}</sheetData></worksheet>`],
    ['styles', 'styles.xml', `${TYPE}.styles+xml`, `<styleSheet xmlns="${MAIN}">${own.length ? `<numFmts count="${own.length}">${numberFormats}</numFmts>` : ''}<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${codes.length}">${looksXml}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
  ]);
}
