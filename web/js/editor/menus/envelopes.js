// Envelopes and labels, in the menu "mailings".
import { t } from '../../strings.js';
import { marked } from '../mail-address.js';

const CM = 10; // the engine counts in mm
/** Width and height in mm. */
const ENVELOPES = {
  DL: [220, 110], C6: [162, 114], C5: [229, 162], C4: [324, 229], '9 × 4 in': [228.6, 101.6], '10 × 4.5 in': [254, 114.3], '11 × 5 in': [279.4, 127], 'No. 10': [241.3, 104.8],
};
/** The labels on a sheet of A4: beside each other, below each other, width and height of each, and the gap beside it in mm. The rest of the paper is the same on all sides. */
const SHEETS = [
  [1, 2, 199.6, 143.5, 0], [2, 2, 105, 148.5, 0], [2, 3, 99.1, 93.1, 2.5], [2, 4, 99.1, 67.7, 2.5], [3, 4, 63.5, 72, 2.5], [2, 7, 99.1, 38.1, 2.5], [2, 8, 99.1, 33.9, 2.5],
  [3, 6, 63.5, 46.6, 2.5], [3, 7, 63.5, 38.1, 2.5], [3, 8, 63.5, 33.9, 2.5], [3, 10, 70, 29.7, 0], [4, 10, 52.5, 29.7, 0], [4, 12, 45.7, 21.2, 2.5], [5, 13, 38.1, 21.2, 2.5],
].map(([columns, rows, width, height, gap]) => ({ columns, rows, width, height, gap, rowGap: 0 }));
const A4 = { width: 210, height: 297 };

const round = (number) => Math.round(number * 100) / 100;
const near = (a, b) => Math.abs(a - b) < 0.05;

/** The address of everybody in the list, or one that the person writes. */
function receiver(id, address) {
  let isFromList = false, text = '';
  const hasList = () => address.pieces().length > 0;
  return {
    begin(chosenText) {
      isFromList = hasList();
      text = chosenText;
    },
    isFromList: () => isFromList,
    isThere: () => isFromList || text.trim() !== '',
    pieces: () => (isFromList ? address.pieces() : [text.trim()]),
    parts: () => [
      { id: `${id}List`, isOff: () => !hasList(), hint: 'hint.noList', isOn: () => isFromList, run: () => { isFromList = !isFromList; } },
      ...(isFromList ? [{ note: address.example }, { id: 'addressColumns', page: address.toggles }] : [{ id: `${id}${id === 'label' ? 'Text' : 'To'}`, field: 'lines', max: 1000, value: () => text, set: (written) => { text = written; } }]),
    ],
  };
}

/** @param {object} post  keeps the address of the sender */
export function envelopePage(engine, address, post) {
  const to = receiver('envelope', address);
  let size = ENVELOPES.DL, from = '';
  const nameOf = () => Object.keys(ENVELOPES).find((name) => ENVELOPES[name].every((length, i) => near(length, size[i])));
  const length = (id, i) => ({ id, unit: t('unit.cm'), step: 0.5, min: 8, max: 45, value: () => size[i] / CM, set: (cm) => { size = size.map((now, j) => (i === j ? cm * CM : now)); } });
  return {
    id: 'mailEnvelope',
    opens() {
      to.begin(engine.chosenLines());
      from = post.sender;
    },
    follows: to.isFromList,
    page: () => [
      ...to.parts(),
      { id: 'envelopeFrom', field: 'lines', max: 1000, value: () => from, set: (text) => { from = text; } },
      {
        id: 'envelopeSize', value: () => nameOf() ?? t('part.own'),
        list: () => Object.entries(ENVELOPES).map(([name, [width, height]]) => ({
          id: `envelope-${name}`, name: t('envelope.size', { name, width: round(width / CM), height: round(height / CM) }), isOn: () => nameOf() === name, run: () => { size = ENVELOPES[name]; },
        })),
      },
      length('envelopeWidth', 0), length('envelopeHeight', 1),
      {
        id: 'envelopeMake', icon: 'mail', closes: true, writes: false, isOff: () => !to.isThere(), hint: 'hint.noAddress',
        run() {
          post.keepSender(from.trim());
          engine.addEnvelope({ width: size[0], height: size[1], from: [from.trim()], to: to.pieces() });
        },
      },
      { note: t('envelope.note') },
    ],
  };
}

export function labelsPage(engine, address) {
  const on = receiver('label', address);
  let sheet = SHEETS[8];
  const count = ({ columns, rows }) => columns * rows;
  const isLike = (other) => ['columns', 'rows', 'width', 'height', 'gap', 'rowGap'].every((key) => near(sheet[key], other[key]));
  const set = (key, value) => { sheet = { ...sheet, [key]: value }; };
  const number = (id, key, max) => ({ id, step: 1, min: 1, max, digits: 0, value: () => sheet[key], set: (value) => set(key, value) });
  const length = (id, key, min, max) => ({ id, unit: t('unit.cm'), step: 0.1, min, max, value: () => sheet[key] / CM, set: (cm) => set(key, cm * CM) });
  const nameOf = (one) => t('labels.size', { count: count(one), width: round(one.width / CM), height: round(one.height / CM) });
  /** Whether so many labels have room on the paper. */
  const fits = () => sheet.columns * sheet.width + (sheet.columns - 1) * sheet.gap <= A4.width + 0.05 && sheet.rows * sheet.height + (sheet.rows - 1) * sheet.rowGap <= A4.height + 0.05;
  return {
    id: 'mailLabels', isOff: () => !engine.isBlank(), hint: 'hint.labelsNew',
    opens: () => on.begin(''),
    follows: on.isFromList,
    page: () => [
      ...on.parts(),
      { id: 'labelSheet', value: () => nameOf(sheet), list: () => SHEETS.map((one) => ({ id: `labels-${count(one)}`, name: nameOf(one), isOn: () => isLike(one), run: () => { sheet = one; } })) },
      { id: 'labelMake', icon: 'layout-grid', closes: true, writes: false, isOff: () => !on.isThere() || !fits(), hint: 'hint.labelMake', run: () => engine.addLabels({ ...sheet, pieces: on.pieces(), next: on.isFromList() ? marked(t('tool.mailNext')) : null }) },
      number('labelColumns', 'columns', 10), number('labelRows', 'rows', 30),
      length('labelWidth', 'width', 1, 21), length('labelHeight', 'height', 0.5, 29.7), length('labelGap', 'gap', 0, 5), length('labelRowGap', 'rowGap', 0, 5),
      { note: t('labels.note') },
    ],
  };
}
