// The row of tools below a PDF: those for reading, while somebody draws those of the pens, and those to fill in a page.
import { isOff } from '../editor/lock.js';
import { createState } from '../editor/state.js';
import { createRow } from '../editor/tool-row.js';
import { t } from '../strings.js';
import { toast } from '../ui.js';
import { coloursFor, widthsFor } from './looks.js';

/** @param {object} page  what the page does and knows, see main.js */
export function createTools(bar, page) {
  const { pdf, looks, pen } = page, { pens } = looks, state = createState();
  const row = createRow(bar, state, (tool) => {
    if (isOff(tool, state.now)) return toast(t(tool.hint));
    tool.run();
    row.update();
  });
  let placing = null; // what the next tap on a page puts there: a 'note', or a kind of write.js
  let isFilling = false;

  const FOR_READING = () => [[
    { id: 'fill', name: t('pdf.fill'), icon: 'forms', run: fillIn },
    { id: 'draw', name: t('pdf.draw'), icon: 'brush', run: draw },
    { id: 'note', name: t('pdf.note'), icon: 'message-plus', isOn: () => placing === 'note', run: () => place(placing ? null : 'note') },
    { id: 'marks', name: t('pdf.marks'), icon: 'notes', run: page.marks },
    { id: 'search', name: t('search'), icon: 'search', run: page.search },
    { id: 'page', name: t('pdf.goTo'), text: () => `${pdf.current() + 1}/${pdf.count()}`, run: page.page },
    { id: 'contents', name: t('pdf.contents'), icon: 'list', isOff: () => !pdf.hasContents(), hint: 'pdf.noContents', run: page.contents },
    { id: 'fit', name: t('pdf.fitPage'), icon: 'arrow-autofit-height', isOn: page.isWhole, run: page.fit },
    { id: 'night', name: t('pdf.night'), icon: 'moon', isOn: page.isDark, run: page.night },
    { id: 'arrange', name: t('pages.arrange'), icon: 'files', run: page.arrange },
    { id: 'send', name: t('button.send'), icon: 'share', run: page.send },
  ]];

  const holds = (tool) => ({ isOn: () => pens.tool === tool, run: () => take(tool) });
  function forDrawing() {
    const { tool } = pens, now = () => pens[tool];
    const change = (values) => looks.changePen(values);
    return [
      [{ id: 'done', name: t('pdf.done'), icon: 'check', run: stop }],
      [{ id: 'pen', name: t('pdf.pen'), icon: 'ballpen', ...holds('pen') }, { id: 'marker', name: t('tool.highlighter'), icon: 'highlight', ...holds('marker') }, { id: 'eraser', name: t('pdf.eraser'), icon: 'eraser', ...holds('eraser') }],
      ...(tool === 'eraser' ? [] : [
        coloursFor(tool === 'marker').map(({ color, name }) => ({ id: `colour-${color}`, name, swatch: `#${color}`, isOn: () => now().color === color, run: () => change({ color }) })),
        widthsFor(tool).map(({ element, name, width }, i) => ({ id: `width-${i}`, name, draws: element, isOn: () => now().width === width, run: () => change({ width }) })),
      ]),
    ];
  }

  const puts = (kind) => ({ isOn: () => placing === kind, run: () => place(placing === kind ? null : kind) });
  const FOR_FILLING = () => [
    [{ id: 'done', name: t('pdf.done'), icon: 'check', run: stop }],
    ...(page.hasForm() ? [[{ id: 'fields', name: t('form.fields'), icon: 'forms', run: page.fields }]] : []),
    [
      { id: 'text', name: t('pdf.text'), icon: 'cursor-text', ...puts('text') }, { id: 'tick', name: t('pdf.tick'), icon: 'square-check', ...puts('tick') },
      { id: 'cross', name: t('pdf.cross'), icon: 'square-x', ...puts('cross') }, { id: 'date', name: t('pdf.today'), icon: 'calendar', ...puts('date') },
      { id: 'sign', name: t('pdf.sign'), icon: 'signature', ...puts('sign') },
    ],
  ];

  function fill() {
    row.fill(pen.isOn() ? forDrawing() : isFilling ? FOR_FILLING() : FOR_READING());
    row.update();
  }
  /** The buttons after this one are for it. */
  function take(tool) {
    looks.changePen({ tool });
    fill();
    if (tool === 'eraser') toast(t('ink.eraser'));
  }
  function fillIn() {
    place(null);
    page.begin();
    isFilling = true;
    fill();
  }
  function draw() {
    place(null);
    page.begin();
    pen.start();
    fill();
    toast(t('ink.pen'));
  }
  function stop() {
    pen.stop();
    placing = null;
    isFilling = false;
    fill();
  }
  function place(kind) {
    placing = kind;
    if (kind) toast(kind === 'note' ? t('pdf.noteWhere') : t(`pdf.where.${kind}`));
    row.update();
  }
  fill();

  return {
    update: row.update,
    placing: () => placing,
    /** Something was put on a page. Ticks and crosses go on, one after the other. */
    placed() {
      if (!['tick', 'cross'].includes(placing)) placing = null;
      row.update();
    },
    /** One step back. @returns {boolean} whether there was one */
    back() {
      if (!placing && !pen.isOn() && !isFilling) return false;
      if (placing) place(null);
      else stop();
      return true;
    },
  };
}
