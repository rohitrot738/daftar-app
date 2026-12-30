// The row of tools below a PDF: those for reading, and while somebody draws, those of the pens.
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
  let isPlacing = false; // the next tap says where a note goes

  const FOR_READING = () => [[
    { id: 'draw', name: t('pdf.draw'), icon: 'brush', run: draw },
    { id: 'note', name: t('pdf.note'), icon: 'message-plus', isOn: () => isPlacing, run: () => place(!isPlacing) },
    { id: 'marks', name: t('pdf.marks'), icon: 'notes', run: page.marks },
    { id: 'search', name: t('search'), icon: 'search', run: page.search },
    { id: 'page', name: t('pdf.goTo'), text: () => `${pdf.current() + 1}/${pdf.count()}`, run: page.page },
    { id: 'contents', name: t('pdf.contents'), icon: 'list', isOff: () => !pdf.contents().length, hint: 'pdf.noContents', run: page.contents },
    { id: 'fit', name: t('pdf.fitPage'), icon: 'arrow-autofit-height', isOn: page.isWhole, run: page.fit },
    { id: 'night', name: t('pdf.night'), icon: 'moon', isOn: page.isDark, run: page.night },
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

  function fill() {
    row.fill(pen.isOn() ? forDrawing() : FOR_READING());
    row.update();
  }
  /** The buttons after this one are for it. */
  function take(tool) {
    looks.changePen({ tool });
    fill();
    if (tool === 'eraser') toast(t('ink.eraser'));
  }
  function draw() {
    place(false);
    page.begin();
    pen.start();
    fill();
    toast(t('ink.pen'));
  }
  function stop() {
    pen.stop();
    fill();
  }
  function place(isOn) {
    isPlacing = isOn;
    if (isOn) toast(t('pdf.noteWhere'));
    row.update();
  }
  fill();

  return {
    update: row.update,
    isPlacing: () => isPlacing,
    place,
    /** One step back. @returns {boolean} whether there was one */
    back() {
      if (!isPlacing && !pen.isOn()) return false;
      if (pen.isOn()) stop();
      place(false);
      return true;
    },
  };
}
