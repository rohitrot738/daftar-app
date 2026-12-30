// The groups "font" and "colours" of the menu "home" of a sheet.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { fontList, letterCases } from './font.js';
import { moreColours } from './more-colours.js';
import { bordersPart } from './sheet-borders.js';

const UNDERLINES = ['none', 'single', 'double', 'singleAccounting', 'doubleAccounting'];

/**
 * @param {object} text  the tools of textTools()
 * @param {object[]} fill  the buttons for the colour of a cell
 * @param {(change: (value: any) => void) => (value: any) => void} chosen  changes the chosen letters of an open cell, or whole cells
 * @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells
 */
export function sheetFontGroups(engine, { text, fill, pickFill }, { chosen, cells }) {
  const { api } = engine;
  const underline = chosen((kind) => engine.setUnderline(kind));
  return [
    {
      id: 'font',
      parts: [
        fontList(engine, chosen((name) => api.asc_setCellFontName(name))),
        { id: 'size', step: 1, min: 1, max: 409, digits: 1, value: (now) => now.size || undefined, set: chosen((size) => api.asc_setCellFontSize(size)), unit: t('unit.point') },
        {
          row: [
            text.bold, text.italic, text.underline,
            { id: 'strike', icon: 'strikethrough', isOn: (now) => now.strike, run: (now) => chosen((on) => api.asc_setCellStrikeout(on))(!now.strike) },
            { id: 'high', icon: 'superscript', isOn: (now) => now.high, run: (now) => chosen((on) => api.asc_setCellSuperscript(on))(!now.high) },
            { id: 'low', icon: 'subscript', isOn: (now) => now.low, run: (now) => chosen((on) => api.asc_setCellSubscript(on))(!now.low) },
          ],
        },
        {
          id: 'underlines',
          value: (now) => (now.underlined ? t(`tool.under-${now.underlined}`) : ''),
          list: () => UNDERLINES.map((kind) => ({ id: `under-${kind}`, isOn: (now) => now.underlined === kind, run: () => underline(kind) })),
        },
        { ...letterCases(engine, chosen((type) => api.asc_ChangeTextCase(type))), needsAll: 'text' },
        {
          id: 'copyLook', needs: 'nothing', icon: 'brush', closes: true, writes: false,
          run: cells(() => {
            engine.copyLook();
            toast(t('cellLookCopied'));
          }),
        },
      ],
    },
    {
      id: 'colours',
      parts: [
        { id: 'colour', row: text.colour.choices },
        moreColours('colour', ({ colour }) => colour, text.colour.pick),
        { id: 'fill', row: fill },
        moreColours('fill', (now) => now.fill, pickFill),
        bordersPart(engine, cells),
      ],
    },
  ];
}
