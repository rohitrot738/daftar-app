// The group "font" of the menu "home", for documents and presentations. Sheets have their own in sheet-font.js.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { moreColours } from './more-colours.js';

export const USUAL_FONTS = ['Calibri', 'Cambria', 'Arial', 'Times New Roman', 'Courier New', 'Nirmala UI', 'Mangal', 'Aparajita', 'Kokila'];
const SIGNS = ['Symbol', 'Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings']; // pictures instead of letters
const LOW = 1, HIGH = 2; // the engine's numbers for letters above and below the line
const MARKERS = { // the only ones that a docx knows
  yellow: 'FFFF00', brightGreen: '00FF00', turquoise: '00FFFF', pink: 'FF00FF', blue: '0000FF', red: 'FF0000', darkBlue: '000080', teal: '008080',
  green: '008000', purple: '800080', darkRed: '800000', olive: '808000', grey: '808080', lightGrey: 'C0C0C0', black: '000000',
};

/** Keeps what this group shows up to date in `state`. */
export function followFont({ on }, state) {
  on('asc_onFontFamily', (font) => state.set({ font: font.get_Name() || undefined }));
  on('asc_onStrikeout', (strike) => state.set({ strike: Boolean(strike) }));
  on('asc_onVerticalAlign', (level) => state.set({ level }));
  on('asc_onTextCaps', (caps) => state.set({ caps: Boolean(caps) }));
  on('asc_onTextSmallCaps', (smallCaps) => state.set({ smallCaps: Boolean(smallCaps) }));
  on('asc_onTextSpacing', (spacing) => state.set({ spacing: spacing === undefined ? undefined : toPoints(spacing) }));
  on('asc_onTextHighLight', (colour) => state.set({ marker: colour?.get_r?.() === undefined ? null : hexOf(colour) }));
}

const hexOf = (colour) => [colour.get_r(), colour.get_g(), colour.get_b()].map((part) => part.toString(16).padStart(2, '0')).join('').toUpperCase();
const MM_PER_POINT = 25.4 / 72;
const toPoints = (mm) => Math.round(mm / MM_PER_POINT * 20) / 20; // a file has whole twentieths

/** The line to choose a font. @param {(name: string) => void} pick */
export const fontList = (engine, pick) => ({
  id: 'font',
  value: (now) => now.font ?? t('part.mixed'),
  list: ({ font }) => [...new Set([font, ...engine.fontNames(), ...USUAL_FONTS])].filter(isShown).map((name) => ({
    id: `font-${name}`, name, font: engine.fontAddress(name), isOn: (now) => now.font === name, run: () => pick(name),
  })),
});
const isShown = (name) => name && !name.startsWith('+') && !SIGNS.includes(name); // "+mn-lt" stands for a font of the theme

/** @param {(type: number) => void} change  gets the engine's number for a way to write */
export function letterCases({ Asc: { c_oAscChangeTextCaseType: cases } }, change) {
  const letters = (id, text, type) => ({ id, text, run: () => change(type) });
  return {
    id: 'case',
    row: [
      letters('sentence', 'Abc def.', cases.SentenceCase), letters('lower', 'abc', cases.LowerCase), letters('upper', 'ABC', cases.UpperCase),
      letters('words', 'Abc Def', cases.CapitalizeWords), letters('swap', 'aBC', cases.ToggleCase),
    ],
  };
}

/**
 * @param {object} text  the tools of pageText()
 * @param {{caps(on), smallCaps(on), spacing(mm), marker(rgb: number[]|null)}} set  what documents and presentations do in their own ways
 * @param {{anyMarker?: boolean}} [options]  whether the file can keep every colour of a marker
 */
export function fontGroup(engine, text, set, { anyMarker = false } = {}) {
  const { api } = engine;
  const mark = (hex) => set.marker(hex.match(/../g).map((part) => parseInt(part, 16)));
  const level = (id, icon, number) => ({ id, ...icon, isOn: (now) => now.level === number, run: (now) => api.put_TextPrBaseline(now.level === number ? 0 : number) });
  return {
    id: 'font',
    parts: [
      fontList(engine, (name) => api.put_TextPrFontName(name)),
      { id: 'size', step: 1, min: 1, max: 300, digits: 1, value: (now) => now.size || undefined, set: (size) => api.put_TextPrFontSize(size), unit: t('unit.point') },
      { id: 'sizeStep', row: [{ id: 'larger', icon: 'text-increase', run: () => api.FontSizeIn() }, { id: 'smaller', icon: 'text-decrease', run: () => api.FontSizeOut() }] },
      {
        row: [
          text.bold, text.italic, text.underline,
          { id: 'strike', icon: 'strikethrough', isOn: (now) => now.strike, run: (now) => api.put_TextPrStrikeout(!now.strike) },
          level('high', { icon: 'superscript' }, HIGH),
          level('low', { icon: 'subscript' }, LOW),
          { id: 'clear', icon: 'clear-formatting', run: () => api.ClearFormating() },
        ],
      },
      { id: 'colour', row: text.colour.choices },
      moreColours('colour', ({ colour }) => colour, text.colour.pick),
      {
        id: 'marker',
        row: [
          { id: 'marker-none', icon: 'circle-off', isOn: (now) => now.marker === null, run: () => set.marker(null) },
          ...Object.entries(MARKERS).map(([name, hex]) => ({
            id: `marker-${hex}`, name: t(`colour.${name}`), swatch: `#${hex}`, isOn: (now) => now.marker === hex,
            run: () => mark(hex),
          })),
        ],
      },
      ...(anyMarker ? [moreColours('marker', ({ marker }) => marker, mark)] : []),
      letterCases(engine, (type) => api.asc_ChangeTextCase(type)),
      { id: 'caps', isOn: (now) => now.caps, run: (now) => set.caps(!now.caps) },
      { id: 'smallCaps', isOn: (now) => now.smallCaps, run: (now) => set.smallCaps(!now.smallCaps) },
      { id: 'spacing', step: 0.5, min: -10, max: 50, value: (now) => now.spacing, set: (points) => set.spacing(points * MM_PER_POINT), unit: t('unit.point') },
      {
        id: 'copyLook', icon: 'brush', closes: true,
        run() {
          engine.copyLook();
          toast(t('lookCopied'));
        },
      },
    ],
  };
}
