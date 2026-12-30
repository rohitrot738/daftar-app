// Where a picture, a shape or a chart of a document is: in the text or beside it.
import { t } from '../../strings.js';
import { placeParts } from './place.js';
import { length } from './small-parts.js';
import { wordsPage } from './words.js';

const SIDES = ['top', 'bottom', 'left', 'right'];
const WRAPS = [ // in the order of the engine's numbers
  { id: 'inline', icon: 'float-none' }, { id: 'square', icon: 'float-left' }, { id: 'tight', icon: 'layers-intersect' }, { id: 'through', icon: 'layers-subtract' },
  { id: 'topAndBottom', icon: 'float-center' }, { id: 'behind', icon: 'stack-back' }, { id: 'inFront', icon: 'stack-front' },
];
const INLINE = 0;

/** @param {(() => object|null) & {change: Function}} drawing  what followDrawing() gives */
export function placeInText(engine, drawing) {
  const { Asc } = engine;
  const onPage = (values) => engine.onPage(() => drawing.change(values)); // in the phone view a picture has no place of its own
  const isInline = () => drawing()?.wrap === INLINE;
  const { c_oAscRelativeFromH: H, c_oAscRelativeFromV: V, c_oAscAlignH: X, c_oAscAlignV: Y } = Asc;
  const across = {
    froms: { column: H.Column, margin: H.Margin, page: H.Page, character: H.Character, leftMargin: H.LeftMargin, rightMargin: H.RightMargin, insideMargin: H.InsideMargin, outsideMargin: H.OutsideMargin },
    aligns: { left: X.Left, center: X.Center, right: X.Right, inside: X.Inside, outside: X.Outside },
    icons: { left: { icon: 'layout-align-left' }, center: { icon: 'layout-align-center' }, right: { icon: 'layout-align-right' } },
  };
  const down = {
    froms: { paragraph: V.Paragraph, margin: V.Margin, page: V.Page, line: V.Line, topMargin: V.TopMargin, bottomMargin: V.BottomMargin, insideMargin: V.InsideMargin, outsideMargin: V.OutsideMargin },
    aligns: { top: Y.Top, center: Y.Center, bottom: Y.Bottom, inside: Y.Inside, outside: Y.Outside },
    icons: { top: { icon: 'layout-align-top' }, center: { icon: 'layout-align-middle' }, bottom: { icon: 'layout-align-bottom' } },
  };
  const inOrder = (order) => ({ isOff: isInline, hint: 'hint.inline', run: () => onPage({ order }) });
  return {
    id: 'drawingPlace',
    parts: [
      {
        id: 'drawingWrap', isOff: () => !drawing()?.canFloat, hint: 'hint.cannotFloat', value: () => { const wrap = WRAPS[drawing()?.wrap]; return wrap ? t(`wrap.${wrap.id}`) : ''; },
        list: () => WRAPS.map(({ id, icon }, wrap) => ({ id: `wrap-${id}`, icon, name: t(`wrap.${id}`), isOn: () => drawing()?.wrap === wrap, run: () => onPage({ wrap }) })),
      },
      {
        id: 'drawingWhere', isOff: isInline, hint: 'hint.inline',
        page: () => [
          ...placeParts('X', across, () => drawing()?.placeX, (placeX) => onPage({ placeX })), ...placeParts('Y', down, () => drawing()?.placeY, (placeY) => onPage({ placeY })),
          ...SIDES.map((side) => length(`placeGap-${side}`, () => drawing()?.gaps[side], (mm) => onPage({ gaps: { ...drawing().gaps, [side]: mm } }), { name: t(`gap.${side}`), step: 0.1, max: 20 })),
          { id: 'drawingOverlaps', isOn: () => drawing()?.overlaps, run: () => onPage({ overlaps: !drawing().overlaps }) },
        ],
      },
      { id: 'drawingOrder', row: [{ id: 'toFront', icon: 'stack-front', ...inOrder(0) }, { id: 'forward', icon: 'stack-forward', ...inOrder(1) }, { id: 'backward', icon: 'stack-backward', ...inOrder(3) }, { id: 'toBack', icon: 'stack-back', ...inOrder(2) }] },
      wordsPage('drawingWords', () => drawing() ?? { title: '', words: '' }, drawing.change),
    ],
  };
}
