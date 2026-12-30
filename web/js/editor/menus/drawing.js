// The menus "picture", "shape", "chart", "smartArt" and "slicer", and on slides "table". Each is there as long as one of its kind is chosen, or the caret is in it.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';
import { colours } from '../tools-text.js';
import { chartGroups } from './chart.js';
import { chosenOf, drawingsList } from './drawings-list.js';
import { fillName, fillParts } from './fill-parts.js';
import { shapeRows } from './insert.js';
import { linePart } from './line-parts.js';
import { moreColours } from './more-colours.js';
import { length, percent, sizeParts } from './small-parts.js';
import { smartArtGroups } from './smart-art.js';

const SIDES = ['top', 'bottom', 'left', 'right'];
// Where a shadow falls to, by the corner or side that it stays with.
const SHADOWS = {
  tl: { icon: 'arrow-down-right' }, t: { icon: 'arrow-down' }, tr: { icon: 'arrow-down-left' }, l: { icon: 'arrow-right' }, ctr: { icon: 'circle-dot' }, r: { icon: 'arrow-left' },
  bl: { icon: 'arrow-up-right' }, b: { icon: 'arrow-up' }, br: { icon: 'arrow-up-left' },
};

/**
 * @param {(() => object|null) & {change: Function, ownSize: Function}} drawing  what followDrawing() gives
 * @param {{choosePicture: () => Promise<Blob|undefined>, keepPicture: (address: string) => void, place: object, numbers: Function, slicer?: object[], table?: object[], onSlide?: boolean}} options
 *   place: the group for where it is. numbers: see chart.js. slicer: the groups about slicers, in a sheet. table: those about one table, where it is a drawing. media: the group about sound and video.
 *   onSlide: there is a slide with sides, to which even one alone can go
 */
export function drawingMenus(engine, drawing, { choosePicture, keepPicture, place, numbers, slicer, table, media, onSlide = false }) {
  const { api, Asc } = engine;
  const { change } = drawing;
  const address = async () => { const picture = await choosePicture(); return picture && engine.pictureAddress(picture); };

  // ---- the outline, the shadow ----

  const line = linePart('drawingLine', () => drawing()?.line, (line) => change({ line }), { hasArrows: () => drawing().hasArrows });

  const shadowNow = () => drawing()?.shadow, editShadow = (part) => change({ shadow: { ...shadowNow(), ...part } });
  const shadow = {
    id: 'drawingShadow', value: () => (shadowNow() ? (shadowNow().preset ? t(`shadow.${shadowNow().preset}`) : t('part.own')) : t('part.none')),
    page: () => [
      {
        id: 'shadowPlace', wraps: true,
        row: [
          { id: 'shadow-none', icon: 'circle-off', name: t('part.none'), isOn: () => !shadowNow(), run: () => change({ shadow: null }) },
          ...Object.entries(SHADOWS).map(([preset, icon]) => ({ id: `shadow-${preset}`, ...icon, name: t(`shadow.${preset}`), isOn: () => shadowNow()?.preset === preset, run: () => change({ shadow: { preset } }) })),
        ],
      },
      { id: 'shadowColour', row: colours('shadowColour', (colour) => editShadow({ colour }), () => shadowNow()?.colour ?? null) },
      moreColours('shadowColour', () => shadowNow()?.colour ?? null, (colour) => editShadow({ colour })),
      percent('shadowFaint', () => shadowNow()?.faint, (faint) => editShadow({ faint }), { isOff: () => !shadowNow() }),
      { id: 'shadowDistance', step: 1, min: 0, max: 100, digits: 1, unit: t('unit.point'), isOff: () => !shadowNow(), value: () => shadowNow() && shadowNow().distance / 25.4 * 72, set: (points) => editShadow({ distance: points / 72 * 25.4 }) },
      { id: 'shadowAngle', step: 15, min: 0, max: 359, digits: 0, unit: '\u00b0', isOff: () => !shadowNow(), value: () => shadowNow()?.angle, set: (angle) => editShadow({ angle }) },
      { id: 'shadowSize', step: 5, min: 1, max: 200, digits: 0, unit: '%', isOff: () => !shadowNow(), value: () => shadowNow()?.size, set: (size) => editShadow({ size }) },
    ],
  };

  // ---- the picture itself ----

  const shapes = (id, use) => shapeRows(engine, { prefix: 'preset', use, isOn: (preset) => drawing()?.preset === preset }).filter((row) => id === 'shape' || row.id !== 'shapes.lines');
  const byHand = (id, begin, says, more) => ({ id, closes: true, writes: false, run() { if (engine.onPage(begin) !== false) toast(says); }, ...more });
  const save = { id: 'drawingSave', icon: 'photo-down', needs: 'nothing', closes: true, writes: false, run: () => keepPicture(engine.drawingAsPicture()) };
  const picture = {
    id: 'pictureItself',
    parts: [
      { id: 'pictureOther', icon: 'photo', async run() { const url = await address(); if (url) change({ address: url }); } },
      {
        id: 'pictureCrop',
        page: () => [
          byHand('cropByHand', () => api.asc_startEditCrop(), t('hint.crop'), { icon: 'crop' }),
          { id: 'cropEnd', icon: 'check', isOff: () => !drawing()?.isBeingCropped, run: () => api.asc_endEditCrop() },
          { id: 'cropFill', icon: 'aspect-ratio', run: () => engine.onPage(() => api.asc_cropFill()) },
          { id: 'cropFit', icon: 'resize', run: () => engine.onPage(() => api.asc_cropFit()) },
          { id: 'pictureShape', page: () => shapes('picture', (preset) => change({ preset })) },
          { id: 'cropBack', icon: 'arrow-back-up', isOff: () => !drawing()?.isCropped, run: () => change({ uncropped: true }) },
        ],
      },
      percent('pictureFaint', () => drawing()?.faint, (faint) => change({ faint })),
      line, shadow, save,
    ],
  };

  // ---- a shape ----

  const letters = () => drawing()?.art ?? { fill: { kind: null, faint: 0 }, line: null, form: null };
  const shape = {
    id: 'shapeItself',
    parts: [
      { id: 'shapeFill', isOff: () => !drawing()?.canFill, hint: 'hint.noFill', value: () => fillName(drawing()?.fill ?? {}), follows: () => drawing()?.fill?.kind, page: () => fillParts(['none', 'colour', 'gradient', 'pattern', 'picture'], () => drawing().fill, (fill) => change({ fill }), engine, address) },
      line, shadow,
      { id: 'shapeForm', page: () => shapes('shape', (preset) => change({ preset })) },
      byHand('shapePoints', () => api.asc_editPointsGeometry(), t('hint.points'), { icon: 'vector-triangle', isOff: () => !api.asc_canEditGeometry(), hint: 'hint.noPoints' }),
      save,
    ],
  };
  const { Asc: { c_oAscVAlign: { Top, Center, Bottom }, c_oAscVertDrawingText: { normal, vert, vert270 } } } = engine;
  const has = (key, value) => ({ isOn: () => drawing()?.[key] === value, run: () => change({ [key]: value }) });
  const noText = { isOff: () => !drawing()?.hasText, hint: 'hint.noText' };
  const inShape = {
    id: 'shapeText',
    parts: [
      { id: 'shapeVertical', row: [{ id: 'shapeTop', icon: 'layout-align-top', ...has('anchor', Top) }, { id: 'shapeMiddle', icon: 'layout-align-middle', ...has('anchor', Center) }, { id: 'shapeBottom', icon: 'layout-align-bottom', ...has('anchor', Bottom) }] },
      { id: 'shapeDirection', row: [{ id: 'shapeAcross', icon: 'arrow-right', ...has('direction', normal) }, { id: 'shapeDown', icon: 'arrow-down', ...has('direction', vert) }, { id: 'shapeUp', icon: 'arrow-up', ...has('direction', vert270) }] },
      { id: 'shapeGrows', isOn: () => drawing()?.fit === 1, run: () => change({ fit: drawing().fit === 1 ? 0 : 1 }), ...noText },
      {
        id: 'shapeMargins', ...noText,
        page: () => [
          ...SIDES.map((side) => length(`shapeMargin-${side}`, () => drawing().margins[side], (mm) => change({ margins: { ...drawing().margins, [side]: mm } }), { name: t(`side.${side}`), step: 0.1, max: 10 })),
        ],
      },
      {
        id: 'letterLook', ...noText,
        page: () => [{ id: 'wordArtLook', wraps: true, row: api.asc_getTextArtPreviews().map((image, i) => ({ id: `letters-${i}`, name: t('wordArt.name', { number: i + 1 }), image, run: () => change({ art: { style: i } }) })) }],
      },
      { id: 'letterFill', ...noText, value: () => fillName(letters().fill ?? {}), follows: () => letters().fill?.kind, page: () => fillParts(['none', 'colour', 'gradient'], () => letters().fill, (fill) => change({ art: { fill } }), engine) },
      linePart('letterLine', () => letters().line, (line) => change({ art: { line } })),
      {
        id: 'letterForm', ...noText,
        page: () => [{
          id: 'letterForms', wraps: true,
          row: engine.textForms().map((form, i) => ({
            id: `form-${form}`, name: i ? t('letterForm.name', { number: i }) : t('part.none'), isOn: () => letters().form === form, run: () => change({ art: { form } }),
            ...(i ? { outline: () => ({ path: engine.textFormPath(form, 30, 20) }) } : { icon: 'circle-off' }),
          })),
        }],
      },
    ],
  };

  // ---- its size, its place, several of them ----

  const sizeGroup = (parts = [], canTurn = true) => ({
    id: 'drawingSize',
    parts: [
      ...sizeParts(drawing), ...parts,
      ...(canTurn ? [{
        id: 'drawingTurn',
        row: [
          { id: 'turnLeft', icon: 'rotate-2', run: () => change({ turnBy: 270 }) }, { id: 'turnRight', icon: 'rotate-clockwise-2', run: () => change({ turnBy: 90 }) },
          { id: 'mirror', icon: 'flip-vertical', run: () => change({ mirror: true }) }, { id: 'upsideDown', icon: 'flip-horizontal', run: () => change({ upsideDown: true }) },
        ],
      }, { id: 'drawingAngle', step: 15, min: 0, max: 359, digits: 0, unit: '\u00b0', value: () => drawing()?.angle, set: (angle) => change({ angle }) }] : []),
    ],
  });
  const ownSize = { id: 'pictureOwnSize', icon: 'refresh', run: () => { const size = drawing.ownSize(); if (size) change(size); } };

  const chosen = () => chosenOf(engine);
  const several = { isOff: () => chosen().length < 2, hint: 'hint.several' }, three = { isOff: () => chosen().length < (toSlide ? 2 : 3), hint: 'hint.three' };
  let toSlide = false; // somebody wants several to go to the sides of the slide, too
  const goToSlide = () => onSlide && (toSlide || chosen().length < 2);
  const align = (id, icon, side) => ({ id, icon, ...(!onSlide && several), run: () => engine.onPage(() => engine.alignDrawings(side, goToSlide())) });
  const spread = (isAcross) => engine.onPage(() => engine.spreadDrawings(isAcross, goToSlide()));
  const merge = (id, look, how) => ({ id, ...look, returns: true, isOff: () => !engine.canMerge(how), hint: 'hint.mergeApart', run: () => engine.mergeShapes(how) });
  const together = {
    id: 'drawingsTogether',
    parts: [
      drawingsList(engine, { value: () => String(chosen().length) }),
      { id: 'group', icon: 'layers-linked', isOff: () => !engine.canGroup(), hint: 'hint.several', run: () => engine.onPage(() => engine.group(true)) },
      { id: 'ungroup', icon: 'layers-off', isOff: () => !engine.canUngroup(), hint: 'hint.noGroup', run: () => engine.onPage(() => engine.group(false)) },
      {
        id: 'mergeShapes', isOff: () => !engine.canMerge(), hint: 'hint.merge',
        page: () => [
          merge('mergeUnite', { icon: 'layers-union' }, 'unite'), merge('mergeExclude', { icon: 'layers-difference' }, 'exclude'), merge('mergeDivide', { icon: 'layers-intersect-2' }, 'divide'),
          merge('mergeIntersect', { icon: 'layers-intersect' }, 'intersect'), merge('mergeSubtract', { icon: 'layers-subtract' }, 'subtract'), { note: t('hint.mergeFirst') },
        ],
      },
      { id: 'alignDrawings', row: [align('alignLeft', 'layout-align-left', 'left'), align('alignCentre', 'layout-align-center', 'centre'), align('alignRight', 'layout-align-right', 'right'), align('alignTop', 'layout-align-top', 'top'), align('alignMiddle', 'layout-align-middle', 'middle'), align('alignBottom', 'layout-align-bottom', 'bottom')] },
      { id: 'evenAcross', icon: 'layout-distribute-vertical', ...three, run: () => spread(true) },
      { id: 'evenDown', icon: 'layout-distribute-horizontal', ...three, run: () => spread(false) },
      ...(onSlide ? [{ id: 'alignToSlide', isOn: goToSlide, ...several, run: () => { toSlide = !toSlide; } }] : []),
    ],
  };

  const isShown = (kind) => (now) => now.drawing === kind;
  const waits = ({ isWriting }) => isWriting; // there all text is in shapes: who writes wants its size and its colour first
  return [
    { id: 'smartArt', isShown: (now) => now.inSmartArt, waits, groups: [...smartArtGroups(engine, save), sizeGroup(), place, together] },
    ...(media ? [{ id: 'media', isShown: isShown('media'), waits, groups: [media, picture, sizeGroup([ownSize]), place, together] }] : []),
    { id: 'picture', isShown: isShown('picture'), waits, groups: [picture, sizeGroup([ownSize]), place, together] },
    { id: 'shape', isShown: isShown('shape'), waits, groups: [shape, inShape, sizeGroup(), place, together] },
    { id: 'chart', isShown: isShown('chart'), waits, groups: [...chartGroups(engine, save, numbers), sizeGroup([], false), place, together] },
    ...(table ? [{ id: 'table', isShown: (now) => now.inTable, waits, groups: [...table, together] }, { id: 'tables', isShown: (now) => now.hasTables, groups: [together] }] : []),
    ...(slicer ? [{ id: 'slicer', isShown: isShown('slicer'), groups: [...slicer, place, together] }] : []),
  ];
}
