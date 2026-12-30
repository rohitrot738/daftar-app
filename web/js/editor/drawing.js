// What is chosen beside text: a picture, a shape or a chart. All about it in plain values, and changes to it. Lengths
// are in mm, angles in degrees, colours like 'FF0000', and what lets something shine through is in percent: 0 for nothing.
import { createLooks, fromFaint, toFaint } from './looks.js';
import { fromColour, toColour } from './tools-text.js';

const DEGREE = Math.PI / 180;
const SIDES = ['Left', 'Top', 'Right', 'Bottom'];

const paddings = (value) => value && Object.fromEntries(SIDES.map((side) => [side.toLowerCase(), value[`asc_get${side}`]()]));
const place = (value) => value && { from: value.get_RelativeFrom(), align: value.get_UseAlign() ? value.get_Align() : null, value: value.get_UseAlign() ? null : value.get_Value() };

/**
 * Keeps `drawing` up to date in `state`: 'picture', 'shape', 'chart', 'slicer', 'smartArt', 'media' or null. inSmartArt: is it one, or something in one?
 * @returns {(() => object|null) & {change(values: object): void, forget(): void}}
 *   what is chosen, all about it as read() gives it. change() takes the same names, all of them are one step to undo
 */
export function followDrawing(engine, state) {
  const { api, on, Asc } = engine;
  const { Image } = Asc.c_oAscTypeSelectElement;
  const { readFill, readLine, toFill, toLine } = createLooks(engine);
  let known;
  const forget = () => { known = undefined; };

  const sort = (elements) => {
    const values = elements.filter((element) => element.get_ObjectType() === Image).map((element) => element.get_ObjectValue());
    const shape = values.find((value) => value.get_ShapeProperties()), chart = values.find((value) => value.get_ChartProperties()), slicer = values.find((value) => value.asc_getSlicerProperties());
    const picture = values.find((value) => ![shape, chart, slicer].includes(value));
    const kind = slicer && values.length === 1 ? 'slicer' : chart ? 'chart' : picture && shape?.get_ShapeProperties().get_FromImage?.() !== false && (!shape || shape.get_ShapeProperties().asc_getFromImage()) ? 'picture' : shape ? 'shape' : null;
    return { kind, shape, chart, picture, slicer };
  };
  let isBeingCropped = false;
  on('asc_ChangeCropState', (is) => { isBeingCropped = is; });
  engine.onChosen((elements) => {
    forget();
    const within = engine.inSmartArt();
    state.set({ drawing: within === 'whole' ? 'smartArt' : engine.chosenMedia() ? 'media' : sort(elements).kind, inSmartArt: within !== null });
  });

  // ---- reading ----

  const readShadow = (shadow) => (shadow ? {
    preset: shadow.getPreset(), colour: fromColour(shadow.getColor()), faint: Math.round(shadow.getTransparency()), size: shadow.getSize(), distance: shadow.getDistance(), angle: shadow.getAngle(),
  } : null);

  function read() {
    const { kind, shape, chart, picture, slicer } = sort(engine.chosenObjects());
    if (!kind) return null;
    const props = chart ?? picture ?? shape ?? slicer, look = shape?.get_ShapeProperties() ?? null, art = look?.asc_getTextArtProperties();
    return {
      kind, chart: chart?.get_ChartProperties() ?? null,
      width: props.get_Width(), height: props.get_Height(), keepsRatio: Boolean(props.asc_getLockAspect()), angle: Math.round((props.get_Rot() ?? 0) / DEGREE * 10) / 10,
      goesWith: props.asc_getAnchor(), isLocked: props.asc_getProtectionLocked(), isTextLocked: props.asc_getProtectionLockText(), prints: props.asc_getProtectionPrint(), // in a sheet
      wrap: props.get_WrappingStyle(), canFloat: props.get_CanBeFlow(), gaps: paddings(props.get_Paddings()), overlaps: props.get_AllowOverlap(), placeX: place(props.get_PositionH()), placeY: place(props.get_PositionV()),
      title: props.get_Title() ?? '', words: props.get_Description() ?? '', isInGroup: Boolean(props.get_FromGroup()),
      isBeingCropped, isCropped: Boolean(picture?.get_IsCrop()), faint: toFaint(picture?.get_Transparent()),
      fill: look && readFill(look.asc_getFill()), line: look && readLine(look.asc_getStroke()), hasArrows: Boolean(look?.asc_getStroke()?.asc_getCanChangeArrows()), canFill: Boolean(look?.asc_getCanFill()),
      shadow: look && readShadow(look.asc_getShadow()), preset: look?.asc_getType() ?? null,
      hasText: Boolean(look && !look.asc_getFromImage() && look.asc_getPaddings()), anchor: look?.asc_getVerticalTextAlign() ?? shape?.asc_getVerticalTextAlign(), direction: look?.asc_getVert() ?? shape?.asc_getVert(), fit: look?.asc_getTextFitType(),
      margins: paddings(look?.asc_getPaddings()),
      art: art ? { fill: readFill(art.asc_getFill()), line: readLine(art.asc_getLine()), form: art.asc_getForm() } : null,
    };
  }

  // ---- changing ----

  function toShadow(shadow) {
    if (!shadow) return null;
    const result = new Asc.asc_CShadowProperty();
    result.putPreset(shadow.preset ?? 'tl');
    if (shadow.colour) result.putColor(toColour(engine, shadow.colour));
    if (shadow.faint !== undefined) result.putTransparency(shadow.faint);
    if (shadow.size !== undefined) result.putSize(shadow.size);
    if (shadow.distance !== undefined) result.putDistance(shadow.distance);
    if (shadow.angle !== undefined) result.putAngle(shadow.angle);
    return result;
  }

  const toPaddings = (gaps) => {
    const result = new Asc.asc_CPaddings();
    for (const side of SIDES) result[`asc_put${side}`](gaps[side.toLowerCase()]);
    return result;
  };
  const toPlace = (Place, { from, align, value }) => {
    const result = new Place();
    result.put_RelativeFrom(from);
    result.put_UseAlign(align !== null);
    if (align !== null) result.put_Align(align);
    else result.put_Value(value ?? 0);
    return result;
  };

  const ON_IT = {
    width: (props, mm) => props.put_Width(mm), height: (props, mm) => props.put_Height(mm), keepsRatio: (props, isOn) => props.asc_putLockAspect(isOn),
    angle: (props, degrees) => props.put_Rot((degrees % 360 + 360) % 360 * DEGREE), turnBy: (props, degrees) => props.put_RotAdd(degrees * DEGREE),
    mirror: (props) => props.put_FlipHInvert(true), upsideDown: (props) => props.put_FlipVInvert(true),
    wrap: (props, wrap) => props.put_WrappingStyle(wrap), gaps: (props, gaps) => props.put_Paddings(toPaddings(gaps)), overlaps: (props, isOn) => props.put_AllowOverlap(isOn),
    placeX: (props, now) => props.put_PositionH(toPlace(Asc.CImagePositionH, now)), placeY: (props, now) => props.put_PositionV(toPlace(Asc.CImagePositionV, now)),
    title: (props, text) => props.put_Title(text), words: (props, text) => props.put_Description(text), order: (props, step) => props.put_ChangeLevel(step),
    address: (props, url) => props.put_ImageUrl(url), faint: (props, percent) => props.put_Transparent(fromFaint(percent)), uncropped: (props) => props.put_ResetCrop(true),
    chart: (props, chart) => props.put_ChartProperties(chart),
    goesWith: (props, how) => props.asc_putAnchor(how), isLocked: (props, isOn) => props.asc_putProtectionLocked(isOn), isTextLocked: (props, isOn) => props.asc_putProtectionLockText(isOn),
    prints: (props, isOn) => props.asc_putProtectionPrint(isOn),
  };
  const ON_SHAPE = {
    fill: (look, fill) => look.asc_putFill(toFill(fill)), line: (look, line) => look.asc_putStroke(toLine(line)), shadow: (look, shadow) => look.asc_putShadow(toShadow(shadow)), preset: (look, preset) => look.asc_putType(preset),
    anchor: (look, anchor) => look.asc_putVerticalTextAlign(anchor), direction: (look, direction) => look.asc_putVert(direction), fit: (look, fit) => look.asc_putTextFitType(fit),
    margins: (look, margins) => look.asc_putPaddings(toPaddings(margins)),
    art(look, { style, fill, line, form }) {
      const art = new Asc.asc_TextArtProperties();
      if (style !== undefined) art.asc_putStyle(style);
      if (fill) art.asc_putFill(toFill(fill));
      if (line !== undefined) art.asc_putLine(toLine(line));
      if (form) art.asc_putForm(form);
      look.asc_putTextArtProperties(art);
    },
  };

  function change(values) {
    const props = new Asc.asc_CImgProperty();
    for (const [name, value] of Object.entries(values)) {
      if (ON_IT[name]) ON_IT[name](props, value);
      else {
        const look = props.get_ShapeProperties() ?? new Asc.asc_CShapeProperty();
        ON_SHAPE[name](look, value);
        props.put_ShapeProperties(look);
      }
    }
    engine.changeDrawings(props);
    forget();
  }

  /** How large the picture is by itself, in mm. */
  function ownSize() {
    const size = sort(engine.chosenObjects()).picture.get_OriginSize(api);
    return size.get_IsCorrect() ? { width: size.get_ImageWidth(), height: size.get_ImageHeight() } : null;
  }

  return Object.assign(() => (known === undefined ? known = read() : known), { change, forget, ownSize });
}
