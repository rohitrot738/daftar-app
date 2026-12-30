// Fills and lines, in plain values and in the engine's own: those of a shape, of letters, and of the parts of a chart.
import { fromColour, toColour } from './tools-text.js';

const OPAQUE = 255; // the engine's number for what is not transparent
export const toFaint = (opacity) => (opacity === null || opacity === undefined ? 0 : Math.round(100 - opacity / OPAQUE * 100));
export const fromFaint = (percent) => Math.round((100 - percent) / 100 * OPAQUE);

/** @returns {{readFill: Function, readLine: Function, toFill: Function, toLine: Function}}  read…: from the engine. to…: for it, a part of the values is enough */
export function createLooks(engine) {
  const { Asc } = engine;
  const { FILL_TYPE_SOLID: SOLID, FILL_TYPE_GRAD: GRADIENT, FILL_TYPE_PATT: PATTERN, FILL_TYPE_BLIP: PICTURE, FILL_TYPE_NOFILL: NO_FILL } = Asc.c_oAscFill;
  const { STROKE_NONE, STROKE_COLOR } = Asc.c_oAscStrokeType;
  const { GRAD_LINEAR, GRAD_PATH } = Asc.c_oAscFillGradType;

  function readFill(fill) {
    const type = fill?.get_type(), look = fill?.get_fill(), faint = toFaint(fill?.get_transparent());
    if (type === SOLID) return { kind: 'colour', colour: fromColour(look.get_color()), faint };
    if (type === GRADIENT) return { kind: 'gradient', colours: look.get_colors().map(fromColour), places: look.get_positions(), angle: look.get_grad_type() === GRAD_LINEAR ? look.get_linear_angle() / 60000 : null, faint };
    if (type === PATTERN) return { kind: 'pattern', pattern: look.get_pattern_type(), colour: fromColour(look.get_color_fg()), back: fromColour(look.get_color_bg()), faint };
    if (type === PICTURE) return { kind: 'picture', isTiled: look.asc_getType?.() === Asc.c_oAscFillBlipType.TILE, faint };
    return { kind: type === NO_FILL ? 'none' : null, faint: 0 };
  }

  const readLine = (line) => (!line || line.get_type() === STROKE_NONE ? null : {
    kind: line.asc_getPrstDash() ?? Asc.c_oDashType.solid, size: line.get_width() / 25.4 * 72, colour: fromColour(line.get_color()), faint: toFaint(line.asc_getTransparent()), join: line.get_linejoin(),
    start: line.get_linebeginstyle() ?? 0, startSize: line.get_linebeginsize(), end: line.get_lineendstyle() ?? 0, endSize: line.get_lineendsize(),
  });

  function toFill(fill) {
    const result = new Asc.asc_CShapeFill();
    const put = (type, look) => { result.put_type(type); if (look) result.put_fill(look); };
    if (fill.kind === 'none') put(NO_FILL);
    if (fill.colour && (fill.kind === 'colour' || !fill.kind)) {
      const look = new Asc.asc_CFillSolid();
      look.put_color(toColour(engine, fill.colour));
      put(SOLID, look);
    }
    if (fill.kind === 'gradient') {
      const look = new Asc.asc_CFillGrad();
      look.put_grad_type(fill.angle === null ? GRAD_PATH : GRAD_LINEAR);
      if (fill.angle === null) look.put_path_type(0);
      else {
        look.put_linear_angle(fill.angle * 60000);
        look.put_linear_scale(true);
      }
      look.put_colors(fill.colours.map((colour) => toColour(engine, colour)));
      look.put_positions(fill.places);
      put(GRADIENT, look);
    }
    if (fill.kind === 'pattern') {
      const look = new Asc.asc_CFillHatch();
      look.put_pattern_type(fill.pattern);
      look.put_color_fg(toColour(engine, fill.colour));
      look.put_color_bg(toColour(engine, fill.back));
      put(PATTERN, look);
    }
    if (fill.kind === 'picture') {
      const look = new Asc.asc_CFillBlip();
      look.asc_putType(fill.isTiled ? Asc.c_oAscFillBlipType.TILE : Asc.c_oAscFillBlipType.STRETCH);
      if (fill.address) look.asc_putUrl(fill.address);
      put(PICTURE, look);
    }
    if (fill.faint !== undefined && fill.kind !== 'none') result.put_transparent(fromFaint(fill.faint));
    return result;
  }

  function toLine(line) {
    const result = new Asc.asc_CStroke();
    result.put_type(line ? STROKE_COLOR : STROKE_NONE);
    if (!line) return result;
    if (line.size !== undefined) result.put_width(line.size / 72 * 25.4);
    if (line.colour) result.put_color(toColour(engine, line.colour));
    if (line.kind !== undefined) result.asc_putPrstDash(line.kind);
    if (line.faint !== undefined) result.asc_putTransparent(fromFaint(line.faint));
    if (line.join !== undefined) result.put_linejoin(line.join);
    if (line.start !== undefined) result.put_linebeginstyle(line.start);
    if (line.end !== undefined) result.put_lineendstyle(line.end);
    if (line.startSize !== undefined) result.put_linebeginsize(line.startSize);
    if (line.endSize !== undefined) result.put_lineendsize(line.endSize);
    return result;
  }

  return { readFill, readLine, toFill, toLine };
}
