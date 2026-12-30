// All effects of PowerPoint with which things come, go, move, or are stressed: the numbers that stand for them in a file.
// The engine plays all of them.

const FROM = { fromBottom: 4, fromLeft: 8, fromRight: 2, fromTop: 1 }, FROM_CORNERS = { fromBottomLeft: 12, fromBottomRight: 6, fromTopLeft: 9, fromTopRight: 3 };
const TO = { toBottom: 4, toLeft: 8, toRight: 2, toTop: 1 }, TO_CORNERS = { toBottomLeft: 12, toBottomRight: 6, toTopLeft: 9, toTopRight: 3 };
const IN = { inwards: 16, outwards: 32 }, LINES = { horizontal: 10, vertical: 5 }, SPLIT = { verticalIn: 21, horizontalIn: 26, verticalOut: 37, horizontalOut: 42 };
const BOARD = { across: 10, down: 5 }, SPOKES = { spokes1: 1, spokes2: 2, spokes3: 3, spokes4: 4, spokes8: 8 };
const only = (way = 0) => ({ only: way });

/** What the engine calls each kind. play: sound and video. */
export const KINDS = { come: 1, stress: 0, go: 2, path: 4, play: 3 };

const COME = {
  appear: [1, only()], fade: [10, only()], fly: [2, { ...FROM, ...FROM_CORNERS }], floatUp: [42, only()], floatDown: [47, only()], split: [16, SPLIT], wipe: [22, FROM],
  box: [4, IN], circle: [6, IN], diamond: [8, IN], plus: [13, IN], wheel: [21, SPOKES], randomBars: [14, LINES], growTurn: [31, only()], zoom: [53, { object: 16, slide: 528 }],
  swivel: [45, only()], bounce: [26, only()], blinds: [3, LINES], checkerboard: [5, BOARD], dissolve: [9, only()], peek: [12, FROM], strips: [18, TO_CORNERS], wedge: [20, only()],
  basicZoom: [23, { in: 16, inSlightly: 272, inFromCentre: 528, out: 32, outSlightly: 288, outFromBottom: 36 }], basicSwivel: [19, LINES], stretch: [17, { across: 10, ...FROM }],
  expand: [55, only()], compress: [50, only()], revolve: [43, only()], spinner: [49, only()], rise: [37, only()], drop: [38, only()], curveUp: [52, only()], spiral: [15, only()],
  boomerang: [25, only()], credits: [28, only()], float: [30, only()], pinwheel: [35, only()], whip: [41, only()], flip: [56, only()],
};
const RENAMED = { appear: 'disappear', floatUp: 'floatDown', floatDown: 'floatUp', growTurn: 'shrinkTurn', stretch: 'collapse', expand: 'contract', compress: 'stretchy', rise: 'sink', curveUp: 'curveDown' };
const OTHER_WAYS = {
  fly: { ...TO, ...TO_CORNERS }, peek: TO, collapse: { across: 10, ...TO }, zoom: { object: 32, slide: 544 },
  basicZoom: { out: 32, outSlightly: 288, outToCentre: 544, in: 16, inSlightly: 272, inToBottom: 20 },
};
const GO = Object.fromEntries(Object.entries(COME).map(([name, [preset, ways]]) => { const id = RENAMED[name] ?? name; return [id, [preset, OTHER_WAYS[id] ?? ways]]; }));
const STRESS = {
  pulse: [26, only()], colourPulse: [27, only()], teeter: [32, only()], spin: [8, only()], growShrink: [6, only()], desaturate: [25, only()], darken: [24, only()], lighten: [30, only()],
  transparency: [9, only()], objectColour: [19, only()], complementary: [21, only()], complementary2: [22, only()], contrasting: [23, only()], lineColour: [7, only(2)], fillColour: [1, only(2)],
  textColour: [3, only(2)], brushColour: [16, only()], underline: [18, only()], boldFlash: [10, only()], boldReveal: [15, only()], growColour: [28, only()], wave: [34, only()], blink: [35, only()],
  shimmer: [36, only()],
};
const PATH_NUMBERS = {
  up: 64, down: 42, left: 35, right: 63, diagonalDown: 49, diagonalUp: 56, arcUp: 44, arcDown: 37, arcLeft: 51, arcRight: 58, turnDown: 50, turnDownRight: 36, turnUp: 43, turnUpRight: 57,
  circle: 1, square: 7, diamond: 3, triangle: 13, rightTriangle: 2, pentagon: 15, hexagon: 4, octagon: 10, trapezoid: 8, parallelogram: 14, plus: 32, heart: 9, moon: 6, teardrop: 18, football: 12,
  star4: 16, star5: 5, star6: 11, star8: 17, pointyStar: 19, curvyStar: 23, curvedSquare: 20, curvedX: 21, invertedSquare: 34, invertedTriangle: 33, bean: 31, peanut: 27, neutron: 29, swoosh: 30,
  eightDown: 22, eightAcross: 26, eightFour: 28, loops: 24, sCurve1: 59, sCurve2: 39, curvyLeft: 48, curvyRight: 61, bounceLeft: 41, bounceRight: 54, stairs: 62, zigzag: 38, funnel: 52, spring: 53,
  heartbeat: 45, sine: 40, wave: 47, decayingWave: 60, spiralLeft: 55, spiralRight: 46,
};
const PATHS = Object.fromEntries(Object.entries(PATH_NUMBERS).map(([id, preset]) => [id, [preset, only()]]));

/** kind → id → [its number, {way: its number}] */
export const EFFECTS = { come: COME, stress: STRESS, go: GO, path: PATHS };

/** @param {{kind: number, preset: number, way: number}} effect @returns {{kind: string, id: string, way: string|undefined}} id: 'own' for a path of one's own, 'other' for what nobody knows */
export function findEffect({ kind, preset, way }) {
  const name = Object.keys(KINDS).find((id) => KINDS[id] === kind) ?? 'come', known = EFFECTS[name] ?? {};
  const id = Object.keys(known).find((id) => known[id][0] === preset) ?? (name === 'path' ? 'own' : name === 'play' ? 'play' : 'other');
  const ways = known[id]?.[1] ?? {};
  return { kind: name, id, way: Object.keys(ways).find((one) => ways[one] === way) };
}
