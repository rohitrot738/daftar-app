// All transitions of PowerPoint, as they stand in a file. The engine shows the first ones. Of the others it shows a "fade", but
// the file has the right one, and PowerPoint shows it.

const MOVES = { fromRight: 'l', fromBottom: 'u', fromLeft: 'r', fromTop: 'd' }, CORNERS = { fromBottomRight: 'lu', fromBottomLeft: 'ru', fromTopRight: 'ld', fromTopLeft: 'rd' };
const each = (ways, type, params = {}) => Object.fromEntries(Object.entries(ways).map(([way, dir]) => [way, [type, { dir, ...params }]]));
const sides = (type, params) => each(MOVES, type, params);
const twoSides = (type, params) => each({ fromRight: 'l', fromLeft: 'r' }, type, params);
const toSides = (type) => each({ toRight: 'r', toLeft: 'l' }, type);
const lines = (type) => each({ vertical: 'vert', horizontal: 'horz' }, type);
const inOut = (type, params) => each({ in: 'in', out: 'out' }, type, params);
const only = (type, params = {}) => ({ only: [type, params] });
const preset = (prst) => only('p15:prstTrans', { prst });
const presets = (prst, first = 'toLeft', other = 'toRight') => ({ [first]: ['p15:prstTrans', { prst }], [other]: ['p15:prstTrans', { prst, invX: '1' }] });

/** id → {ways: {way: [type, params]}, lasts: ms} */
const known = (lasts, ways) => ({ ways, lasts, isShown: true }), other = (lasts, ways) => ({ ways, lasts, isShown: false });
export const TRANSITIONS = {
  morph: known(2000, { objects: ['p159:morph', { option: 'byObject' }], words: ['p159:morph', { option: 'byWord' }], letters: ['p159:morph', { option: 'byChar' }] }),
  fade: known(700, { smoothly: ['p:fade', { thruBlk: '0' }], black: ['p:fade', { thruBlk: '1' }] }),
  push: known(1000, sides('p:push')),
  wipe: known(1000, { ...sides('p:wipe'), ...each(CORNERS, 'p:strips') }),
  split: known(1500, {
    verticalOut: ['p:split', { orient: 'vert', dir: 'out' }], verticalIn: ['p:split', { orient: 'vert', dir: 'in' }], horizontalOut: ['p:split', { orient: 'horz', dir: 'out' }], horizontalIn: ['p:split', { orient: 'horz', dir: 'in' }],
  }),
  uncover: known(1000, { ...sides('p:pull'), ...each(CORNERS, 'p:pull') }),
  cover: known(1000, { ...sides('p:cover'), ...each(CORNERS, 'p:cover') }),
  clock: known(1000, { clockwise: ['p:wheel', { spokes: '1' }], backwards: ['p14:wheelReverse', { spokes: '1' }], wedge: ['p:wedge', {}] }),
  zoom: known(500, { ...inOut('p14:warp'), turning: ['p:newsflash', {}] }),
  random: known(1000, only('p:random')),

  cut: other(10, { smoothly: ['p:cut', { thruBlk: '0' }], black: ['p:cut', { thruBlk: '1' }] }),
  reveal: other(3400, {
    ...twoSides('p14:reveal', { thruBlk: '0' }), blackFromRight: ['p14:reveal', { dir: 'l', thruBlk: '1' }], blackFromLeft: ['p14:reveal', { dir: 'r', thruBlk: '1' }],
  }),
  randomBars: other(500, lines('p:randomBar')),
  shape: other(500, { circle: ['p:circle', {}], diamond: ['p:diamond', {}], plus: ['p:plus', {}], ...inOut('p:zoom') }),
  flash: other(500, only('p14:flash')),
  fallOver: other(1000, presets('fallOver')),
  drape: other(3000, presets('drape')),
  curtains: other(6000, preset('curtains')),
  wind: other(2000, presets('wind', 'toRight', 'toLeft')),
  prestige: other(2000, preset('prestige')),
  fracture: other(2000, preset('fracture')),
  crush: other(2000, preset('crush')),
  peelOff: other(1250, presets('peelOff')),
  pageCurl: other(1250, {
    doubleLeft: ['p15:prstTrans', { prst: 'pageCurlDouble' }], doubleRight: ['p15:prstTrans', { prst: 'pageCurlDouble', invX: '1' }],
    singleLeft: ['p15:prstTrans', { prst: 'pageCurlSingle' }], singleRight: ['p15:prstTrans', { prst: 'pageCurlSingle', invX: '1' }],
  }),
  airplane: other(1250, presets('airplane', 'toRight', 'toLeft')),
  origami: other(3250, presets('origami')),
  dissolve: other(1200, only('p:dissolve')),
  checker: other(2500, { fromLeft: ['p:checker', { dir: 'horz' }], fromTop: ['p:checker', { dir: 'vert' }] }),
  blinds: other(1600, lines('p:blinds')),
  ripple: other(1400, { center: ['p14:ripple', { dir: 'center' }], ...each(CORNERS, 'p14:ripple') }),
  honeycomb: other(4400, only('p14:honeycomb')),
  glitter: other(3900, {
    ...sides('p14:glitter', { pattern: 'diamond' }), ...Object.fromEntries(Object.entries(MOVES).map(([way, dir]) => [`hexagons${way[0].toUpperCase()}${way.slice(1)}`, ['p14:glitter', { dir, pattern: 'hexagon' }]])),
  }),
  vortex: other(4000, sides('p14:vortex')),
  shred: other(1300, {
    stripsIn: ['p14:shred', { pattern: 'strip', dir: 'in' }], stripsOut: ['p14:shred', { pattern: 'strip', dir: 'out' }], piecesIn: ['p14:shred', { pattern: 'rectangle', dir: 'in' }], piecesOut: ['p14:shred', { pattern: 'rectangle', dir: 'out' }],
  }),
  switch: other(1200, toSides('p14:switch')),
  flip: other(1200, toSides('p14:flip')),
  gallery: other(1600, twoSides('p14:gallery')),
  cube: other(1200, sides('p14:prism')),
  doors: other(1400, lines('p14:doors')),
  box: other(1600, sides('p14:prism', { isInverted: '1' })),
  comb: other(1000, lines('p:comb')),
  pan: other(1000, sides('p14:pan')),
  ferris: other(1500, twoSides('p14:ferris')),
  conveyor: other(1600, twoSides('p14:conveyor')),
  rotate: other(2000, sides('p14:prism', { isContent: '1' })),
  window: other(1300, lines('p14:window')),
  orbit: other(1600, sides('p14:prism', { isContent: '1', isInverted: '1' })),
  flyThrough: other(800, { ...inOut('p14:flythrough'), inBounce: ['p14:flythrough', { dir: 'in', hasBounce: '1' }], outBounce: ['p14:flythrough', { dir: 'out', hasBounce: '1' }] }),
};

/** What a file means when it says nothing. */
const USUAL = {
  'p:strips': { dir: 'lu' }, 'p:split': { orient: 'horz', dir: 'out' }, 'p:blinds': { dir: 'horz' }, 'p:checker': { dir: 'horz' }, 'p:comb': { dir: 'horz' }, 'p:randomBar': { dir: 'horz' }, 'p:zoom': { dir: 'out' },
  'p:wheel': { spokes: '4' }, 'p14:wheelReverse': { spokes: '4' }, 'p14:ripple': { dir: 'center' }, 'p14:glitter': { dir: 'l', pattern: 'diamond' }, 'p14:shred': { dir: 'in', pattern: 'strip' }, 'p14:warp': { dir: 'out' },
  'p14:flythrough': { dir: 'in' }, 'p14:doors': { dir: 'horz' }, 'p14:window': { dir: 'horz' }, 'p159:morph': { option: 'byObject' },
};
const NO = { false: '0', true: '1' };
function isSame([type, params], now) {
  if (type !== now.type) return false;
  const usual = USUAL[type] ?? { dir: 'l' }, of = (all, key) => { const value = all[key] ?? usual[key] ?? '0'; return NO[value] ?? value; };
  return [...new Set([...Object.keys(params), ...Object.keys(now.params)])].every((key) => of(params, key) === of(now.params, key));
}

/** @param {{type: string|null, params: Record<string, string>}} now  @returns {{id: string|null, way: string|null}} id: 'none', or null for one that this app does not know */
export function findTransition(now) {
  if (!now.type) return { id: 'none', way: null };
  const all = Object.entries(TRANSITIONS);
  for (const [id, { ways }] of all) for (const [way, one] of Object.entries(ways)) if (isSame(one, now)) return { id, way };
  const like = all.find(([, { ways }]) => Object.values(ways).some(([type, { prst }]) => type === now.type && (prst === undefined || prst === now.params.prst)));
  return { id: like?.[0] ?? null, way: null };
}
