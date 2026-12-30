// Is what engine.selection() tells of still the same as before?
const NEAR = 24, STILL = 2; // px

export const isNear = (a, b, x, y = x) => a?.kind === b?.kind && (a?.box === b?.box || a.box.every((side, i) => Math.abs(side - b.box[i]) <= (i % 2 ? y : x)));
/** The same is chosen. For a finger the caret is still at its place when it is one or two letters away. */
export const isSame = (a, b) => isNear(a, b, a?.kind === 'caret' ? NEAR : STILL, STILL);
export const hasSize = ([left, top, right, bottom], other) => Math.abs(right - left - other[2] + other[0]) <= STILL && Math.abs(bottom - top - other[3] + other[1]) <= STILL;
