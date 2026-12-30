// What a shape, or the letters in it, are filled with: nothing, a colour, two colours that run into each other, a pattern or a picture.
import { t } from '../../strings.js';
import { colours } from '../tools-text.js';
import { moreColours } from './more-colours.js';

export const BLUE = '4472C4', WHITE = 'FFFFFF';
// Where the colours of a gradient run to: degrees, clockwise from the right. null: from the middle to the edges.
const WAYS = {
  0: { icon: 'arrow-right' }, 45: { icon: 'arrow-down-right' }, 90: { icon: 'arrow-down' }, 135: { icon: 'arrow-down-left' },
  180: { icon: 'arrow-left' }, 225: { icon: 'arrow-up-left' }, 270: { icon: 'arrow-up' }, 315: { icon: 'arrow-up-right' },
};

/**
 * @param {string[]} kinds  what there is to choose from
 * @param {() => {kind: string|null, faint: number}} now  see readFill() in drawing.js
 * @param {(fill: object) => void} put
 * @param {{patterns: () => number[], patternPicture: Function}} engine
 * @param {() => Promise<string|undefined>} [address]  lets the person choose a picture
 */
export function fillParts(kinds, now, put, engine, address) {
  const first = () => now().colour ?? now().colours?.[0] ?? BLUE, last = () => now().back ?? now().colours?.at(-1) ?? WHITE;
  const choosePicture = async () => {
    const url = await address();
    if (url) put({ kind: 'picture', isTiled: now().isTiled ?? false, address: url });
  };
  const START = {
    none: () => put({ kind: 'none' }),
    colour: () => put({ kind: 'colour', colour: first() }),
    gradient: () => put({ kind: 'gradient', colours: [first(), last()], places: [0, 100000], angle: 90 }),
    pattern: () => put({ kind: 'pattern', pattern: engine.patterns()[0], colour: first(), back: last() }),
    picture: choosePicture,
  };
  const colourLine = (id, get, set) => [{ id, row: colours(id, set, get) }, moreColours(id, get, set)];

  const parts = [{
    id: 'fillKind', value: () => { const { kind } = now(); return kind ? t(`fill.${kind}`) : t('part.own'); },
    list: () => kinds.map((kind) => ({ id: `fill-${kind}`, name: t(`fill.${kind}`), isOn: () => now().kind === kind, run: START[kind] })),
  }];
  const { kind } = now();
  if (kind === 'colour') parts.push(...colourLine('fillColour', first, (colour) => put({ kind, colour })));
  if (kind === 'gradient') {
    const swap = (at) => (colour) => put({ ...now(), colours: now().colours.map((old, i, { length }) => (i === (at + length) % length ? colour : old)) });
    parts.push(
      ...colourLine('fillFirst', first, swap(0)), ...colourLine('fillLast', last, swap(-1)),
      {
        id: 'fillWay', wraps: true,
        row: [
          ...Object.entries(WAYS).map(([angle, icon]) => ({ id: `fillWay-${angle}`, ...icon, name: t('fill.way', { angle }), isOn: () => now().angle === Number(angle), run: () => put({ ...now(), angle: Number(angle) }) })),
          { id: 'fillWay-middle', icon: 'circle-dot', name: t('fill.middle'), isOn: () => now().angle === null, run: () => put({ ...now(), angle: null }) },
        ],
      },
    );
  }
  if (kind === 'pattern') {
    parts.push(
      {
        id: 'fillPattern', wraps: true,
        row: engine.patterns().map((pattern, i) => ({
          id: `fillPattern-${pattern}`, name: t('fill.pattern.name', { number: i + 1 }), image: () => engine.patternPicture(pattern, '000000', WHITE), isOn: () => now().pattern === pattern, run: () => put({ ...now(), pattern }),
        })),
      },
      ...colourLine('fillColour', first, (colour) => put({ ...now(), colour })), ...colourLine('fillBack', last, (back) => put({ ...now(), back })),
    );
  }
  if (kind === 'picture') {
    parts.push(
      { id: 'fillOther', icon: 'photo', run: choosePicture },
      { id: 'fillTiled', isOn: () => now().isTiled, run: () => put({ kind, isTiled: !now().isTiled }) },
    );
  }
  if (kind !== 'none') parts.push({ id: 'fillFaint', step: 5, min: 0, max: 100, digits: 0, unit: '%', value: () => now().faint, set: (faint) => put({ faint }) });
  return parts;
}

export const fillName = ({ kind, colour }) => (kind === 'colour' && colour ? `#${colour}` : kind ? t(`fill.${kind}`) : '');
