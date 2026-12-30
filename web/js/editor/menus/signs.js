// The group "signs" of the menu "insert": equations, and the signs that a keyboard does not have.
import { t } from '../../strings.js';

/** The engine's numbers for the parts of an equation. They come with empty boxes to write in. */
const STRUCTURES = {
  fractions: { 0x01000000: 'a/b', 0x01000001: 'a\u2044b', 0x01010001: 'dy/dx' },
  powers: { 0x02000000: 'x\u207f', 0x02000001: 'x\u2099', 0x02000002: 'x\u207f\u2099' },
  roots: { 0x03000000: '\u221ax', 0x03000003: '\u221bx', 0x03000001: '\u207f\u221ax' },
  sums: { 0x05000001: '\u2211', 0x05010001: '\u220f', 0x04000001: '\u222b' },
  brackets: { 0x06000000: '( )', 0x06000001: '[ ]', 0x06000002: '{ }', 0x06000006: '| |' },
  functions: { 0x07000000: 'sin', 0x07000001: 'cos', 0x07000002: 'tan', 0x09000001: 'log', 0x09000000: 'log\u2099', 0x09000002: 'lim' },
  accents: { 0x08000009: 'x\u0305', 0x08000010: 'x\u20d7', 0x08000003: 'x\u0302', 0x08000000: 'x\u0307' },
  matrices: { 0x0b000000: '1\u00d72', 0x0b000001: '2\u00d71', 0x0b000004: '2\u00d72', 0x0b000007: '3\u00d73' },
};

/** Whole equations: how they are written, in LaTeX. */
const EQUATIONS = {
  quadratic: ['x = (\u2212b \u00b1 \u221a(b\u00b2\u22124ac)) / 2a', 'x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}'],
  pythagoras: ['a\u00b2 + b\u00b2 = c\u00b2', 'a^2+b^2=c^2'],
  circle: ['A = \u03c0r\u00b2', 'A=\\pi r^2'],
  square: ['(a + b)\u00b2 = a\u00b2 + 2ab + b\u00b2', '(a+b)^2=a^2+2ab+b^2'],
  interest: ['A = P(1 + r/n)\u207f\u1d57', 'A=P(1+\\frac{r}{n})^{nt}'],
  sum: ['1 + 2 + \u2026 + n = n(n+1)/2', '\\sum_{i=1}^{n}i=\\frac{n(n+1)}{2}'],
};

const SIGNS = {
  money: '\u20b9$\u20ac\u00a3\u00a5\u00a2\u09f3',
  sums: '+\u2212\u00d7\u00f7=\u2260\u00b1<>\u2264\u2265\u2248\u2261\u221a\u221e\u2211\u220f\u222b%\u2030\u00b0\u2032\u2033\u2220\u22a5\u2225\u2208\u222a\u2229\u2234\u2235',
  fractions: '\u00bd\u2153\u2154\u00bc\u00be\u215b\u00b9\u00b2\u00b3\u207f',
  arrows: '\u2190\u2191\u2192\u2193\u2194\u2195\u21d0\u21d2\u21d4\u21b5',
  marks: '\u2713\u2717\u2605\u2606\u2022\u25cf\u25cb\u25a0\u25a1\u25b2\u25b3\u25bc\u25c6\u25c7\u2660\u2663\u2665\u2666\u2640\u2642\u260e',
  letters: '\u03b1\u03b2\u03b3\u03b4\u03b5\u03b8\u03bb\u03bc\u03c0\u03c1\u03c3\u03c4\u03c6\u03c8\u03c9\u0394\u03a3\u03a6\u03a8\u03a9',
  writing: '\u201c\u201d\u2018\u2019\u00ab\u00bb\u2013\u2014\u2026\u00a7\u00b6\u00a9\u00ae\u2122\u2020\u2021\u2116\u00aa\u00ba',
  hindi: '\u0950\u0964\u0965\u093d\u0970\u0966\u0967\u0968\u0969\u096a\u096b\u096c\u096d\u096e\u096f\u0945\u0949\u090d\u0911',
};
/** Signs that are not seen: they keep words together or apart. */
const HIDDEN = { space: 0x00a0, hyphen: 0x2011, wide: 0x2003, joiner: 0x200d, nonJoiner: 0x200c };

export function signsGroup(engine) {
  const { api } = engine;
  let written = '';
  const sign = (code) => (now) => api.asc_insertSymbol(now.font ?? 'Cambria', code);
  return {
    id: 'signs',
    parts: [
      {
        id: 'equation', needsAll: 'drawings',
        opens() { written = ''; },
        page: () => [
          { id: 'equationText', field: 'text', value: () => written, set: (text) => { written = text.trim(); }, note: t('equation.note') },
          { id: 'equationMake', icon: 'math', closes: true, isOff: () => !written, hint: 'hint.equation', run: () => engine.addEquation(written) },
          ...Object.entries(STRUCTURES).map(([group, parts]) => ({
            id: `structures.${group}`, wraps: true,
            row: Object.entries(parts).map(([type, text]) => ({ id: `structure-${Number(type).toString(16)}`, name: `${t(`tool.structures.${group}`)} ${text}`, text, closes: true, writes: true, run: () => api.asc_AddMath(Number(type)) })),
          })),
          ...Object.entries(EQUATIONS).map(([id, [name, equation]]) => ({ id: `equation-${id}`, name, icon: 'math', closes: true, run: () => engine.addEquation(equation) })),
        ],
      },
      {
        id: 'sign', needsAll: 'text',
        page: () => [
          ...Object.entries(SIGNS).map(([group, signs]) => ({
            id: `signs.${group}`, wraps: true,
            row: [...signs].map((text) => ({ id: `sign-${text.codePointAt(0).toString(16)}`, name: text, text, run: sign(text.codePointAt(0)) })),
          })),
          ...Object.entries(HIDDEN).map(([id, code]) => ({ id: `hidden.${id}`, icon: 'space', run: sign(code) })),
        ],
      },
    ],
  };
}
