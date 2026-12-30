// The address that a list of people has in its columns.
import { columnCode } from './mail.js';

// What the columns of an address are called: name, house, street, village, town, district, state, country, and the postal code.
// In Hindi: naam, pata, makaan, ghar, gali, sadak, mohalla, bastee, gaanv, post, thaana, tahseel, shahar, nagar, zila, raajya, desh; pin
export const NAME = /name|\u0928\u093e\u092e/i;
const ADDRESS = /address|house|street|road|area|village|town|city|district|state|country|\u092a\u0924\u093e|\u092e\u0915\u093e\u0928|\u0918\u0930|\u0917\u0932\u0940|\u0938\u0921\u093c\u0915|\u092e\u094b\u0939\u0932\u094d\u0932\u093e|\u092c\u0938\u094d\u0924\u0940|\u0917\u093e\u0901\u0935|\u0917\u093e\u0902\u0935|\u092a\u094b\u0938\u094d\u091f|\u0925\u093e\u0928\u093e|\u0924\u0939\u0938\u0940\u0932|\u0936\u0939\u0930|\u0928\u0917\u0930|\u091c\u093c?\u093f\u0932\u093e|\u0930\u093e\u091c\u094d\u092f|\u0926\u0947\u0936/iu;
const PIN = /\bpin|zip|post\s*code|postal|\u092a\u093f\u0928/i;

/** How a field stands in the letter as long as it has nothing to show. */
export const marked = (text) => `\u00ab${text}\u00bb`;
/** @param {string} [before]  a text that comes only when the column has something */
export const fieldOf = (name, before) => ({ code: columnCode(name, before), shown: marked(name) });

/** Which columns belong to the address. They stay the same for the letter, the envelope and the labels. */
export function createAddress(mail) {
  let chosen = new Set(), known; // known: the columns of the list for which that is
  function columns() {
    const names = mail.columns();
    if (names !== known) {
      const found = names.flatMap((name, column) => ([NAME, ADDRESS, PIN].some((kind) => kind.test(name)) ? [column] : []));
      chosen = new Set(found.length ? found : names.slice(0, 1).map(() => 0));
      known = names;
    }
    return names.map((name, column) => ({ name, column, isChosen: chosen.has(column) }));
  }
  /** A column on each line, only the postal code stands behind the town. */
  const pieces = () => columns().filter(({ isChosen }) => isChosen).flatMap(({ name }, i) => {
    if (!i) return [fieldOf(name)];
    return PIN.test(name) ? [fieldOf(name, ' - ')] : ['\n', fieldOf(name)];
  });
  return {
    pieces,
    /** The address of the first person, without the lines that are empty. */
    example: () => mail.example(pieces())?.replace(/\n(?=\n|$)/g, '').trim() ?? '',
    toggles: () => columns().map(({ name, column }) => ({ id: `address-${column + 1}`, name, isOn: () => chosen.has(column), run: () => { chosen[chosen.has(column) ? 'delete' : 'add'](column); } })),
  };
}
