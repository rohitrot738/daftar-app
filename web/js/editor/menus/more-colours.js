// More colours than a row of buttons has room for: shades of the usual ones, and any other by its code.
import { t } from '../../strings.js';

const HUES = { red: 0, orange: 28, yellow: 50, green: 125, teal: 175, lightBlue: 200, blue: 220, purple: 275, pink: 325 }; // in degrees
const LIGHT = [90, 78, 64, 48, 34, 20]; // in percent

/** Hue in degrees, the others in percent. @returns {string} like 'FF0000' */
function hexOf(hue, saturation, light) {
  const most = saturation / 100 * Math.min(light, 100 - light) / 100;
  return [0, 8, 4].map((n) => {
    const k = (n + hue / 30) % 12;
    return Math.round(255 * (light / 100 - most * Math.max(-1, Math.min(k - 3, 9 - k, 1)))).toString(16).padStart(2, '0');
  }).join('').toUpperCase();
}
const SHADES = [...Object.entries(HUES).map(([name, hue]) => [name, LIGHT.map((light) => hexOf(hue, 75, light))]), ['grey', LIGHT.map((light) => hexOf(0, 0, light))]];

/**
 * A page of colours.
 * @param {string} id  `${id}More` is the name of its line
 * @param {(now: object) => string|null} colourOf  the colour now, like 'FF0000'
 * @param {(hex: string) => void} pick
 */
export const moreColours = (id, colourOf, pick) => ({
  id: `${id}More`,
  value: (now) => (colourOf(now) ? `#${colourOf(now)}` : ''),
  page: () => [
    {
      id: `${id}Code`, field: 'text', max: 7, note: t('colour.code'), value: (now) => (colourOf(now) ? `#${colourOf(now)}` : ''),
      set(text) {
        const [, hex] = text.trim().match(/^#?([0-9a-f]{6})$/i) ?? [];
        if (hex) pick(hex.toUpperCase());
      },
    },
    ...SHADES.map(([name, shades]) => ({
      row: shades.map((hex, i) => ({
        id: `${id}More-${hex}`, name: t('colour.shade', { colour: t(`colour.${name}`), number: i + 1 }), swatch: `#${hex}`, isOn: (now) => colourOf(now) === hex, run: () => pick(hex),
      })),
    })),
  ],
});
