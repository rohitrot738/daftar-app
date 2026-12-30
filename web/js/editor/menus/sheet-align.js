// The group "alignment" of the menu "home" of a sheet: where the text of a cell stands.
import { t } from '../../strings.js';

// The engine's numbers.
const SPREAD = 4, ACROSS = 5; // to left and right
const VERTICAL = { placeBottom: 0, placeMiddle: 1, 'place-linesSpread': 2, 'place-lines': 3, placeTop: 4 };
const STACKED = 255; // one letter below the other
const TURNS = { none: 0, up: 45, down: -45, standing: 90, hanging: -90, stacked: STACKED };
const READING = { text: 0, left: 1, right: 2 }; // text: as its first letter wants it

/**
 * @param {object} text  the tools of textTools()
 * @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells
 * @param {(kind: string) => void} merge  joins the chosen cells: 'MergeCenter', 'MergeAcross', 'Merge', or 'None' to part them
 */
export function sheetAlignGroup({ api, Asc }, { text, wrap, merge }, cells) {
  const { c_oAscMergeOptions: joined } = Asc;
  const align = cells((place) => api.asc_setCellAlign(place)), vertical = cells((place) => api.asc_setCellVertAlign(place)), turn = cells((angle) => api.asc_setCellAngle(angle));
  const place = (id, icon) => ({ id, icon, isOn: (now) => now.vertical === VERTICAL[id], run: () => vertical(VERTICAL[id]) });
  const horizontal = (id, number) => ({ id: `place-${id}`, isOn: (now) => now.horizontal === number, run: (now) => align(now.horizontal === number ? null : number) });
  const lines = (id) => ({ id, isOn: (now) => now.vertical === VERTICAL[id], run: () => vertical(VERTICAL[id]) });
  const others = [horizontal('spread', SPREAD), horizontal('across', ACROSS), lines('place-lines'), lines('place-linesSpread')];
  const angleOf = (now) => (now.angle === STACKED ? undefined : now.angle);
  const nameOf = (names, value, name) => Object.keys(names).find((key) => names[key] === value) ?? name;
  return {
    id: 'alignment',
    parts: [
      { row: text.align.choices },
      { row: [place('placeTop', 'layout-align-top'), place('placeMiddle', 'layout-align-middle'), place('placeBottom', 'layout-align-bottom')] },
      { id: 'places', value: () => '', list: () => others },
      { id: 'cellIndent', step: 1, min: 0, max: 250, digits: 0, value: (now) => now.indent, set: cells((steps) => api.asc_setCellIndent(steps)) },
      { id: 'wrap', isOn: (now) => now.wrap, run: wrap.run },
      { id: 'shrink', isOn: (now) => now.shrink, isOff: (now) => now.wrap, hint: 'hint.isWrapped', run: (now) => cells((on) => api.asc_setCellTextShrink(on))(!now.shrink) },
      {
        id: 'turned',
        value: (now) => t(`turn.${nameOf(TURNS, now.angle, 'own')}`),
        list: () => Object.entries(TURNS).map(([id, angle]) => ({ id: `turn-${id}`, name: t(`turn.${id}`), isOn: (now) => now.angle === angle, run: () => turn(angle) })),
      },
      { id: 'angle', step: 15, min: -90, max: 90, digits: 0, start: 0, value: angleOf, set: turn, unit: '°' },
      {
        id: 'readingOrder',
        value: (now) => t(`reading.${nameOf(READING, now.reading, 'text')}`),
        list: () => Object.entries(READING).map(([id, order]) => ({ id: `reading-${id}`, name: t(`reading.${id}`), isOn: (now) => now.reading === order, run: () => cells((way) => api.asc_setCellReadingOrder(way))(order) })),
      },
      {
        id: 'joining', needsAll: 'sheet',
        isOff: (now) => now.merged === joined.Disabled, // one cell alone
        hint: 'chooseCells',
        value: () => '',
        list: () => [
          { id: 'join-centre', run: () => merge('MergeCenter') },
          { id: 'join-lines', run: () => merge('MergeAcross') },
          { id: 'join-all', run: () => merge('Merge') },
          { id: 'join-apart', run: () => merge('None') },
        ],
      },
    ],
  };
}
