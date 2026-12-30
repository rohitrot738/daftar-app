// The menu "insert" of a document: pages, tables, pictures, shapes, charts, and text in boxes.
import { t } from '../../strings.js';
import { dropCapRow } from './paragraph.js';
import { smartArtPart } from './smart-art.js';

export const pagesGroup = ({ api }) => ({
  id: 'pages',
  parts: [
    { id: 'pageBreak', icon: 'page-break', closes: true, run: () => api.put_AddPageBreak() },
    { id: 'blankPage', icon: 'file-plus', closes: true, run: () => api.asc_AddBlankPage() },
  ],
});

export function tablesGroup({ api, hasChosen }) {
  const size = { columns: 3, rows: 3 };
  const count = (id, key, max) => ({ id, step: 1, min: 1, max, digits: 0, value: () => size[key], set: (number) => { size[key] = number; } });
  return {
    id: 'tables',
    parts: [
      {
        id: 'tableNew',
        page: () => [
          count('tableColumns', 'columns', 20), count('tableRows', 'rows', 200),
          { id: 'tableMake', icon: 'plus', closes: true, run: () => api.put_Table(size.columns, size.rows) },
        ],
      },
      {
        id: 'textToTable', icon: 'table', closes: true, isOff: (now) => now.inTable || !hasChosen(), hint: 'hint.textForTable',
        run: () => api.asc_ConvertTextToTable(api.asc_PreConvertTextToTable()),
      },
    ],
  };
}

const SHAPES = ['basic', 'arrows', 'math', 'flow', 'stars', 'callouts', 'buttons', 'rectangles', 'lines']; // the engine's order
const SHOWN_FIRST = ['lines', 'rectangles'];
const BY_HAND = ['spline', 'polyline1', 'polyline2']; // are drawn with the finger, see the menu "draw"
const SHAPE_SIZE = 28; // px

/**
 * All shapes that there are, as rows of buttons.
 * @param {{prefix: string, use: (preset: string) => void, isOn: (preset: string) => boolean}} options
 */
export function shapeRows(engine, { prefix, use, isOn, ...more }) {
  const [, types] = engine.api.asc_getPropertyEditorShapes();
  const presets = SHAPES.map((_, i) => types[i].map(({ Type }) => Type).filter((preset) => preset !== 'textRect' && !BY_HAND.includes(preset)));
  const rows = SHAPES.map((group, i) => ({
    id: `shapes.${group}`,
    wraps: true,
    row: presets[i].filter((preset) => presets.findLastIndex((others) => others.includes(preset)) === i).map((preset, at) => ({
      id: `${prefix}-${preset}`, name: t('shape.name', { group: t(`tool.shapes.${group}`), number: at + 1 }), ...(isOn && { isOn: () => isOn(preset) }), ...more, run: () => use(preset),
      outline: () => ({
        path: engine.shapePath(preset.replace(/With(Two)?Arrows?$/, ''), SHAPE_SIZE, SHAPE_SIZE * (['rectangles', 'flow'].includes(group) ? 0.7 : 1)),
        ends: /WithTwoArrows$/.test(preset) ? 2 : /WithArrow$/.test(preset) ? 1 : 0,
      }),
    })),
  }));
  return [...SHOWN_FIRST.map((group) => rows[SHAPES.indexOf(group)]), ...rows.filter((_, i) => !SHOWN_FIRST.includes(SHAPES[i]))];
}

/** The kinds of charts, and the engine's numbers for the forms that they have. */
const CHARTS = {
  column: { icon: 'chart-bar', forms: { plain: 0, stacked: 1, share: 2, deep: 3, deepStacked: 4, deepShare: 5, deepRows: 6 } },
  bar: { icon: 'chart-bar-popular', forms: { plain: 16, stacked: 17, share: 18, deep: 19, deepStacked: 20, deepShare: 21 } },
  line: { icon: 'chart-line', forms: { plain: 7, points: 10, stacked: 8, stackedPoints: 11, share: 9, sharePoints: 12, deep: 13 } },
  pie: { icon: 'chart-pie', forms: { plain: 14, deep: 15 } },
  ring: { icon: 'chart-donut', forms: { plain: 25 } },
  area: { icon: 'chart-area', forms: { plain: 22, stacked: 23, share: 24 } },
  scatter: { icon: 'chart-dots', forms: { plain: 30, smooth: 33, smoothLines: 32, lines: 29, onlyLines: 28 } },
  mixed: { icon: 'chart-histogram', forms: { plain: 39, second: 40, area: 41 } },
  radar: { icon: 'chart-radar', forms: { plain: 42, points: 43, filled: 44 } },
  stock: { icon: 'chart-candle', forms: { plain: 26 } },
};

const formName = (kind, form) => (form === 'plain' ? t(`chart.${kind}`) : `${t(`chart.${kind}`)}, ${t(`chartForm.${form}`)}`);
/** @param {number|undefined} type  the engine's number */
export function chartName(type) {
  for (const [kind, { forms }] of Object.entries(CHARTS)) for (const [form, number] of Object.entries(forms)) if (number === type) return formName(kind, form);
  return t('part.own');
}

/** All kinds of charts as lines of a list. @param {(type: number) => void} use */
export const chartChoices = (use, isOn) => Object.entries(CHARTS).flatMap(([kind, { icon, forms }]) => Object.entries(forms).map(([form, type]) => ({
  id: `chart-${type}`, icon, name: formName(kind, form),
  closes: !isOn, writes: false, isOn: isOn && ((now) => isOn(now, type)), run: () => use(type),
})));

export const picturesGroup = (engine, addPicture) => ({
  id: 'pictures',
  parts: [
    { id: 'picture', icon: 'photo', closes: true, writes: false, run: () => addPicture() },
    { id: 'shape', page: () => shapeRows(engine, { prefix: 'shape', use: engine.addShape, closes: true, writes: false }) },
    smartArtPart(engine),
    { id: 'chart', list: () => chartChoices((type) => engine.api.asc_addChartDrawingObject(type)), value: () => '' },
  ],
});

export const wordArtPart = (engine) => ({
  id: 'wordArt',
  page: () => [{
    id: 'wordArtLook', wraps: true,
    row: engine.api.asc_getTextArtPreviews().map((image, i) => ({ id: `wordArt-${i}`, name: t('wordArt.name', { number: i + 1 }), closes: true, writes: false, image, run: () => engine.addWordArt(i) })),
  }],
});

const DATES = ['d MMMM yyyy', 'dddd, d MMMM yyyy', 'dd/MM/yyyy', 'dd-MM-yyyy', 'd MMM yyyy', 'MMMM yyyy', 'h:mm AM/PM', 'HH:mm', 'dd/MM/yyyy h:mm AM/PM'];
const LANGUAGES = [1081, 16393]; // Hindi, and English as in India

export function textGroup(engine) {
  const { api, Asc } = engine;
  let isFixed = true;
  const date = (format, language) => {
    const date = new Asc.CAscDateTime();
    date.put_Lang(language);
    date.put_Format(format);
    date.put_Update(!isFixed);
    return date;
  };
  return {
    id: 'boxes',
    parts: [
      { id: 'textBox', icon: 'text-resize', closes: true, writes: true, run: () => engine.addShape('textRect') },
      wordArtPart(engine),
      dropCapRow(engine),
      {
        id: 'date',
        page: () => [
          { id: 'dateFollows', isOn: () => !isFixed, run: () => { isFixed = !isFixed; } },
          ...LANGUAGES.flatMap((language) => DATES.map((format) => [language, format])).filter(([language, format]) => language === LANGUAGES[0] ? /MMM/.test(format) : true).map(([language, format]) => ({
            id: `date-${language}-${format}`, name: date(format, language).get_String(), icon: 'calendar', closes: true, run: () => api.asc_addDateTime(date(format, language)),
          })),
        ],
      },
    ],
  };
}
