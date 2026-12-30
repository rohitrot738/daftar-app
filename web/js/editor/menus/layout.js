// The menu "layout" of a document: the pages, and the room around a paragraph.
import { t } from '../../strings.js';
import { distances } from './paragraph.js';
import { nameOfSize, round } from './small-parts.js';

const CM = 10; // the engine counts in mm
const TWIPS = 1440 / 2.54; // in a cm
const GAP = 12.5; // mm, between columns
const MIN_COLUMN = 12.7; // mm

/** Top and bottom, left, right in mm. On both sides of a sheet left is where the pages are held together. */
const MARGINS = { normal: [25.4, 25.4, 25.4], narrow: [12.7, 12.7, 12.7], moderate: [25.4, 19.05, 19.05], wide: [25.4, 50.8, 50.8], mirrored: [25.4, 31.75, 25.4] };
/** Upright, in mm. */
const SIZES = {
  A4: [210, 297], A3: [297, 420], A5: [148, 210], A6: [105, 148], 'B4 (JIS)': [257, 364], 'B5 (JIS)': [182, 257],
  Letter: [215.9, 279.4], Legal: [215.9, 355.6], Foolscap: [215.9, 330.2], Executive: [184.2, 266.7], Tabloid: [279.4, 431.8],
  photo: [101.6, 152.4], envelopeDL: [110, 220], envelopeC5: [162, 229], envelope10: [104.8, 241.3],
};

const near = (a, b) => Math.abs(a - b) < 0.3;

export function layoutGroups(engine) {
  const { api, Asc, changePages } = engine;
  const { NextPage, OddPage, EvenPage, Continuous } = Asc.c_oAscSectionBreakType;
  const Restart = Asc.c_oAscLineNumberRestartType, Apply = Asc.c_oAscSectionApplyType;
  let isAll = false;

  const page = () => api.asc_GetSectionProps();
  const change = (put) => changePages(() => {
    const props = new Asc.CDocumentSectionProps();
    put(props, page());
    api.asc_SetSectionProps(props);
  }, isAll);
  /** A length of the page. */
  const length = (id, get, put, { min = 0, max = 55, ...more } = {}) => ({
    id, unit: t('unit.cm'), step: 0.25, min, max, value: () => page()[get]() / CM, set: (cm) => change((props) => props[put](cm * CM)), ...more,
  });

  // ---- margins ----

  const fits = ([outer, left, right], id) => {
    const now = page();
    return near(now.get_TopMargin(), outer) && near(now.get_BottomMargin(), outer) && near(now.get_LeftMargin(), left) && near(now.get_RightMargin(), right)
      && Boolean(now.get_MirrorMargins()) === (id === 'mirrored');
  };
  const nameOfMargins = () => Object.entries(MARGINS).find(([id, margins]) => fits(margins, id))?.[0];
  const margins = {
    id: 'margins', value: () => { const id = nameOfMargins(); return id ? t(`margins.${id}`) : t('part.own'); },
    list: () => Object.entries(MARGINS).map(([id, [outer, left, right]]) => ({
      id: `margins-${id}`, name: t('margins.size', { name: t(`margins.${id}`), outer: round(outer / CM), left: round(left / CM), right: round(right / CM) }),
      isOn: () => nameOfMargins() === id,
      run: () => change((props) => {
        props.put_TopMargin(outer);
        props.put_BottomMargin(outer);
        props.put_LeftMargin(left);
        props.put_RightMargin(right);
        props.put_MirrorMargins(id === 'mirrored');
      }),
    })),
  };
  const marginsOwn = {
    id: 'marginsOwn',
    page: () => [
      length('marginTop', 'get_TopMargin', 'put_TopMargin'), length('marginBottom', 'get_BottomMargin', 'put_BottomMargin'),
      length('marginLeft', 'get_LeftMargin', 'put_LeftMargin'), length('marginRight', 'get_RightMargin', 'put_RightMargin'),
      length('gutter', 'get_Gutter', 'put_Gutter'),
      { id: 'gutterTop', isOn: () => page().get_GutterAtTop(), run: () => change((props, now) => props.put_GutterAtTop(!now.get_GutterAtTop())) },
      { id: 'mirrorMargins', isOn: () => page().get_MirrorMargins(), run: () => change((props, now) => props.put_MirrorMargins(!now.get_MirrorMargins())) },
    ],
  };

  // ---- the paper ----

  const isUpright = () => page().get_W() <= page().get_H();
  const turn = (id, icon, upright) => ({ id, ...icon, isOn: () => isUpright() === upright, run: () => changePages(() => { if (isUpright() !== upright) api.change_PageOrient(upright); }, isAll) });
  const isSize = ([width, height]) => { const now = [page().get_W(), page().get_H()].sort((a, b) => a - b); return near(now[0], width) && near(now[1], height); };
  const size = {
    id: 'pageSize', value: () => { const id = Object.keys(SIZES).find((id) => isSize(SIZES[id])); return id ? nameOfSize(id) : t('part.own'); },
    list: () => Object.entries(SIZES).map(([id, [width, height]]) => ({
      id: `size-${id}`, name: t('size.cm', { name: nameOfSize(id), width: round(width / CM), height: round(height / CM) }), isOn: () => isSize([width, height]),
      run: () => change((props) => {
        const [across, down] = isUpright() ? [width, height] : [height, width];
        props.put_W(across);
        props.put_H(down);
      }),
    })),
  };
  const sizeOwn = { id: 'pageSizeOwn', page: () => [length('pageWidth', 'get_W', 'put_W', { min: 2.5, max: 55.8 }), length('pageHeight', 'get_H', 'put_H', { min: 2.5, max: 55.8 })] };

  // ---- columns ----

  const columns = () => api.asc_GetColumnsProps();
  /** What the columns are now: {count, isEqual, gap, line, all: [{width, gap}], total}. */
  const shape = () => {
    const now = columns(), total = now.get_TotalWidth(), isEqual = now.get_EqualWidth(), gap = now.get_Space();
    const count = isEqual ? now.get_Num() : now.get_ColsCount();
    const all = Array.from({ length: count }, (_, i) => {
      if (!isEqual) return { width: now.get_Col(i).get_W(), gap: now.get_Col(i).get_Space() };
      return { width: (total - gap * (count - 1)) / count, gap: i < count - 1 ? gap : 0 };
    });
    return { count, isEqual, gap, line: now.get_Sep(), all, total };
  };
  const setColumns = (make) => changePages(() => {
    const now = shape(), { count, isEqual, gap, line, all } = { ...now, ...make(now) };
    const props = new Asc.CDocumentColumnsProps();
    props.put_Num(isEqual ? count : all.length);
    props.put_EqualWidth(isEqual);
    props.put_Space(gap);
    props.put_Sep(line);
    if (!isEqual) all.forEach(({ width, gap }, i) => props.put_ColByValue(i, width, gap));
    api.asc_SetColumnsProps(props);
  }, isAll);
  const equal = (count) => () => ({ count, isEqual: true, gap: GAP });
  /** One narrow column and one that is twice as wide. */
  const sided = (isLeft) => ({ total }) => {
    const narrow = (total - 2 * GAP) / 3, wide = total - narrow - GAP;
    return { isEqual: false, all: [{ width: isLeft ? narrow : wide, gap: GAP }, { width: isLeft ? wide : narrow, gap: 0 }] };
  };
  const COLUMNS = { one: equal(1), two: equal(2), three: equal(3), left: sided(true), right: sided(false) };
  const nameOfColumns = () => {
    const { count, isEqual, all } = shape();
    if (count === 1) return 'one';
    if (isEqual) return { 2: 'two', 3: 'three' }[count];
    return count === 2 ? (all[0].width < all[1].width ? 'left' : 'right') : undefined;
  };
  const columnList = {
    id: 'columns', value: () => { const id = nameOfColumns(); return id ? t(`columns.${id}`) : t('columns.count', { count: shape().count }); },
    list: () => Object.entries(COLUMNS).map(([id, make]) => ({ id: `columns-${id}`, name: t(`columns.${id}`), isOn: () => nameOfColumns() === id, run: () => setColumns(make) })),
  };
  /** What one column gets, its neighbour loses. */
  const resize = (i, width) => ({ all }) => {
    const other = i < all.length - 1 ? i + 1 : i - 1, both = all[i].width + all[other].width;
    const kept = Math.min(Math.max(width, MIN_COLUMN), both - MIN_COLUMN);
    return { all: all.map((column, at) => (at === i ? { ...column, width: kept } : at === other ? { ...column, width: both - kept } : column)) };
  };
  const spread = (i, gap) => ({ all }) => ({ all: all.map((column, at) => (at === i ? { gap, width: Math.max(MIN_COLUMN, column.width + column.gap - gap) } : column)) });
  const columnsOwn = {
    id: 'columnsOwn', follows: () => `${shape().count} ${shape().isEqual}`,
    page() {
      const now = shape();
      const inCm = (id, more) => ({ id, unit: t('unit.cm'), step: 0.25, min: 0, max: 50, ...more });
      return [
        { id: 'columnsCount', step: 1, min: 1, max: 12, digits: 0, value: () => shape().count, set: (count) => setColumns(({ total, gap }) => ({ count, isEqual: true, gap: Math.min(gap || GAP, (total - count * MIN_COLUMN) / (count - 1 || 1)) })) },
        { id: 'columnsLine', isOn: () => shape().line, isOff: () => shape().count < 2, hint: 'hint.columns', run: () => setColumns(({ line }) => ({ line: !line })) },
        { id: 'columnsEqual', isOn: () => shape().isEqual, isOff: () => shape().count < 2, hint: 'hint.columns', run: () => setColumns(({ isEqual, all }) => ({ isEqual: !isEqual, gap: all[0].gap })) },
        ...(now.isEqual ? [inCm('columnsGap', { isOff: () => shape().count < 2, value: () => shape().gap / CM, set: (cm) => setColumns(() => ({ gap: cm * CM })) })] : now.all.flatMap((_, i) => [
          inCm(`columnWidth-${i}`, { name: t('columns.width', { number: i + 1 }), value: () => shape().all[i]?.width / CM, set: (cm) => setColumns(resize(i, cm * CM)) }),
          ...(i < now.count - 1 ? [inCm(`columnGap-${i}`, { name: t('columns.gap', { number: i + 1 }), value: () => shape().all[i]?.gap / CM, set: (cm) => setColumns(spread(i, cm * CM)) })] : []),
        ])),
      ];
    },
  };

  // ---- breaks ----

  const breakAt = (id, name, run) => ({ id: `break-${id}`, name, closes: true, run });
  const breaks = {
    id: 'breaks', value: () => '',
    list: () => [
      breakAt('page', t('break.page'), () => api.put_AddPageBreak()),
      breakAt('column', t('break.column'), () => api.put_AddColumnBreak()),
      breakAt('below', t('break.below'), () => engine.addLineBelowPictures()),
      breakAt('nextPage', t('break.nextPage'), () => api.add_SectionBreak(NextPage)),
      breakAt('continuous', t('break.continuous'), () => api.add_SectionBreak(Continuous)),
      breakAt('even', t('break.even'), () => api.add_SectionBreak(EvenPage)),
      breakAt('odd', t('break.odd'), () => api.add_SectionBreak(OddPage)),
    ],
  };

  // ---- the numbers of the lines ----

  const numbers = () => api.asc_GetLineNumbersProps();
  const setNumbers = (put) => engine.onPage(() => {
    const props = put && (numbers() ?? new Asc.CSectionLnNumType(1));
    put?.(props);
    api.asc_SetLineNumbersProps(isAll ? Apply.All : Apply.Current, props);
  });
  const STARTS = { through: Restart.Continuous, page: Restart.NewPage, section: Restart.NewSection };
  const lineNumbers = {
    id: 'lineNumbers', value: () => (numbers() ? t(`lineNumbers.${Object.keys(STARTS).find((id) => STARTS[id] === numbers().get_Restart())}`) : t('part.none')),
    list: () => [
      { id: 'lineNumbers-none', name: t('part.none'), isOn: () => !numbers(), run: () => setNumbers(null) },
      ...Object.entries(STARTS).map(([id, start]) => ({ id: `lineNumbers-${id}`, name: t(`lineNumbers.${id}`), isOn: () => numbers()?.get_Restart() === start, run: () => setNumbers((props) => props.put_Restart(start)) })),
    ],
  };
  const isPlain = () => !numbers();
  const lineNumbersOwn = {
    id: 'lineNumbersOwn', isOff: isPlain, hint: 'hint.lineNumbers',
    page: () => [
      { id: 'lineFrom', step: 1, min: 1, max: 32767, digits: 0, value: () => numbers()?.get_Start(), set: (from) => setNumbers((props) => props.put_Start(from)) },
      { id: 'lineEvery', step: 1, min: 1, max: 100, digits: 0, value: () => numbers()?.get_CountBy(), set: (count) => setNumbers((props) => props.put_CountBy(count)) },
      { id: 'lineDistance', step: 0.25, min: 0, max: 50, start: 0.5, unit: t('unit.cm'), value: () => { const twips = numbers()?.get_Distance(); return twips === undefined ? undefined : twips / TWIPS; }, set: (cm) => setNumbers((props) => props.put_Distance(Math.round(cm * TWIPS))) },
    ],
  };

  // ---- words that go on in the next line ----

  const words = () => api.asc_getAutoHyphenationSettings();
  const setWords = (put) => {
    const settings = words();
    put(settings);
    api.asc_setAutoHyphenationSettings(settings);
  };
  const hyphens = {
    id: 'hyphens', value: () => (words().isAutoHyphenation() ? t('part.on') : ''),
    page: () => [
      { id: 'hyphensOn', isOn: () => words().isAutoHyphenation(), run: () => setWords((settings) => settings.setAutoHyphenation(!settings.isAutoHyphenation())) },
      { id: 'hyphensCaps', isOn: () => words().isHyphenateCaps(), run: () => setWords((settings) => settings.setHyphenateCaps(!settings.isHyphenateCaps())) },
      { id: 'hyphensRoom', step: 0.25, min: 0, max: 50, unit: t('unit.cm'), value: () => words().getHyphenationZone() / TWIPS, set: (cm) => setWords((settings) => settings.setHyphenationZone(Math.round(cm * TWIPS))) },
      { id: 'hyphensLimit', step: 1, min: 0, max: 100, digits: 0, value: () => words().getHyphenationLimit(), set: (limit) => setWords((settings) => settings.setHyphenationLimit(limit)) },
    ],
  };

  const { indentLeft, indentRight, spaceBefore, spaceAfter } = distances(engine);
  return [
    {
      id: 'pageSetup',
      parts: [
        margins, marginsOwn,
        { id: 'orientation', row: [turn('upright', { icon: 'rectangle-vertical' }, true), turn('sideways', { icon: 'rectangle' }, false)] },
        size, sizeOwn, columnList, columnsOwn, breaks, lineNumbers, lineNumbersOwn, hyphens,
        { id: 'allPages', isOn: () => isAll, isOff: () => api.asc_GetSectionsCount() < 2, hint: 'hint.oneSection', run: () => { isAll = !isAll; } },
      ],
    },
    { id: 'paragraph', parts: [indentLeft, indentRight, spaceBefore, spaceAfter] },
  ];
}
