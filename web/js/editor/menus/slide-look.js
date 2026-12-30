// The menu "design" of a presentation: its theme, the size of its slides, and what is behind them.
import { t } from '../../strings.js';
import { passOn } from '../lock.js';
import { createLooks } from '../looks.js';
import { themeParts } from './design.js';
import { fillName, fillParts } from './fill-parts.js';
import { WITH_SLIDE } from './slide-slides.js';

/** The themes of the app: their files in designs/, and the names that they have in a presentation. scripts/build-web.mjs makes the files. */
export const DESIGNS = {
  usual: 'Daftar', blank: 'Blank', basic: 'Basic', classic: 'Classic', official: 'Official', leaf: 'Green leaf', lines: 'Lines', office: 'Office', safari: 'Safari', dotted: 'Dotted', corner: 'Corner', turtle: 'Turtle',
};
const CM = 360000; // of the numbers in a file
const SIZES = { // as PowerPoint has them, and what a phone shows. type: one of c_oAscSlideSZType
  wide: [12192000, 6858000], screen: [9144000, 5143500, 'SzScreen16x9'], old: [9144000, 6858000, 'SzScreen4x3'], tablet: [9144000, 5715000, 'SzScreen16x10'],
  a4: [9906000, 6858000, 'SzA4'], a3: [12801600, 9601200, 'SzA3'], film: [10287000, 6858000, 'Sz35mm'], banner: [7315200, 914400, 'SzBanner'], square: [6858000, 6858000],
};
const near = (a, b) => Math.abs(a - b) < 1000;
const inCm = (size) => Math.round(size / CM * 10) / 10;

/** @param {(id: string|null, isAll: boolean) => void} takeDesign  null: the theme of another presentation, which the person chooses */
function designPart(engine, takeDesign) {
  let isAll = true;
  return {
    id: 'design', value: () => { const now = engine.designName(), id = Object.keys(DESIGNS).find((id) => DESIGNS[id] === now); return id ? t(`design.${id}`) : now; },
    page: () => [
      { id: 'designForChosen', isOn: () => !isAll, writes: false, run: () => { isAll = !isAll; } },
      {
        id: 'designs', wraps: true,
        row: Object.keys(DESIGNS).map((id) => ({ id: `design-${id}`, name: t(`design.${id}`), caption: true, image: () => `/designs/${id}.webp`, isOn: () => engine.designName() === DESIGNS[id], run: () => takeDesign(id, isAll) })),
      },
      { id: 'designOther', icon: 'folder-open', closes: true, writes: false, run: () => takeDesign(null, isAll) },
    ],
  };
}

function sizeGroup(engine) {
  const { Asc } = engine;
  let isWhole = true;
  const now = () => { const { width, height } = engine.slideSize(); return { width, height, isUpright: width < height }; };
  const put = (width, height, type = 'SzCustom') => engine.setSlideSize({ width: Math.round(width), height: Math.round(height), type: Asc.c_oAscSlideSZType[type], isWhole });
  const isSize = ([across, down]) => { const { width, height, isUpright } = now(); return near(width, isUpright ? down : across) && near(height, isUpright ? across : down); };
  const known = () => Object.keys(SIZES).find((id) => isSize(SIZES[id]));
  const putKnown = ([across, down, type], isUpright) => (isUpright ? put(down, across, type) : put(across, down, type));
  const turn = (id, icon, isUpright) => ({
    id, icon, isOn: () => now().isUpright === isUpright,
    run: () => { const { width, height, isUpright: was } = now(), type = SIZES[known()]?.[2]; if (was !== isUpright) put(height, width, type); },
  });
  const length = (id, key) => ({ id, unit: t('unit.cm'), step: 0.5, min: 2.6, max: 142.2, value: () => now()[key] / CM, set: (cm) => put(...Object.values({ width: now().width, height: now().height, [key]: cm * CM })) });
  return {
    id: 'slideSize',
    parts: [
      {
        id: 'slideSize', value: () => { const id = known(); return id ? t(`slideSize.${id}`) : t('part.own'); },
        list: () => Object.entries(SIZES).map(([id, size]) => ({
          id: `slideSize-${id}`, name: t('size.cm', { name: t(`slideSize.${id}`), width: inCm(size[0]), height: inCm(size[1]) }), isOn: () => isSize(size), run: () => putKnown(size, now().isUpright),
        })),
      },
      { id: 'orientation', row: [turn('upright', 'rectangle-vertical', true), turn('sideways', 'rectangle', false)] },
      { id: 'slideSizeOwn', page: () => [length('pageWidth', 'width'), length('pageHeight', 'height')] },
      { id: 'slideSizeWhole', isOn: () => isWhole, writes: false, run: () => { isWhole = !isWhole; } },
    ],
  };
}

function backgroundGroup(engine, choosePicture) {
  const { api, Asc } = engine, { readFill, toFill } = createLooks(engine);
  const change = (key, value = true) => {
    const props = new Asc.CAscSlideProps();
    props[key](value);
    api.SetSlideProps(props);
  };
  const fill = () => readFill(engine.background().fill);
  const address = async () => { const picture = await choosePicture(); return picture && engine.pictureAddress(picture); };
  return {
    id: 'slideBackground',
    parts: [
      {
        id: 'slideFill', value: () => fillName(fill()), follows: () => fill().kind,
        page: () => fillParts(['colour', 'gradient', 'pattern', 'picture'], fill, (wanted) => change('put_background', toFill(wanted)), engine, address),
      },
      { id: 'layoutShapes', isOn: () => engine.background().hasShapes, run: () => change('put_ShowMasterSp', !engine.background().hasShapes) },
      { id: 'backgroundForAll', icon: 'copy', run: () => change('put_ApplyBackgroundToAll') },
      { id: 'backgroundReset', icon: 'refresh', isOff: () => !engine.background().isOwn, hint: 'hint.backgroundOfLayout', run: () => change('put_ResetBackground') },
    ],
  };
}

export function slideLookMenu(engine, { takeDesign, choosePicture }) {
  const onSlide = ({ id, parts }) => ({ id, parts: passOn({ within: [WITH_SLIDE] }, parts) });
  return {
    id: 'design',
    groups: [
      onSlide({ id: 'theme', parts: [designPart(engine, takeDesign), ...themeParts(engine).filter(({ id }) => id !== 'theme')] }),
      sizeGroup(engine),
      onSlide(backgroundGroup(engine, choosePicture)),
    ],
  };
}
