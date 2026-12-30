// The buttons of a presentation.
import { followDrawing } from './drawing.js';
import { numbersInTable } from './menus/chart-data.js';
import { clipboardGroup, editingGroup } from './menus/clipboard.js';
import { createComments } from './menus/comments.js';
import { drawingMenus } from './menus/drawing.js';
import { chosenOf } from './menus/drawings-list.js';
import { fileMenu } from './menus/file.js';
import { followFont, fontGroup } from './menus/font.js';
import { followLinks } from './menus/links.js';
import { changeParagraphs, followParagraph } from './menus/paragraph.js';
import { languagePart } from './menus/proofing.js';
import { chartChoices } from './menus/insert.js';
import { mediaGroup, slideInsertMenu } from './menus/slide-insert.js';
import { slideAnimationsMenu } from './menus/slide-animations.js';
import { slideLookMenu } from './menus/slide-look.js';
import { slideShowMenu } from './menus/slide-show.js';
import { slideTransitionsMenu } from './menus/slide-transitions.js';
import { placeOnSlide } from './menus/slide-place.js';
import { WITH_SLIDE, followSlides, slidesGroup } from './menus/slide-slides.js';
import { WITH_TEXT, boxGroup, followSlideText, listTools, slideParagraphGroup } from './menus/slide-text.js';
import { slideTableGroups } from './menus/slide-table.js';
import { followSlideView, masterMenu, onSlides, slideViewMenu } from './menus/slide-view.js';
import { smartArtPart } from './menus/smart-art.js';
import { followTable } from './menus/table-parts.js';
import { createNotesPane } from './notes-pane.js';
import { createSlideList } from './slide-list.js';
import { openSorter } from './slide-sorter.js';
import { createState } from './state.js';
import { pageText, tableTool } from './tools-page.js';
import { designColour, toColour } from './tools-text.js';

const SIZES = [10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
const NO_TEXT = {
  bold: false, italic: false, underline: false, strike: false, caps: false, smallCaps: false, level: 0, font: '', size: undefined, colour: undefined, marker: undefined, spacing: undefined, align: undefined, anchor: undefined,
};

/**
 * @param {{holder: HTMLElement, addPicture: (box?: object) => void, addPictureSlides: () => void, addMedia: (kind: 'video'|'sound') => void, keepMedia: (media: object) => void, choosePicture: () => Promise<Blob|null>, takeDesign: (id: string|null, isAll: boolean) => void, chooseSound: () => Promise<object|null>, keepPicture: (address: string) => void, startShow: () => void, search: () => void, openPage: (part: object) => void, copying: object, file: object}} options
 *   copying: see menus/clipboard.js. file: see menus/file.js
 */
export function createSlideTools(engine, { holder, addPicture, addPictureSlides, addMedia, keepMedia, choosePicture, takeDesign, chooseSound, keepPicture, startShow, search, openPage, copying, file, writer }) {
  const { api, on, Asc } = engine;
  const state = createState();
  const list = createSlideList(holder, engine, state);
  const text = pageText(engine, state, { sizes: SIZES, colourOf: (hex) => (hex === null ? designColour(engine) : toColour(engine, hex)) });
  followFont(engine, state);
  followParagraph(engine, state);
  followSlideText(engine, state);
  followSlides(engine, state);
  followSlideView(engine, state);
  followLinks(engine, state);
  on('asc_onCountPages', (slides) => state.set({ slides }));
  on('asc_onFocusObject', (objects) => {
    const hasText = objects.some((object) => object.get_ObjectType() === Asc.c_oAscTypeSelectElement.Paragraph);
    const isWriting = ['caret', 'text'].includes(engine.selection()?.kind), chosen = isWriting ? [] : chosenOf(engine);
    state.set({
      ...(hasText ? {} : NO_TEXT), hasText, isWriting,
      hasTables: chosen.length > 1 && chosen.every(({ kind }) => kind === 'table'), // of several tables the engine tells nothing
    });
  });
  const drawing = followDrawing(engine, state), table = followTable(engine, state); // after isWriting: see waits in menus/drawing.js
  state.onChange(({ hasText }) => hasText || engine.leaveText()); // the engine leaves the keyboard open for nothing
  engine.onEmptyBox((kind, box) => ({
    picture: () => addPicture(box), table: () => api.put_Table(3, 3, box), smartArt: () => openPage(smartArtPart(engine, box)),
    chart: () => openPage({ id: 'chart', page: () => chartChoices((type) => api.asc_addChartDrawingObject(type, box)) }),
  }[kind]()));

  const comments = createComments(engine, writer), notes = createNotesPane(holder, engine, state);
  engine.onComment((id) => openPage(comments.pageOf(id)));
  const insert = slideInsertMenu(engine, { addPicture, addPictureSlides, addMedia }), onMasters = ['tables', 'pictures', 'signs'];
  const withSlides = (menu) => ({ ...menu, isAway: (now) => Boolean(now.isMaster) });

  const forText = (tool) => ({ ...tool, isOff: (now) => !now.hasText, hint: 'chooseText' });
  const forSlide = (tool) => ({ ...tool, isOff: (now) => !now.slides, hint: 'noSlide' }), forOpenSlide = (tool) => onSlides(forSlide(tool));
  const changeText = changeParagraphs(engine), forCapitals = (caps, smallCaps) => changeText((change) => { change.put_AllCaps(caps); change.put_SmallCaps(smallCaps); });
  const font = fontGroup(engine, text, {
    caps: (on) => forCapitals(on, false),
    smallCaps: (on) => forCapitals(false, on),
    spacing: (mm) => changeText((change) => change.put_TextSpacing(mm)),
    marker: (rgb) => (rgb ? api.SetMarkerFormat(true, true, ...rgb) : api.SetMarkerFormat(true, false)),
  }, { anyMarker: true });
  return {
    state,
    menus: [
      ...drawingMenus(engine, drawing, {
        choosePicture, keepPicture, place: placeOnSlide(engine, drawing), numbers: numbersInTable, media: mediaGroup(engine, keepMedia), onSlide: true,
        table: [...slideTableGroups(engine, table, text, choosePicture), placeOnSlide(engine, table, (step) => drawing.change({ order: step }))],
      }),
      masterMenu(engine),
      fileMenu(engine, 'slide', file),
      {
        id: 'home',
        groups: [
          clipboardGroup(engine, copying), onSlides(slidesGroup(engine)), { ...font, within: [WITH_TEXT] }, slideParagraphGroup(engine, text, choosePicture), boxGroup(engine), editingGroup(engine, search),
        ],
      },
      withSlides(insert),
      { ...insert, groups: insert.groups.filter(({ id }) => onMasters.includes(id)), isAway: (now) => !now.isMaster },
      withSlides(slideLookMenu(engine, { takeDesign, choosePicture })),
      withSlides(slideTransitionsMenu(engine, { chooseSound })),
      withSlides(slideAnimationsMenu(engine, { holder, chooseSound })),
      withSlides(slideShowMenu(engine, { startShow })),
      withSlides({
        id: 'review',
        groups: [...comments.groups.map((group) => ({ ...group, within: [WITH_SLIDE] })), { id: 'languages', within: [WITH_TEXT], parts: [languagePart(engine)] }],
      }),
      slideViewMenu(engine, { notes, openSorter: () => openSorter(engine) }),
    ],
    groups: [
      [{ id: 'search', icon: 'search', run: search }],
      [
        onSlides({
          id: 'addSlide',
          icon: 'square-plus',
          run({ hasText }) {
            api.AddSlide();
            if (hasText) engine.editTitle(); // who is writing goes on with the title
          },
        }),
        forOpenSlide({ id: 'copySlide', icon: 'copy-plus', run: () => api.DublicateSlide() }),
        forOpenSlide({ id: 'deleteSlide', icon: 'trash', run: () => api.DeleteSlide() }),
      ],
      [
        { id: 'slides', icon: 'layout-bottombar', isOn: (now) => now.list, run: list.toggle },
        forOpenSlide({ id: 'show', icon: 'player-play', run: () => startShow() }),
      ],
      [text.bold, text.italic, text.underline].map(forText),
      [text.size, text.colour].map(forText),
      [
        listTools(engine)[0],
        { ...text.align, choices: text.align.choices.filter(({ id }) => id !== 'justify') },
      ].map(forText),
      [
        forSlide({ id: 'picture', icon: 'photo', run: () => addPicture() }),
        forSlide(tableTool(engine)),
      ],
    ],
  };
}
