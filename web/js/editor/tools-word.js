// The buttons of a document.
import { t } from '../strings.js';
import { createState } from './state.js';
import { clipboardGroup, editingGroup } from './menus/clipboard.js';
import { captionsGroup, crossReferencesGroup } from './menus/captions.js';
import { createChanges, followChanges } from './menus/changes.js';
import { numbersInTable } from './menus/chart-data.js';
import { createComments } from './menus/comments.js';
import { followDrawing } from './drawing.js';
import { createInk } from './ink.js';
import { createMail } from './mail.js';
import { backgroundGroup, themeGroup } from './menus/design.js';
import { comparingGroup } from './menus/compare.js';
import { contentsGroup, followStory } from './menus/contents.js';
import { drawMenu } from './menus/draw.js';
import { drawingMenus } from './menus/drawing.js';
import { placeInText } from './menus/drawing-place.js';
import { fileMenu } from './menus/file.js';
import { followFont, fontGroup } from './menus/font.js';
import { followHeaders, headersGroup } from './menus/headers.js';
import { pagesGroup, picturesGroup, tablesGroup, textGroup } from './menus/insert.js';
import { layoutGroups } from './menus/layout.js';
import { followLinks, linksGroup } from './menus/links.js';
import { letterTools, mailingGroups } from './menus/mailings.js';
import { followParagraph, paragraphGroup } from './menus/paragraph.js';
import { notesGroup } from './menus/notes.js';
import { proofingGroup } from './menus/proofing.js';
import { protectionGroup } from './menus/protection.js';
import { signsGroup } from './menus/signs.js';
import { styleName, stylesGroup } from './menus/styles.js';
import { followTable } from './menus/table-parts.js';
import { tableGroups } from './menus/table.js';
import { followView, viewGroups } from './menus/view.js';
import { pageText, tableTool } from './tools-page.js';

const STYLES = { normal: 'Normal', heading1: 'Heading 1', heading2: 'Heading 2', heading3: 'Heading 3' }; // the engine's names

/** @param {{phoneView: boolean, paper: object, addPicture: () => void, choosePicture: () => Promise<Blob|undefined>, keepPicture: (address: string) => void, search: () => void, copying: object, writer: object, post: object, file: object, pens: {kept: object, keep: (settings: object) => void}}} options */
export function createWordTools(engine, { phoneView, paper, addPicture, choosePicture, keepPicture, search, copying, writer, compare, post, file, pens }) {
  const { api, on, Asc } = engine;
  const state = createState({ page: !phoneView });
  const text = pageText(engine, state);
  const table = followTable(engine, state), drawing = followDrawing(engine, state);
  engine.onEmptyBox((kind, box) => { if (kind === 'picture') addPicture(box); }); // the place that a SmartArt keeps for one
  followFont(engine, state);
  followParagraph(engine, state);
  followLinks(engine, state);
  followHeaders(engine, state);
  followView(engine, state);
  followStory(engine, state);
  on('asc_onParaStyleName', (style) => state.set({ style }));
  on('asc_onFocusObject', () => state.set({ list: listAtCaret() }));

  function listAtCaret() {
    const id = api.asc_GetCurrentNumberingId();
    if (!id) return null;
    const format = api.asc_GetNumberingPr(id).get_Lvl(Math.max(api.asc_GetCurrentNumberingLvl(), 0)).get_Format();
    return [Asc.c_oAscNumberingFormat.Bullet, Asc.c_oAscNumberingFormat.None].includes(format) ? 'bullets' : 'numbers';
  }
  const list = (id, type) => ({ id, isOn: (now) => now.list === id, run: (now) => api.put_ListType(...(now.list === id ? [0, -1] : [type, 0])) });

  const styles = Object.entries(STYLES).map(([id, name]) => {
    const isOn = (now) => now.style === name;
    return { id, text: () => t(`tool.${id}`), isOn, run: (now) => isOn(now) || api.put_Style(name) };
  });
  const page = {
    id: 'page',
    icon: 'file-text',
    needs: 'nothing',
    isOn: (now) => now.page,
    run: (now) => showPage(!now.page),
  };
  function showPage(isPage) {
    if (state.now.page === isPage) return;
    if (!isPage) { // the lines as wide as the phone have no use for them
      api.asc_SetViewRulers(false);
      api.SetMultipageViewMode(false);
    }
    engine.setPhoneView(!isPage);
    state.set({ page: isPage, zoom: engine.zoom() });
  }

  engine.onPageNeeded(() => showPage(true));

  const font = fontGroup(engine, text, {
    caps: (on) => api.put_TextPrCaps(on),
    smallCaps: (on) => api.put_TextPrSmallCaps(on),
    spacing: (mm) => api.put_TextPrSpacing(mm),
    marker: (rgb) => (rgb ? api.put_LineHighLight(true, ...rgb) : api.put_LineHighLight(false)),
  });

  const lookAgain = followChanges(engine, state);
  const comments = createComments(engine, writer), changes = createChanges(engine, lookAgain);
  function read(isReading) {
    engine.setReading(isReading);
    lookAgain();
  }
  const mail = createMail(engine, lookAgain);
  const draw = drawMenu(engine, createInk(engine, state, pens.kept, pens.keep));
  /** While somebody only reads, looks at the letter of one person or draws, the row has nothing else. */
  const whileWriting = (group) => group.map((tool) => ({ ...tool, isShown: ({ lock, ink }) => lock !== 'reading' && lock !== 'letter' && !ink }));
  const lists = [{ icon: 'list', ...list('bullets', 0) }, { icon: 'list-numbers', ...list('numbers', 1) }];

  return {
    state,
    menus: [
      ...drawingMenus(engine, drawing, { choosePicture, keepPicture, place: placeInText(engine, drawing), numbers: numbersInTable }),
      { id: 'table', isShown: (now) => now.inTable, groups: tableGroups(engine, table, text) },
      fileMenu(engine, 'word', file),
      { id: 'home', groups: [clipboardGroup(engine, copying), font, paragraphGroup(engine, text, lists), stylesGroup(engine), editingGroup(engine, search)] },
      { id: 'insert', groups: [pagesGroup(engine), tablesGroup(engine), picturesGroup(engine, addPicture), linksGroup(engine), headersGroup(engine), textGroup(engine), signsGroup(engine)] },
      { id: 'draw', groups: draw.groups },
      { id: 'design', groups: [themeGroup(engine), backgroundGroup(engine, choosePicture)] },
      { id: 'layout', groups: layoutGroups(engine) },
      { id: 'references', groups: [contentsGroup(engine), notesGroup(engine), captionsGroup(engine), crossReferencesGroup(engine)] },
      { id: 'mailings', groups: mailingGroups(engine, mail, post) },
      { id: 'review', groups: [...comments.groups, ...changes.groups, comparingGroup(compare), proofingGroup(engine), protectionGroup(engine)] },
      { id: 'view', groups: viewGroups(engine, { paper, showPage, read }) },
    ],
    /** For the popup: the page for a comment on what is chosen or for the one at the caret, and that of the change at the caret. */
    pages: { comment: comments.pageHere, change: changes.pageHere },
    groups: [
      [{ id: 'write', icon: 'pencil', wide: true, needs: 'nothing', isShown: ({ lock }) => lock === 'reading', run: () => read(false) }],
      ...letterTools(mail),
      ...draw.row,
      [page, { id: 'search', icon: 'search', needs: 'nothing', run: search }],
      ...[
        [{ id: 'style', text: (now) => styles.find(({ isOn }) => isOn(now))?.text() ?? (now.style ? styleName(now.style) : '–'), choices: styles }],
        [text.bold, text.italic, text.underline],
        [text.size, text.colour],
        lists,
        [
          text.align,
          { id: 'outdent', icon: 'indent-decrease', run: () => api.DecreaseIndent() },
          { id: 'indent', icon: 'indent-increase', run: () => api.IncreaseIndent() },
        ],
        [{ id: 'picture', icon: 'photo', run: () => addPicture() }, tableTool(engine)],
      ].map(whileWriting),
    ],
  };
}
