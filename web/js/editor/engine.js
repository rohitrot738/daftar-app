// The ONLYOFFICE engine behind a small interface: open bytes, get bytes, copy, paste, pictures.
// The toolbar uses the engine's own `api` for everything that is only a call.
import { MEDIA_TYPES } from '../converter/media-types.js';
import { ConvertError } from '../converter/error.js';
import { TYPES } from '../files.js';
import { engineTexts, getLanguage } from '../strings.js';

const ROOT = new URL('../../', import.meta.url).pathname;
const MIME = { ...MEDIA_TYPES, png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };
const ENGLISH_INDIA = 16393; // the day first in a date, and lakhs
const LIST_COLOURS = { 'background-toolbar': '#e6eaee', 'border-toolbar': '#eeeeee', 'border-preview-select': '#17233f', 'text-normal': '#17233f' }; // --ink and the panel's
// Where drawings are moved, in the order of the engine's numbers. Those of a sheet are not the same.
const SIDES = ['left', 'right', 'top', 'bottom', 'centre', 'middle'], SIDES_IN_SHEETS = ['left', 'right', 'bottom', 'top', 'centre', 'middle'];
const EMPTY_BOX = { picture: 0, chart: 2, table: 3, smartArt: 6 }; // AscCommon.PlaceholderButtonType

/**
 * Loads one editor into `holder`. A page holds one editor for its whole life.
 * @param {{type: 'word'|'cell'|'slide', holder: HTMLElement, formulaInput?: HTMLTextAreaElement}} options
 *   formulaInput: where a sheet shows the content of the chosen cell
 */
export async function createEngine({ type, holder, formulaInput }) {
  const view = document.createElement('div');
  view.id = 'editor_sdk'; // the engine looks for this id
  view.style.cssText = 'position: relative; isolation: isolate; width: 100%; height: 100%; overflow: hidden'; // isolated: its layers stay below ours
  holder.append(view);
  await load(type);

  const { Asc, Daftar } = window;
  const Api = type === 'cell' ? Asc.spreadsheet_api : Asc.asc_docs_api;
  // The name of a table is written in formulas, beside words like SUM.
  const api = new Api({ 'id-view': view.id, 'id-input': formulaInput?.id, mobile: true, translate: { ...engineTexts[getLanguage()], ...(type === 'cell' && { Table: 'Table' }) } });
  let showPage; // see onPageNeeded
  const onPage = (action) => {
    if (type === 'word' && Daftar.isPhoneView()) showPage();
    return action();
  };
  /** A menu that was closed just now has left more room for the sheet: a new drawing comes in the middle of that. */
  const fitSheet = () => { if (type === 'cell') Daftar.resize(api); };
  const alignTo = (toSlide) => Asc.c_oAscObjectsAlignType[toSlide ? 'Slide' : 'Selected'];
  const chosenObjects = () => (type === 'cell' ? api.asc_getGraphicObjectProps() : type === 'slide' ? Daftar.chosenDrawings(api) : api.getSelectedElements());
  /** Not what only PowerPoint does, like a macro, and no slide that is gone. */
  const canFollow = (link) => Boolean(link) && (!link.startsWith('ppaction:') || /jump=(next|previous|first|last)slide$/.test(link) || Daftar.slideOfLink(api, link) >= 0);
  function linkHere() {
    if (type === 'cell') {
      const link = api.asc_getCellInfo().asc_getHyperlink();
      return link && (link.asc_getHyperlinkUrl() || `#${link.asc_getLocation()}`);
    }
    const link = api.getSelectedElements().find((one) => one.get_ObjectType() === Asc.c_oAscTypeSelectElement.Hyperlink)?.get_ObjectValue();
    if (!link) return null;
    if (type === 'slide') return canFollow(link.get_Value()) ? link.get_Value() : null;
    const place = Daftar.placeOf(api, link);
    return place ? `#${place.bookmark}` : link.get_Value() || null;
  }
  const user = new Asc.asc_CUserInfo();
  let hasLook = false, short = '';
  /** Who writes comments and makes changes. */
  function setWriter(name) {
    user.put_Id(name); // so does Word when nobody has signed in
    user.put_FullName(name);
    short = initialsOf(name);
  }
  const on = (event, fn) => api.asc_registerCallback(event, (...values) => { fn(...values); }); // it never calls an async function
  let onCells = null; // told of the cells that are chosen for something else than to change them
  if (type === 'cell') {
    api.asc_setLocale(ENGLISH_INDIA);
    on('asc_onSelectionRangeChanged', (cells) => onCells?.(cells));
  }
  if (type === 'slide') api.asc_setSkin({ type: 'light', ...LIST_COLOURS });
  Daftar.setPlaceholderButtons(Object.values(EMPTY_BOX));

  const blobs = (media) => Object.fromEntries(Object.entries(media).map(([name, data]) => [name, new Blob([data], { type: MIME[name.split('.').pop().toLowerCase()] ?? '' })]));

  /** @param {Uint8Array} bin  @param {Record<string, Uint8Array>} media */
  async function open(bin, media) {
    Daftar.setDocument(bin, blobs(media));
    const info = new Asc.asc_CDocInfo();
    info.put_Id('file');
    info.put_Url('_offline_');
    info.put_Title(`file.${TYPES[type].ext}`);
    info.put_Format(TYPES[type].ext);
    info.put_UserInfo(user);

    const stopped = new AbortController();
    try {
      await new Promise((ready, reject) => {
        const fail = (reason) => reject(new Error(`the engine can't open this: ${reason}`));
        window.addEventListener('error', (event) => fail(event.message), { signal: stopped.signal });
        on('asc_onError', (code, level) => level === Asc.c_oAscError.Level.Critical && fail(code));
        on('asc_onDocumentContentReady', ready);
        on('asc_onGetEditorPermissions', () => { api.asc_setViewMode(false); api.asc_LoadDocument(); });
        api.asc_setDocInfo(info);
        api.asc_getEditorPermissions();
      });
    } finally {
      stopped.abort();
    }

    if (type === 'word') { api.asc_showComments(true); api.zoomFitToWidth(); }
    if (type === 'slide') { hasFile = true; showSlides(listPlace); api.zoomFitToPage(); }
    if (type === 'cell') bringKeyboard();
    new ResizeObserver(() => Daftar.resize(api)).observe(holder);
  }

  let listPlace = null, hasFile = false;
  function showSlides(where) {
    listPlace = where;
    if (hasFile) Daftar.showSlides(api, where);
  }

  /** When a cell opens, the keyboard comes and writes into it, unless the line above the cells has the keyboard already. */
  function bringKeyboard() {
    const { editStart, editInCell, editEnd } = Asc.c_oAscCellEditorState;
    let isOpen = false;
    holder.addEventListener('mousedown', (event) => event.preventDefault()); // else a tap in the open cell takes it away
    on('asc_onEditCell', (step) => {
      isOpen = step !== editEnd;
      if (step === editStart && document.activeElement !== formulaInput) Daftar.showKeyboard();
      if (step === editInCell) setTimeout(() => isOpen && Daftar.showKeyboard()); // a tap in the cell, or the end is next
    });
  }

  return {
    api,
    /** The engine's constants and classes. */
    Asc,
    on,
    open,
    /** The document in the engine's own format, for the converter and for backups. */
    bytes: () => Daftar.getDocument(api),
    /** The document for a program that can't have charts, with a png of each. @returns {Promise<{bin: Uint8Array, charts: {name, title, picture: Uint8Array}[]}>} name: that of the drawing in it */
    async plainer() {
      const { written, charts } = Daftar.withChartPictures(api, () => Daftar.getDocument(api));
      return { bin: written, charts: await Promise.all(charts.map(async (chart) => ({ ...chart, picture: new Uint8Array(await (await fetch(chart.picture)).arrayBuffer()) }))) };
    },
    /** The pages as they are printed, as drawing commands of which the converter makes a PDF. @param {string} name  of the file, which a sheet can have on its pages @returns {Uint8Array} */
    pages(name) {
      try {
        return Daftar.getPages(api, name);
      } catch (error) {
        throw error.code ? new ConvertError(error.code) : error; // 'tooLong'
      }
    },
    /** The names of the font files that toPdf() of the converter needs. */
    fonts: () => Daftar.getFonts(),
    /** All its pictures. @returns {Promise<Record<string, Uint8Array>>} */
    media: async () => Object.fromEntries(await Promise.all(Object.entries(Daftar.getMedia())
      .map(async ([name, blob]) => [name, new Uint8Array(await blob.arrayBuffer())]))),
    /** Finishes the word that the keyboard still has open. */
    finishWord: () => Daftar.finishWord(),
    /** Finishes the open word and the open cell. @returns {boolean} false: the formula has a mistake and stays open */
    finishTyping() {
      Daftar.finishWord();
      if (type !== 'cell') return true;
      if (!api.asc_closeCellEditor(false)) return false;
      document.activeElement.blur(); // with the keyboard still there the next letter would replace what is in the cell
      return true;
    },
    /** Sheets only: leaves the open cell as it was before. */
    cancelTyping() {
      Daftar.finishWord();
      api.asc_closeCellEditor(true);
      document.activeElement.blur();
    },

    isModified: () => Daftar.isModified(),
    /** Call at the moment the bytes are taken; what changes after that is unsaved again. */
    markSaved: () => Daftar.markSaved(api),
    markUnsaved: () => Daftar.markUnsaved(api),
    undo() {
      Daftar.finishWord();
      type === 'cell' ? api.asc_Undo() : api.Undo();
    },
    redo() {
      Daftar.finishWord();
      type === 'cell' ? api.asc_Redo() : api.Redo();
    },
    /** fn({undo, redo}) hears whether there is something to undo and to redo, whenever that changes. */
    onHistory(fn) {
      const can = { undo: false, redo: false }, suffix = type === 'cell' ? 'Changed' : '';
      on(`asc_onCanUndo${suffix}`, (undo) => fn(Object.assign(can, { undo })));
      on(`asc_onCanRedo${suffix}`, (redo) => fn(Object.assign(can, { redo })));
    },
    /** fn(modified) runs after every change. */
    onChange: (fn) => on('asc_onDocumentModifiedChanged', () => fn(Daftar.isModified())),

    /**
     * What is chosen, for clip.js. page: the html for other apps. pictures: by their address in the html
     * @returns {{text: string, html: string, page: string, pictures: Record<string, Blob>}|null}
     */
    copy: (cut) => Daftar.copy(api, cut),
    /** @returns {Promise<number>|null} how many pictures are missing. null: the engine is busy, and nothing is pasted */
    paste: (text, html, pictures) => Daftar.paste(api, text, html, pictures),
    /**
     * Sheets only: pastes a part of what was copied, or calculates with it.
     * @param {{what: number, count?: number, isTurned?: boolean, skipsEmpty?: boolean}} way  what: from c_oSpecialPasteProps. count: from c_oSpecialPasteOperation
     */
    pasteAs: ({ what, count = 0, isTurned = false, skipsEmpty = false }, text, html, pictures) => Daftar.pasteAs(api, { what, count, isTurned, skipsEmpty }, text, html, pictures),
    /** Whether the cells that were copied last are still the same, so that others can show what is in them. */
    canLink: () => Daftar.canLink(api),
    pasteLinks: () => Daftar.pasteLinks(api),
    /** The lines of the chosen cells by their sides, see sheet-cells.js. */
    linesHere: () => Daftar.linesHere(api),
    eraseLines: (sides) => Daftar.eraseLines(api, sides),
    /** The styles for cells: {name, id, back, colour, bold, italic, underline, lines}, see sheet-looks.js of the engine. */
    cellStyles: () => Daftar.cellStyles(api),
    /** The names of the designs for tables. */
    sheetTableStyles: () => Daftar.sheetTableStyles(api),
    /** The address of a little picture of one of them. */
    sheetTablePicture: (name) => Daftar.sheetTablePicture(api, name),
    /** All about the table with the chosen cell, or null: see sheet-looks.js of the engine. */
    sheetTable: () => Daftar.sheetTable(api),
    /** Puts a row or a column beside the chosen cells of the table. @param {'above'|'below'|'left'|'right'} side */
    addToTable: (side) => Daftar.addToTable(api, side),
    /** @param {number} number  of SUBTOTAL, for the chosen column. 0: nothing */
    setTotal: (number) => Daftar.setTotal(api, number),
    /** The rules of the sheet for looks that depend on what is in the cells, the ones that win first: see sheet-rules.js of the engine. */
    rules: () => Daftar.rules(api),
    /** {cells, first}: the chosen cells, and the one of them for which formulas are written. */
    ruleCells: () => Daftar.ruleCells(api),
    /** {pictures, sets}: the addresses of all signs, and which of them belong together. */
    ruleSigns: () => Daftar.ruleSigns(api),
    /** {bars, scales}, as Excel offers them. */
    rulePresets: () => Daftar.rulePresets(),
    /** Changes the rule with this id, or makes a new one for the chosen cells. @returns {string|null} a word for what is wrong with it */
    putRule: (rule) => Daftar.putRule(api, rule),
    /** @param {'bar'|'scale'|'signs'} kind  @param {number} number  which of those that Excel offers */
    putRulePreset: (kind, number) => Daftar.putRulePreset(api, kind, number),
    /** @param {string[]} ids  all rules of the sheet in their new order */
    orderRules: (ids) => Daftar.orderRules(api, ids),
    /** The rule is about the chosen cells from now on. */
    moveRule: (id) => Daftar.moveRule(api, id),
    removeRule: (id) => Daftar.removeRule(api, id),
    /** @param {'cells'|'table'|'sheet'} where */
    clearRules: (where) => Daftar.clearRules(api, where),
    /** Are there hidden rows or columns among the chosen cells or right beside them? Those that a filter hides do not count. @param {'rows'|'columns'} what */
    hasHidden: (what) => Daftar.hasHidden(api, what),
    showHidden: (what) => Daftar.showHidden(api, what),
    /** As many new rows below the chosen ones, or columns to the right of them. */
    addBehind: (what) => Daftar.addBehind(api, what),
    /** The number that a sheet keeps for a day like '2024-01-31', or null. */
    dayNumber: (day) => Daftar.dayNumber(api, day),
    needsLastNumber: (goesDown) => Daftar.needsLastNumber(api, goesDown),
    /** @param {object} [place] the empty slide box to fill, from onEmptyBox */
    addPicture: (blob, place) => Daftar.addPicture(api, blob, place),
    /** @param {(kind: 'picture'|'chart'|'table'|'smartArt', place: object) => void} fn a button in an empty slide box was tapped, or in the place that a SmartArt keeps for a picture */
    onEmptyBox(fn) {
      const register = () => {
        for (const [kind, button] of Object.entries(EMPTY_BOX)) api.asc_registerPlaceholderCallback(button, (place) => fn(kind, place));
      };
      if (hasFile) register();
      else on('asc_onDocumentContentReady', register); // only then is there something that keeps them
    },
    /** Documents only. true: letters in a size that can be read, and lines that end at the edge of the screen. false: the page as it is printed. */
    setPhoneView: (on) => Daftar.setPhoneView(api, on),
    /** Presentations only. @param {'below'|'beside'|null} where the list of the slides is, seen from the open one */
    showSlides,
    /**
     * Chooses a place with this text.
     * @param {{matchCase: boolean, whole: boolean, replace: boolean}} options  whole: whole words, or whole cells. replace: is it going to be replaced? A sheet looks into its formulas then
     * @param {1|-1|0} where  the next one, the one before, or the one that is chosen now if it still fits, else the next
     * @returns {number} how many there are
     */
    find: (text, options, where) => Daftar.find(api, text, options, where, () => showPage()),
    /** fn has to leave the phone view, because the next place that find() chooses is in a header. */
    onPageNeeded(fn) { showPage = fn; },
    /** Runs an action that needs the page as it is printed: a shape has a place on it, and a header is not seen in the phone view of a document. */
    onPage,
    /** The outline of a shape as the path of an svg, in a box of this size. */
    shapePath: (preset, width, height) => Daftar.shapePath(preset, width, height),
    /** The same for a form that letters can have, see textForms(). */
    textFormPath: (form, width, height) => Daftar.textFormPath(form, width, height),
    textForms: () => Daftar.textForms(),
    /** The patterns for a fill, by the engine's numbers, and the address of a little picture of one. */
    patterns: () => Daftar.patterns(),
    patternPicture: (pattern, colour, back) => Daftar.patternPicture(pattern, colour, back),
    /** The pictures, shapes and charts in the text, on the sheet or on the slide where the person is: {id, kind, title, text, floats, isChosen}. */
    drawings: () => Daftar.drawings(api),
    nameDrawing: (name) => onPage(() => Daftar.nameDrawing(api, name)),
    /** Shows those that are chosen, or hides them. */
    showDrawings: (areSeen) => onPage(() => Daftar.showDrawings(api, areSeen)),
    chooseDrawings: (ids) => Daftar.chooseDrawings(api, ids),
    /** What the caret is in, and what is chosen beside the text or the cells, as the engine's own objects. */
    chosenObjects,
    /** fn(objects) runs whenever that is something else, or has changed. In a sheet it is empty while cells are chosen. */
    onChosen: (fn) => on(type === 'cell' ? 'asc_onSelectionChanged' : 'asc_onFocusObject', () => fn(chosenObjects())),
    /** @param {object} props  one of the engine's asc_CImgProperty, with what is to be another way */
    changeDrawings: (props) => (type === 'cell' ? api.asc_setGraphicObjectProps(props) : type === 'slide' ? Daftar.changeDrawings(api, props) : api.ImgApply(props)),
    /**
     * Moves the chosen ones into a line.
     * @param {'left'|'right'|'top'|'bottom'|'centre'|'middle'} side
     * @param {boolean} [toSlide]  to that side of the slide, and not of each other
     */
    alignDrawings: (side, toSlide) => (type === 'cell' ? api.asc_setSelectedDrawingObjectAlign(SIDES_IN_SHEETS.indexOf(side)) : api.put_ShapesAlign(SIDES.indexOf(side), alignTo(toSlide))),
    /** Gives them the same room between each other. @param {boolean} [toSlide]  and to the edges of the slide */
    spreadDrawings(isAcross, toSlide) {
      if (type === 'cell') isAcross ? api.asc_DistributeSelectedDrawingObjectHor() : api.asc_DistributeSelectedDrawingObjectVer();
      else isAcross ? api.DistributeHorizontally(alignTo(toSlide)) : api.DistributeVertically(alignTo(toSlide));
    },
    canGroup: () => (type === 'cell' ? api.asc_canGroupGraphicsObjects() : type === 'slide' ? api.canGroup() : api.CanGroup()),
    /** @param {boolean} together  false: takes the chosen group apart */
    group(together) {
      if (type === 'cell') return together ? api.asc_groupGraphicsObjects() : api.asc_unGroupGraphicsObjects();
      if (type === 'slide') return together ? api.groupShapes() : api.unGroupShapes();
      if (!together) return Daftar.ungroup(api);
      const props = new Asc.asc_CImgProperty();
      props.put_Group(1);
      api.ImgApply(props);
    },
    /** @param {'unite'|'exclude'|'divide'|'intersect'|'subtract'} [how]  without it: in one way or another */
    canMerge: (how) => api.asc_canMergeSelectedShapes(how),
    async mergeShapes(how) {
      await Daftar.readyToMerge();
      onPage(() => api.asc_mergeSelectedShapes(how));
    },
    canUngroup: () => (type === 'cell' ? api.asc_canUnGroupGraphicsObjects() : type === 'slide' ? api.canUnGroup() : Daftar.canUngroup(api)),
    /** Sheets only: a chart of the chosen cells, as wide as the screen at most. @returns {boolean} false: there are no numbers in them */
    addChart(kind) { fitSheet(); return Daftar.addChart(api, kind); },
    hasNumbers: () => Daftar.hasNumbers(api),
    /** Sheets only: pictures of the charts that suit the numbers in the chosen cells, and what puts each on the sheet. @returns {{type: number, picture: string, add: () => void}[]} */
    chartsThatSuit: () => Daftar.chartsThatSuit(api).map(({ add, ...chart }) => ({ ...chart, add() { fitSheet(); add(); } })),
    /** Adds letters with a look of their own. @param {number} number  which of asc_getTextArtPreviews() */
    addWordArt: (number) => onPage(() => { fitSheet(); type === 'cell' ? Daftar.addWordArt(api, number) : api.AddTextArt(number); }),
    /** All about the chosen chart in plain values, or null: see chart-look.js of the engine. */
    chart: () => Daftar.chart(api),
    /** @param {object} change  what is to be another way, with the names of chart(). All of it is one step to undo */
    changeChart: (change) => Daftar.changeChart(api, change),
    /** @returns {boolean} whether its numbers can be shown as such a chart */
    changeChartType: (type) => Daftar.changeChartType(api, type),
    /** Pictures of the looks for this kind of chart. The first one is look number 1. */
    chartStyles: () => api.asc_getChartPreviews(Daftar.chart(api).type).map((style) => style.asc_getImage()),
    changeChartStyle: (number) => Daftar.changeChartStyle(api, number),
    /** Sets of colours from the theme of the file. @returns {string[][]} */
    chartPalettes: () => Daftar.chartPalettes(api),
    paintChart: (palette) => Daftar.paintChart(api, palette),
    /** The fill and the line of a part of the chart, as the engine describes those of a shape. @param {string} name  like 'area' or 'series:0', see partOf() in chart-look.js */
    chartPart: (name) => Daftar.chartPart(api, name),
    changeChartPart: (name, change) => Daftar.changeChartPart(api, name, change),
    /** The table that the chart is made of, or null if this app cannot change it. */
    chartData: () => Daftar.chartData(api),
    /** @param {string} what  see DO in chart-data.js  @returns {boolean} false: that cannot be */
    changeChartData: (what, value) => Daftar.changeChartData(api, what, value),
    /**
     * SmartArt. All about it, and what the words mean, is in smart-art.js of the engine. smartArt(): the chosen one, or the one with the chosen part, or null.
     * An entry of its list is meant by its id
     */
    inSmartArt: () => Daftar.inSmartArt(api),
    smartArt: () => Daftar.smartArt(api),
    /** The address of a small picture of this form. @param {number} type  of c_oAscSmartArtTypes  @returns {Promise<string>} */
    async smartPicture(type) {
      await Daftar.readyForSmartArt(api);
      return Daftar.smartPicture(api, type);
    },
    /** @param {object} [box]  the empty box on a slide to fill, from onEmptyBox */
    async addSmartArt(type, box) {
      await Daftar.readyForSmartArt(api, type);
      fitSheet();
      Daftar.addSmartArt(api, type, box);
    },
    canChangeForm: (type) => Daftar.canChangeForm(type),
    async changeSmartForm(type) {
      await Daftar.readyForSmartArt(api, type);
      Daftar.changeSmartForm(api, type);
    },
    canChangeSmartList: (step, id) => Daftar.canChangeSmartList(api, step, id),
    /** @returns {string|undefined} the entry to go on with */
    changeSmartList: (step, id) => Daftar.changeSmartList(api, step, id),
    setSmartText: (id, text) => Daftar.setSmartText(api, id, text),
    smartColourChoices: () => Daftar.smartColourChoices(api),
    setSmartColours: (name) => Daftar.setSmartColours(api, name),
    setSmartReversed: (isReversed) => Daftar.setSmartReversed(api, isReversed),
    setSmartBranches: (id, way) => Daftar.setSmartBranches(api, id, way),
    /** What is chosen, as the address of a PNG. */
    drawingAsPicture: () => Daftar.drawingAsPicture(api),
    /** Takes a picture into the file, where nothing shows it yet. @param {Blob} blob  @returns {string} its address */
    pictureAddress: (blob) => Daftar.pictureAddress(blob),
    /** Sound or a video for the open slide. @param {object} media see chooseMedia() in media.js @returns {Promise<void>} */
    addMedia: ({ picture, film, ending, isVideo, width, height }) => Daftar.addMedia(api, picture, film, ending, isVideo, width, height),
    /** The sound or video that is chosen, or null. @returns {{isVideo: boolean, film: Blob, ending: string}|null} */
    chosenMedia: () => Daftar.chosenMedia?.(api) ?? null,
    /** From now on fn(command, what) runs when some of it shall play or stop in the show. See engine/addon/slide-media.js */
    playMedia: (fn) => Daftar.playMedia(api, fn),
    /** @returns {object|null} the same `what` for one of them as it is now */
    mediaInShow: (id) => Daftar.mediaInShow(api, id),
    leaveHeader: () => Daftar.leaveHeader(api),
    /** Adds a shape in the middle of what is seen of the page or the sheet. */
    addShape: (preset) => onPage(() => { fitSheet(); Daftar.addShape(api, preset); }),
    /**
     * Documents only. The finger draws from now on, and two of them move the page.
     * @param {'pen'|'eraser'|'lasso'|'free'|'corners'|'curve'|'tablePen'|'tableEraser'} mode  free, corners, curve: a shape by hand, in one go or from tap to tap
     * @param {{pen: {colour: number[], width: number, faint: number, isFlat: boolean}, isStraight: boolean, shapeOf: Function|null, onlyPen: boolean,
     *   mayDot: () => boolean, done: (ids: string[]) => void}} options  shapeOf: what a stroke was meant to be, see ink-shapes.js. onlyPen: a finger moves the
     *   page, only a pen draws. mayDot: does a tap make a dot now? done: gets what the lasso has gone around, or the shape by hand
     */
    startInk: (mode, options) => Daftar.startInk(api, mode, options),
    stopInk: () => Daftar.stopInk(api),
    /** The mode that is on now, or null. */
    inkMode: () => Daftar.inkMode?.(api) ?? null,
    hasInk: () => Daftar.hasInk(api),
    removeInk: () => Daftar.removeInk(api),
    hasChosenInk: () => Daftar.hasChosenInk(api),
    /** @returns {number} how many of the chosen strokes were like a shape, and are one now */
    inkToShapes: (shapeOf) => Daftar.inkToShapes(api, shapeOf),
    /** Where a link of the document leads within it: {bookmark, text}, or null for an address. */
    placeOf: (link) => Daftar.placeOf(api, link),
    /** Where the link at the caret or of what is chosen leads: an address, or a place in the file. Null: there is none. @returns {string|null} */
    linkHere,
    /** Sheets only: pivot tables. All about them, and what the words mean, is in sheet-pivot.js of the engine. A field is meant by its number in the list. */
    pivot: () => Daftar.pivot(api),
    pivotCells: () => Daftar.pivotCells(api),
    pivotProblem: (cells, place) => Daftar.pivotProblem(api, cells, place),
    addPivot(cells, place) { fitSheet(); Daftar.addPivot(api, cells, place); },
    pivotItems: (field) => Daftar.pivotItems(api, field),
    pivotField: (field) => Daftar.pivotField(api, field),
    putPivotField: (field, area) => Daftar.putPivotField(api, field, area),
    movePivotField: (from, place, to) => Daftar.movePivotField(api, from, place, to),
    shiftPivotField: (area, from, to) => Daftar.shiftPivotField(api, area, from, to),
    removePivotField: (area, place) => Daftar.removePivotField(api, area, place),
    togglePivotField: (field, isIn) => Daftar.togglePivotField(api, field, isIn),
    changePivotValue: (place, wanted) => Daftar.changePivotValue(api, place, wanted),
    changePivotField: (field, wanted) => Daftar.changePivotField(api, field, wanted),
    changePivot: (wanted) => Daftar.changePivot(api, wanted),
    changePivotLook: (wanted) => Daftar.changePivotLook(api, wanted),
    refreshPivot: (isAll) => Daftar.refreshPivot(api, isAll),
    sortPivot: (field, way, value) => Daftar.sortPivot(api, field, way, value),
    openPivotField: (field, isOpen) => Daftar.openPivotField(api, field, isOpen),
    openPivotItem: () => Daftar.openPivotItem(api),
    choosePivot: () => Daftar.choosePivot(api),
    emptyPivot: () => Daftar.emptyPivot(api),
    removePivot: () => Daftar.removePivot(api),
    /** Sheets only: the filter of one column. All about it is in sheet-filter.js of the engine. */
    takeFilter: (options) => Daftar.takeFilter(api, options),
    filterPivot: (field) => Daftar.filterPivot(api, field),
    filter: () => Daftar.filter(api),
    setFilter: (wanted) => Daftar.setFilter(api, wanted),
    sortFiltered: (way) => Daftar.sortFiltered(api, way),
    /** {isApplied, all, left} of the filter at the chosen cell, or null. takeFilterHere(): filter() is about its column from now on */
    filterHere: () => Daftar.filterHere(api),
    takeFilterHere: () => Daftar.takeFilterHere(api),
    toggleFilterButtons: () => Daftar.toggleFilterButtons(api),
    filterAgain: () => Daftar.filterAgain(api),
    /** Sheets only: rows in order, doubles, columns out of texts. What goes in and comes out is in sheet-data.js of the engine. */
    /**
     * What may be written in the chosen cells: {kind, is, first, second, items, hasArrow, mayBeEmpty, hint, refusal, state, others}, see sheet-checks.js of the engine.
     * first, second: a number, a day like '2026-01-31', a time like '09:30' or a formula with =. items: the words of a list, null when they come from cells (then first says which)
     */
    checkHere: () => Daftar.checkHere(api),
    /** @param {boolean} isEverywhere  also in the other cells with the rule that the chosen ones have now @returns {string|null} a word for what is wrong with it */
    setCheck: (wanted, isEverywhere) => Daftar.setCheck(api, wanted, isEverywhere),
    removeCheck: () => Daftar.removeCheck(api),
    /** The same about the rule that came with an error. */
    brokenRule: (rule) => Daftar.brokenRule(api, rule),
    /** Finishes the open cell although what is typed breaks its rule. */
    keepTyped() {
      Daftar.finishWord();
      Daftar.keepTyped(api);
      document.activeElement.blur();
    },
    /** The words that the chosen cell offers, and one of them for it. */
    valuesHere: () => Daftar.valuesHere(api),
    putValue: (number) => Daftar.putValue(api, number),
    /** Cells of the open sheet with something that breaks their rule: [{cell, text}] */
    wrongCells: () => Daftar.wrongCells(api),
    groupsHere: () => Daftar.groupsHere(api),
    groupLines: (isRows, isUngrouping) => Daftar.groupLines(api, isRows, isUngrouping),
    foldLines: (isRows, isFolding) => Daftar.foldLines(api, isRows, isFolding),
    showLevel: (isRows, level) => Daftar.showLevel(api, isRows, level),
    setSumsPlace: (isRows, isAfter) => Daftar.setSumsPlace(api, isRows, isAfter),
    clearGroups: () => Daftar.clearGroups(api),
    sumsPlan: (isWide) => Daftar.sumsPlan(api, isWide),
    areTogether: (wanted, place) => Daftar.areTogether(api, wanted, place),
    makeSums: (wanted) => Daftar.makeSums(api, wanted),
    removeSums: (wanted) => Daftar.removeSums(api, wanted),
    listPlan: (isWide) => Daftar.listPlan(api, isWide),
    coloursIn: (wanted, place) => Daftar.coloursIn(api, wanted, place),
    sortCells: (wanted) => Daftar.sort(api, wanted),
    sortQuickly: (isDown, isWide) => Daftar.sortQuickly(api, isDown, isWide),
    removeDoubles: (wanted) => Daftar.removeDoubles(api, wanted),
    columnTexts: () => Daftar.columnTexts(api),
    inTheWay: (cell, rows, columns, own) => Daftar.inTheWay(api, cell, rows, columns, own),
    putRows: (cell, rows) => Daftar.putRows(api, cell, rows),
    shownNumber: (value, code) => Daftar.shownNumber(value, code),
    pivotGroup: (field) => Daftar.pivotGroup(api, field),
    groupPivot: (field, wanted) => Daftar.groupPivot(api, field, wanted),
    ungroupPivot: (field, items) => Daftar.ungroupPivot(api, field, items),
    /** Sheets only: slicers. All about the chosen ones is in sheet-slicer.js of the engine. slicerFields: what there can be one for at the chosen cell, or null */
    slicerFields: () => api.asc_beforeInsertSlicer(),
    addSlicers(fields) { fitSheet(); Daftar.addSlicers(api, fields); },
    slicer: () => Daftar.slicer(api),
    changeSlicers: (wanted) => Daftar.changeSlicers(api, wanted),
    hasSlicer: (name) => Daftar.hasSlicer(api, name),
    showInSlicer: (numbers) => Daftar.showInSlicer(api, numbers),
    ruleWithSlicer: (number, isRuled) => Daftar.ruleWithSlicer(api, number, isRuled),
    slicerDesigns: () => Daftar.slicerDesigns(api),
    pivotDesigns: () => Daftar.pivotDesigns(api),
    pivotPicture: (name) => Daftar.pivotPicture(api, name),
    /** Sheets only: little charts in single cells. All about them, and what the words for `problem` mean, is in sheet-sparklines.js of the engine. */
    sparklines: () => Daftar.sparklines(api),
    sparklinesFor: () => Daftar.sparklinesFor(api),
    sparklineProblem: (numbers, place) => Daftar.sparklineProblem(api, numbers, place),
    addSparklines: (kind, numbers, place) => Daftar.addSparklines(api, kind, numbers, place),
    changeSparklines: (change) => Daftar.changeSparklines(api, change),
    /** @returns {string|null} what is wrong with these cells */
    moveSparklines: (numbers, places) => Daftar.moveSparklines(api, numbers, places),
    moveSparkline: (numbers) => Daftar.moveSparkline(api, numbers),
    removeSparklines: (isAll) => Daftar.removeSparklines(api, isAll),
    joinSparklines: () => Daftar.joinSparklines(api),
    splitSparklines: () => Daftar.splitSparklines(api),
    sparklineDesigns: () => Daftar.sparklineDesigns(api),
    /** Sheets only: the cells that the chosen chart shows, and changes to them: see sheet-chart.js of the engine. */
    chartSource: () => Daftar.chartSource(api),
    chartRowNames: () => Daftar.chartRowNames(api),
    /** @returns {number} a code of Asc.c_oAscError.ID */
    changeChartSource: (series, what, value) => Daftar.changeChartSource(api, series, what, value),
    /** Sheets only: the pages on which they are printed. What the words mean is in sheet-pages.js of the engine. isAll: for all sheets, not only the open one */
    sheetPages: () => Daftar.sheetPages(api),
    changeSheetPages: (change, isAll) => Daftar.changeSheetPages(api, change, isAll),
    /** Sheets only: how the open one is seen, and what stays in place when it is moved. What the words mean is in sheet-view.js of the engine. hidden: px of it that the menu covers for now */
    sheetView: (hidden) => Daftar.sheetView(api, hidden),
    changeSheetView: (change) => Daftar.changeSheetView(api, change),
    freeze: (columns, rows) => Daftar.freeze(api, columns, rows),
    zoomToChosen() { fitSheet(); Daftar.zoomToChosen(api); },
    /** The names of the chosen cells, like 'B2:C4, E1'. */
    chosenCells: () => Daftar.chosenCells(api),
    /** @returns {boolean} false: there are no such cells. The same for setPrintTitles() */
    setPrintArea: (cells) => Daftar.setPrintArea(api, cells),
    addPrintArea: () => Daftar.addPrintArea(api),
    setPrintTitles: (rows, columns) => Daftar.setPrintTitles(api, rows, columns),
    addPageBreak: () => Daftar.addPageBreak(api),
    removePageBreak: () => Daftar.removePageBreak(api),
    removeAllPageBreaks: () => Daftar.removeAllPageBreaks(api),
    pageWords: () => Daftar.pageWords(api),
    setPageWords: (change, isAll) => Daftar.setPageWords(api, change, isAll),
    addPagePicture: (pages, side, place, picture, height, change, isAll) => Daftar.addPagePicture(api, pages, side, place, picture, height, change, isAll),
    sizePagePicture: (pages, side, place, height, isAll) => Daftar.sizePagePicture(api, pages, side, place, height, isAll),
    /** Sheets only: the finger chooses cells for something else now. @param {(cells: string) => void} chosen  comes with each choice */
    startChoosing(cells, chosen) {
      onCells = null;
      Daftar.startChoosing(api, Daftar.fullCells(api, cells));
      onCells = chosen;
    },
    endChoosing() {
      onCells = null;
      Daftar.endChoosing(api);
    },
    /** Sheets only: all about the link of the chosen cell or shape, and what could become one: see sheet-links.js of the engine. */
    linkInSheet: () => Daftar.linkInSheet(api),
    putLink: (link) => Daftar.putLink(api, link),
    /** Is this the address of cells, like B2 or A1:C3? */
    areCells: (text) => Daftar.areCells(text),
    /** The names that somebody has given to cells. */
    namesOfCells: () => Daftar.namesOfCells(api),
    /** Sheets only: can this text without = be a part of a formula? A word that nobody has given to cells can't. What the other ones give is in sheet-formulas.js of the engine. */
    isExpression: (text) => Daftar.isExpression(api, text),
    /** The formula of the chosen cell, or what else is in it. */
    formulaHere: () => api.asc_getCellInfo().asc_getText() ?? '',
    /** What the chosen cell would show with this formula: {text, isError}, or null if that is not complete. */
    resultOf: (formula) => Daftar.resultOf(api, formula),
    putFormula: (formula) => Daftar.putFormula(api, formula),
    /** Opens the chosen cell with this text. */
    beginCell: (text) => Daftar.beginCell(api, text),
    /** Sheets only: tries numbers in cells, and the question of the solver: see sheet-what-if.js of the engine. */
    cellsFor: (text, most) => Daftar.cellsFor(api, text, most),
    trial: (changing, seen) => Daftar.trial(api, changing, seen),
    putNumbers: (changing, numbers) => Daftar.putNumbers(api, changing, numbers),
    solverTask: () => Daftar.solverTask(api),
    keepSolverTask: (task) => Daftar.keepSolverTask(api, task),
    /** Are these cells of this file, as B2:C4 or Sheet1!B2:C4? */
    isCells: (text) => Daftar.fullCells(api, text) !== null,
    /** The same cells with the name of their sheet and with $ signs, or null. */
    fullCells: (text) => Daftar.fullCells(api, text),
    errorCells: () => Daftar.errorCells(api),
    names: () => Daftar.names(api),
    proposedName: () => Daftar.proposedName(api),
    /** @param {object|null} before  one of names(), to be changed. sheet: the index of the only one that knows the name, or null. @returns {string|null} what is wrong */
    putName: (before, name, cells, sheet) => Daftar.putName(api, before, name, cells, sheet),
    removeName: ({ name, sheet }) => Daftar.removeName(api, name, sheet),
    /** Names for the chosen rows and columns, from their edges. @returns {{made: number, kept: number}} */
    namesFrom: (edges) => Daftar.namesFrom(api, edges),
    hasArrows: () => Daftar.hasArrows(api),
    removeArrows: () => Daftar.removeArrows(api),
    watches: () => Daftar.watches(api),
    addWatches: () => Daftar.addWatches(api),
    /** @param {number|null} index  null: all */
    removeWatches: (index) => Daftar.removeWatches(api, index),
    calculation: () => Daftar.calculation(api),
    setByHand: (on) => Daftar.setByHand(api, on),
    /** @param {boolean} isSheet  only the open one */
    calculate: (isSheet) => Daftar.calculate(api, isSheet),
    setRepeats: (wanted) => Daftar.setRepeats(api, wanted),
    /** Goes to the place in the file where this link leads. @returns {string|null} or an address, for another app */
    followLink() {
      if (type === 'cell') return Daftar.followLink(api);
      const to = linkHere();
      if (!/^(#|ppaction:)/.test(to)) return to;
      api.sync_HyperlinkClickCallback(to);
      return null;
    },
    /** Adds an equation that is written like a^2+b^2=c^2 or \frac{a}{b}. */
    addEquation: (text) => Daftar.addEquation(api, text),
    /** Documents only. Runs an action for the pages at the caret, or for all pages of the file, and shows them as they are printed. */
    changePages: (action, isAll) => onPage(() => (isAll ? Daftar.forAllPages(api, action) : action())),
    /** Adds a new line that begins below the pictures beside the text. */
    addLineBelowPictures: () => Daftar.addLineBelowPictures(api),
    /** The colours for the theme of the document or the workbook: {index, name, accents, own, on}. own: the file has brought them. */
    themeColours: () => Daftar.themeColours(api),
    /** The fonts of its theme: {heading, headingHindi, text, textHindi}. */
    themeFonts: () => Daftar.themeFonts(api),
    /** @param {{colours?: number, fonts?: object}} theme  colours: their index. fonts: like those of themeFonts() */
    setTheme: ({ colours = null, fonts = null }) => Daftar.setTheme(api, colours, fonts),
    /** Presentations only. The name of the theme that the open slide has. */
    designName: () => Daftar.designName(api),
    /** Gives the slides the theme of another file. isAll: not only the chosen ones. @param {{bin: Uint8Array, media: Record<string, Uint8Array>}} file @returns {Promise<void>} */
    setDesign: ({ bin, media }, isAll) => Daftar.setDesign(api, bin, blobs(media), isAll),
    /** How the open slide comes: {type, params, duration, onTap, after, sound}, see engine/addon/slide-transitions.js. */
    transition: () => Daftar.transition(api),
    setTransition: ({ type, params, duration }) => Daftar.setTransition(api, type, params, duration),
    setTransitionTime: (duration) => Daftar.setTransitionTime(api, duration),
    /** When the next slide comes. after: ms, or null: not by itself. */
    setTransitionEnd: ({ onTap, after }) => Daftar.setTransitionEnd(api, onTap, after),
    // ---- presentations only: how they are shown, see engine/addon/slide-view.js ----
    /** The texts of all slides but for their titles. @returns {string[]} */
    outline: () => Daftar.outline(api),
    /** @param {number} height  of the notes below the slide, in px, 0 for none */
    showNotes: (height) => Daftar.showNotes(api, height),
    scrollNotes: (by) => Daftar.scrollNotes(api, by),
    isMaster: () => Daftar.isMaster(api),
    /** The masters and their layouts are open in the place of the slides, or not any more. */
    showMaster: (isMaster) => Daftar.showMaster(api, isMaster),
    /** @returns {{name: string, isLayout: boolean, isOpen: boolean, mayGo: boolean}[]} */
    masters: () => Daftar.masters(api),
    /** {hasTitle, hasFooter} of the open layout, or null. */
    layoutHas: () => Daftar.layoutHas(api),
    addPlace: (kind, isUpright) => Daftar.addPlace(api, kind, isUpright),
    /** Lines that help. place: in mm. @returns {{id: string, isUpright: boolean, place: number}[]} */
    guides: () => Daftar.guides(api),
    moveGuide: (id, place) => Daftar.moveGuide(api, id, place),
    // ---- presentations only: sections, see engine/addon/slide-sections.js ----
    /** Slides that are new since they were made are in none, see sectionsNow() in converter/keep.js. */
    sections: () => Daftar.sections(api),
    setSections: (sections) => Daftar.setSections(api, sections),
    openSections: (sections) => Daftar.openSections(api, sections),
    newSectionId: () => Daftar.newSectionId(),
    /** To before that slide, and in the same step the sections become these, if there are any. */
    moveSlides: (places, before, sections) => Daftar.moveSlides(api, places, before, sections),
    removeSlides: (places, sections) => Daftar.removeSlides(api, places, sections),
    // ---- presentations only: the show, see engine/addon/slide-show.js ----
    showSettings: () => Daftar.showSettings(api),
    setShow: (what, value) => Daftar.setShow(api, what, value),
    /** The shows of some slides in an own order. @returns {{id: number, name: string, slides: number[]}[]} slides: their places */
    ownShows: () => Daftar.ownShows(api),
    setOwnShows: (shows) => Daftar.setOwnShows(api, shows),
    openOwnShows: (shows) => Daftar.openOwnShows(api, shows),
    /** @param {string} holder  the id of the element  @param {number|null} from  a place, or null for the first slide  @param {number|null} own  @returns {boolean} false: there is nothing to show */
    startShow: (holder, from, own) => Daftar.startShow(api, holder, from, own),
    fitShow: () => Daftar.fitShow(api),
    /** While the show runs: the places of its slides in their order, one of them to go to, and where the slide is now. */
    showPlaces: () => Daftar.showPlaces(api),
    goInShow: (at) => Daftar.goInShow(api, at),
    slideInShow: () => Daftar.slideInShow(api),
    keepLines: (lines) => Daftar.keepLines(api, lines),
    /** How long each slide stays, in ms, or null when it waits for a finger. */
    slideTimes: () => Daftar.slideTimes(api),
    setSlideTimes: (times) => Daftar.setSlideTimes(api, times),
    removeSlideTimes: () => Daftar.removeSlideTimes(api),
    /** The address of a small picture of a slide. @param {number} width  px */
    slidePicture: (place, width) => Daftar.slidePicture(api, place, width),
    setTransitionSound: (sound) => Daftar.setTransitionSound(api, sound),
    /** Keeps a sound for transitions with the file. @returns {string} its name for setTransitionSound() */
    addTransitionSound: (sound, ending) => Daftar.addTransitionSound(sound, ending),
    transitionSound: (name) => Daftar.getMedia()[name],
    /** @param {(sound: string) => void} fn  in the show, when a slide with a sound begins to come */
    onTransitionSound: (fn) => Daftar.onTransitionSound(api, fn),
    /** The effects of the open slide in their order, see effects() in engine/addon/slide-animations.js. What they are called: see effects.js */
    effects: () => Daftar.effects(api),
    /** @param {number[]} places  in effects() */
    chooseEffects: (places) => Daftar.chooseEffects(api, places),
    /** In the place of the chosen effects, or, if none is chosen, one more for each chosen thing. */
    putEffect: (kind, preset, way) => Daftar.putEffect(api, kind, preset, way),
    /** @param {number[][]} points  see onSlideAt(), from where the thing is */
    putPath: (points) => Daftar.putPath(api, points),
    changeEffects: (what, value) => Daftar.changeEffects(api, what, value),
    setEffectStart: (start) => Daftar.setEffectStart(api, start),
    setEffectTrigger: (id) => Daftar.setEffectTrigger(api, id),
    setByParagraph: (isAlone) => Daftar.setByParagraph(api, isAlone),
    countParagraphs: (id) => Daftar.countParagraphs(api, id),
    removeEffects: () => Daftar.removeEffects(api),
    canMoveEffects: (isEarlier) => Daftar.canMoveEffects(api, isEarlier),
    moveEffects: (isEarlier) => Daftar.moveEffects(api, isEarlier),
    showEffectNumbers: (isShown) => Daftar.showEffectNumbers(api, isShown),
    /** @param {(sound: string) => void} fn  like that of onTransitionSound(), when an effect with a sound begins */
    onEffectSound: (fn) => Daftar.onEffectSound(fn),
    onSlideAt: (x, y) => Daftar.onSlideAt(api, x, y),
    /** How the chosen sound or video plays, see engine/addon/slide-media.js. */
    mediaSettings: () => Daftar.mediaSettings(api),
    setMedia: (what, value) => Daftar.setMedia(api, what, value),
    /** The size of the slides: {width, height}, like in a file. 36000 are a millimetre. */
    slideSize: () => Daftar.slideSize(api),
    /** type: one of c_oAscSlideSZType. isWhole: all of the old slide gets room on the new one. Else it may stand out on two sides. */
    setSlideSize: ({ width, height, type, isWhole }) => Daftar.setSlideSize(api, width, height, type, isWhole),
    /** What is behind the open slide: {fill, isOwn, hasShapes}, see engine/addon/slide-look.js. */
    background: () => (Daftar.slides(api).length ? Daftar.background(api) : { fill: null, isOwn: false, hasShapes: true }),
    /** The room around the paragraphs that have none of their own: {before, after} in points, line in heights of a line or null. */
    usualSpacing: () => Daftar.usualSpacing(api),
    setUsualSpacing: (spacing) => Daftar.setUsualSpacing(api, spacing),
    /** Gives the styles for paragraphs another look, see menus/style-sets.js. */
    setLooks: ({ looks, spacing }) => Daftar.setLooks(api, looks, spacing),
    /** What is written across the pages: {text, font, size, colour, slanted, faint}, or {picture: true, slanted, faint}, or null. size 0: as large as the page allows. */
    watermark: () => Daftar.watermark(api),
    setWatermark: (look) => onPage(() => Daftar.setWatermark(api, look)),
    /** @param {Blob} picture  @param {{slanted: boolean, faint: boolean}} look */
    setPictureMark: (picture, look) => onPage(() => Daftar.setPictureMark(api, picture, look)),
    /** The border of the pages at the caret: {sides, kind, size, space, colour, fromText, pages}. */
    pageBorder: () => Daftar.pageBorder(api),
    /** @param {object} border  @param {boolean} isAll  around the pages of the whole file, not only those at the caret */
    setPageBorder: (border, isAll) => onPage(() => (isAll ? Daftar.forAllPages(api, () => Daftar.setPageBorder(api, border)) : Daftar.setPageBorder(api, border))),
    /** All about the table at the caret and its chosen cells, or null: see table-menu.js of the engine. Lengths are in mm, lines in points. */
    table: () => Daftar.table(api),
    /** @param {object} change  names and values like those that table() gives. All of it is one step to undo */
    changeTable: (change) => Daftar.changeTable(api, change),
    /** The styles for tables that the file has: {id, name}. */
    tableStyles: () => Daftar.tableStyles(api),
    /** The address of a little picture of one of them. */
    tableStylePicture: (id) => Daftar.tableStylePicture(api, id),
    /** Makes two tables of the one at the caret. The second one begins with the row at the caret. */
    splitTable: () => Daftar.splitTable(api),
    /** The texts of the chosen rows, or of all if there are not several. @returns {string[][]} */
    rowTexts: () => Daftar.rowTexts(api),
    /** @param {number[]} places  where those rows are now, in their new order */
    orderRows: (places) => Daftar.orderRows(api, places),
    /** Of the chosen paragraphs, or of the list at the caret. None if they can't be put in order. @returns {string[]} */
    paragraphTexts: () => Daftar.paragraphTexts(api),
    /** @param {number[]} places  those that they have now */
    orderParagraphs: (places) => Daftar.orderParagraphs(api, places),
    /** @param {string} name  what comments and changes say from now on */
    setWriter,
    /** All comments in the order of the text, of the sheets or of the slides: {id, about, isDone, said: [{by, time, text}]}. The first one said is the comment itself, the others are answers. */
    comments: () => Daftar.comments(api),
    /**
     * What a person can take away again, for lostFeatures(). comments: how many sheets or slides have some; of a document 1 or 0.
     * slicers: how many parts of a file belong to them. @returns {{comments: number, slicers: number}}
     */
    counts: () => ({ comments: Daftar.placesWithComments(api), slicers: Daftar.partsOfSlicers?.(api) ?? 0, media: Daftar.countMedia?.(api) ?? 0 }),
    /** The id of the one at the caret, or null. */
    commentHere: () => Daftar.commentHere(api),
    /** How many of them begin before the caret. */
    commentsBefore: () => Daftar.commentsBefore(api),
    /** On what is chosen, or on the word at the caret. */
    addComment: (text) => Daftar.addComment(api, text, short),
    answerComment: (id, text) => Daftar.changeComment(api, id, { answer: { text, short } }),
    /** @param {{isDone: boolean}|{said: number, text: string|null}} change  text null: takes that answer away */
    changeComment: (id, change) => Daftar.changeComment(api, id, change),
    /** Puts the caret there. */
    goToComment: (id) => (type === 'word' ? api.asc_selectComment(id) : Daftar.goToComment(api, id)),
    /** Presentations only. @param {(id: string) => void} fn  the sign of that comment was touched */
    onComment: (fn) => Daftar.onComment(api, fn),
    removeComments: (ids) => (type === 'word' ? api.asc_RemoveAllComments(false, false, ids) : Daftar.removeComments(api, ids)),
    finishComments: (ids) => (type === 'cell' ? Daftar.finishComments(api, ids) : api.asc_ResolveAllComments(false, false, ids)),
    // ---- presentations only: what is said to the slides ----
    /** The notes of each slide. @returns {string[]} */
    notes: () => Daftar.notes(api),
    removeNotes: () => Daftar.removeNotes(api),
    // ---- presentations only: where what is chosen lies on the slide, in mm from its left and top ----
    placeOnSlide: () => Daftar.placeOnSlide(api),
    /** @param {{x?: number, y?: number}} place */
    moveOnSlide: (place) => Daftar.moveOnSlide(api, place),
    // ---- presentations only: the slides, and the lists in their text ----
    /** @returns {{title: string, isChosen: boolean, isHidden: boolean}[]} */
    slides: () => Daftar.slides(api),
    /** The link to a slide, wherever that is moved to later. @param {number} place */
    linkToSlide: (place) => Daftar.linkToSlide(api, place),
    /** @returns {number|undefined} the place of the slide where the link leads now. -1: that slide is gone. undefined: it leads somewhere else */
    slideOfLink: (link) => Daftar.slideOfLink(api, link),
    /** Makes a slide of each picture, behind the open one. @param {Blob[]} pictures */
    async addPictureSlides(pictures) {
      const addresses = [];
      for (const picture of pictures) addresses.push(await Daftar.pictureAddress(picture));
      Daftar.addPictureSlides(api, addresses);
    },
    /** What stands at the foot of the open slide: {hasNumber, hasDate, kind, language, fixed, hasFooter, footer, isOnTitle}. See slide-insert.js of the engine. */
    slideWords: () => Daftar.slideWords(api),
    /** @param {boolean} isAll  on all slides, not only the chosen ones. @returns {Promise<number>} how many of them have no place for some of it */
    setSlideWords: (words, isAll) => Daftar.setSlideWords(api, words, isAll),
    /** The ways to write today's date, by their names in the file: {datetime1: '29-12-2026', …} */
    dateExamples: (language) => Daftar.dateExamples(language),
    addDate: (kind, language, isFixed) => Daftar.addDate(api, kind, language, isFixed),
    /** What the chosen ones have in common. layout: its place in layouts(), or -1. @returns {{places: number[], areFirst: boolean, areLast: boolean, areHidden: boolean, layout: number}} */
    chosenSlides: () => Daftar.chosenSlides(api),
    /** @param {number[]} places  of the slides that are chosen from now on, and no others */
    chooseSlides: (places) => Daftar.chooseSlides(api, places),
    /** design: the name of the theme. master: the place of the master that the layout belongs to. @returns {{name: string, design: string, master: number}[]} */
    layouts: () => Daftar.layouts(api),
    /** The address of a small picture. */
    layoutPicture: (place) => Daftar.layoutPicture(api, place),
    /** The list that the chosen lines are in. kind: 'signs', 'numbers', 'picture' or null. format: the engine's number for a way to number. size: in percent of the letters */
    slideList: () => Daftar.slideList(api),
    /** @param {object} what  one of sign (with its font), format, picture (an address), start, size, colour ('FF0000', or null: like the text), isNone */
    changeSlideList: (what) => Daftar.changeSlideList(api, what),
    // ---- sheets only: what may not be changed ----
    /** What can't be done now, by the words of lock.js. null: everything can. @returns {Object<string, boolean>|null} */
    refused: () => Daftar.refused(api),
    /** @returns {{isOn: boolean, hasPassword: boolean, allowed: string[], every: string[]}} allowed: those of every kind of change that stay possible */
    sheetProtection: () => Daftar.sheetProtection(api),
    /** @param {string[]|null} allowed  null: ends it. @param {string} [password]  the new one, or the one that it has. @returns {Promise<boolean>} false: that is not its password */
    protectSheet: (allowed, password) => Daftar.protectSheet(api, allowed, password),
    /** Of the names and the order of the sheets. @returns {{isOn: boolean, hasPassword: boolean}} */
    bookProtection: () => Daftar.bookProtection(api),
    protectBook: (isOn, password) => Daftar.protectBook(api, isOn, password),
    /** The cells that stay open on a protected sheet. @returns {{id: string, name: string, cells: string, hasPassword: boolean}[]} */
    openRanges: () => Daftar.openRanges(api),
    /** @param {string|null} id  null: a new one. @param {{name?: string, cells?: string, password?: string|null}} change @returns {Promise<'same'|'cells'|null>} what is wrong with it */
    putOpenRange: (id, change) => Daftar.putOpenRange(api, id, change),
    removeOpenRange: (id) => Daftar.removeOpenRange(api, id),
    /** Lets the person write in the chosen cell from now on. @returns {Promise<boolean>} whether this is the password of its range */
    openCell: (password) => new Promise((resolve) => { api.asc_checkActiveCellPassword(password, resolve); }),
    // ---- documents only: recorded changes ----
    /** @param {boolean} on  from now on */
    trackChanges: (on) => api.asc_SetGlobalTrackRevisions(on),
    /** All of them in the order of the text, see changes.js of the engine: {kind, by, time, pieces, look}. */
    changes: () => Daftar.changes(api),
    /** The number of the one at the caret, or -1. */
    changeHere: () => Daftar.changeHere(api),
    /** How many of them begin before the caret or the end of what is chosen. isStart: before the start of it */
    changesBefore: (isStart = false) => Daftar.changesBefore(api, isStart),
    /** Chooses it. */
    goToChange: (number) => Daftar.goToChange(api, number, () => showPage()),
    decideChange: (number, isAccepted) => Daftar.decideChange(api, number, isAccepted),
    decideChosenChanges: (isAccepted) => Daftar.decideChosen(api, isAccepted),
    decideAllChanges: (isAccepted) => Daftar.decideAll(api, isAccepted),
    /** How much text there is: {paragraphs, words, signs, signsAll}. isAll: with the boxes beside the text and the notes */
    count: (isAll) => Daftar.count(api, isAll),
    /** The same for what is chosen, or null. */
    countChosen: () => Daftar.countChosen(api),
    /** {pages, lines, linesAll}. It lays out all pages, which can take a while. */
    countPages: () => Daftar.countPages(api),
    /** {number, code} of the language at the caret, both undefined when there are several */
    language: () => Daftar.language(api),
    setLanguage: (language, isComplex) => Daftar.setLanguage(api, language, isComplex),
    /**
     * Records in this document what is different in another one, or brings the changes of both together.
     * @param {{bin: Uint8Array, media: Record<string, Uint8Array>}} other
     * @param {{what: Record<string, boolean>, isCombining: boolean, mayAccept: () => Promise<boolean>}} how
     *   mayAccept: asked when recorded changes would be accepted before the comparison
     * @returns {Promise<boolean>} false: the person did not want that
     */
    compare: ({ bin, media }, { what, isCombining, mayAccept }) => Daftar.compare(api, bin, blobs(media), what, isCombining, mayAccept),
    /** In percent. In the phone view of a document it is how large the letters are, and 100 is the usual size. */
    zoom: () => Daftar.zoom(api),
    setZoom: (percent) => Daftar.setZoom(api, percent),
    // ---- documents only: how they are shown ----
    /** Goes to the printed pages. @param {'width'|'page'|'pages'} what  is to be seen of them. pages: some beside each other */
    showAll: (what) => onPage(() => Daftar.showAll(api, what)),
    /** Everything is only looked at, whatever the file allows. */
    isReading: () => Daftar.isReading(),
    setReading: (on) => Daftar.setReading(api, on),
    /** The page is dark on the screen. On paper and in a PDF it stays white. */
    setDark: (on) => Daftar.setDark(api, on),
    /** @returns {{text: string, level: number, isHere: boolean, canGoUp: boolean, canGoDown: boolean}[]} level: from 1. isHere: the caret is in what stands under it. Only that one says whether it can move */
    headings: () => Daftar.headings(api),
    /** These take the number of a heading in that list. What stands under it goes with it. */
    goToHeading: (number) => Daftar.goToHeading(api, number),
    moveHeading: (number, isUp) => Daftar.moveHeading(api, number, isUp),
    shiftHeading: (number, by) => Daftar.shiftHeading(api, number, by),
    addHeading: (number) => Daftar.addHeading(api, number),
    chooseHeading: (number) => Daftar.chooseHeading(api, number),
    removeHeading: (number) => Daftar.removeHeading(api, number),
    // ---- documents only: references ----
    /** In which part of the file the caret stands: 'text', 'header', 'footnote', 'endnote' or 'drawing'. */
    storyHere: () => Daftar.storyHere(api),
    /** How the table of contents looks, or null, see references.js of the engine. With a label: the table of all captions that have it. */
    contents: (label) => Daftar.contents(api, label),
    /** @returns {boolean} false: it would have nothing in it */
    addContents: (title, look, label) => Daftar.addContents(api, title, look, label),
    /** @param {object} change  what is to be another way, with the names of contents() */
    changeContents: (change, label) => Daftar.changeContents(api, change, label),
    updateContents: (hasOnlyNumbers, label) => Daftar.updateContents(api, hasOnlyNumbers, label),
    removeContents: (label) => Daftar.removeContents(api, label),
    goToContents: (label) => Daftar.goToContents(api, label),
    /** The names of the styles that could be in the table of contents beside the headings. */
    contentsStyles: () => Daftar.contentsStyles(api),
    /** @returns {[number, number]} how many footnotes and endnotes there are */
    countNotes: () => Daftar.countNotes(api),
    /** Is the caret in a note, or beside the number of one? */
    hasNote: () => Daftar.hasNote(api),
    /** @param {'footnote'|'endnote'} kind */
    goToNote: (kind, isNext) => Daftar.goToNote(api, kind, isNext),
    /** Puts the caret behind the number of the note in which it is. */
    leaveNote: () => Daftar.leaveNote(api),
    removeNote: () => Daftar.removeNote(api),
    /** What a caption would belong to: 'picture', 'table' or 'text'. */
    captionPlace: () => Daftar.captionPlace(api),
    /** A number as words of the file have it: 3 can be 'III' or 'c'. */
    numberText: (number, format) => window.AscCommon.IntToNumberFormat(number, format),
    /** The labels of all captions in the file, with the kind of their numbers. @returns {{label: string, format: number}[]} */
    captionLabels: () => Daftar.captionLabels(api),
    /** The number that a caption with this label would get here. */
    captionNumber: (label) => Daftar.captionNumber(api, label),
    /** @param {{label: string, isBare: boolean, isAbove: boolean, format: number, level: number, separator: string, text: string}} caption  see references.js of the engine */
    addCaption: (caption) => Daftar.addCaption(api, caption),
    /** @param {string} kind  'number', 'heading', 'bookmark', 'footnote', 'endnote' or the label of a caption. @returns {{name: string, hasText: boolean}[]} */
    referencePlaces: (kind) => Daftar.referencePlaces(api, kind),
    /** @param {number} what  of Asc.c_oAscDocumentRefenceToType. @param {boolean} hasDirection  it says "above" or "below", too */
    addReference: (kind, place, what, isLinked, hasDirection) => Daftar.addReference(api, kind, place, what, isLinked, hasDirection),
    /** Brings the numbers, the tables of contents and the references of the whole file up to date. */
    updateFields: () => Daftar.updateFields(api),
    // ---- documents only: a letter to many people ----
    /** A number as a sheet shows it. See list.js for the code. */
    formatNumber: ({ value, code }) => Daftar.formatNumber(value, code),
    /** Writes at the caret. @param {(string|{code: Array, shown: string})[]} pieces  texts and fields, see mail.js of the engine */
    addMailFields: (pieces) => Daftar.addMailFields(api, pieces),
    /** The codes of all fields that ask for something in a list, as letter-fields.js takes them, for each part of the file. */
    mailFields: () => Daftar.mailFields(api),
    areMailFieldsShaded: () => Daftar.areMailFieldsShaded(api),
    shadeMailFields: (on) => Daftar.shadeMailFields(api, on),
    /** Whether the letter is on the screen as one person gets it. Then nobody can write, and what is saved stays the same. */
    isMailShown: () => Daftar.isMailShown(),
    /** @param {(string|null)[][]|null} results  for mailFields(). null: the letter with its fields again */
    showMail(results) {
      Daftar.finishWord();
      return Daftar.showMail(api, results);
    },
    /** Nothing is written in the file yet. */
    isBlank: () => Daftar.isBlank(api),
    /** The chosen text with its lines, '' when nothing is chosen. */
    chosenLines: () => Daftar.chosenLines(api),
    /** @param {{width: number, height: number, from: Array, to: Array}} envelope  in mm, with the addresses as for addMailFields() */
    addEnvelope: (envelope) => Daftar.addEnvelope(api, envelope),
    /** Makes an empty file a sheet of labels, see labels.js of the engine. */
    addLabels: (labels) => Daftar.addLabels(api, labels),
    /** Is the caret in such a sheet? */
    hasLabels: () => Daftar.hasLabels(api),
    /** Makes the other labels like the first one. @param {string} next  what stands for "the next person" */
    spreadLabel: (next) => Daftar.spreadLabel(api, next),
    // ---- documents and sheets: what the file says of itself, and its text ----

    /** {title, subject, author, keywords, category, status, words, by, saves, created, changed}. by: who saved it last. The times are numbers or null. */
    about: () => Daftar.about(api),
    /** @param {Record<string, string>} texts  some of the first ones. by: '' leaves the name out, also of the next saves */
    setAbout: (texts) => Daftar.setAbout(api, texts),
    /** A document without its looks, with the numbers of lists and a tab between two cells. */
    plainText: () => Daftar.plainText(api),
    /** The open sheet with a comma between two cells (csv). */
    sheetText: () => Daftar.sheetText(api),

    // ---- documents only: protection ----
    /** {kind, hasPassword}, kind: 'readOnly', 'comments', 'tracking', 'forms' or null */
    protection: () => Daftar.protection(api),
    /** From now on the engine lets nobody do what the file forbids. */
    obeyProtection: () => Daftar.obeyProtection(api),
    /**
     * @param {string|null} kind  null: no protection any more
     * @param {string} [password]  the new one, or to take the protection away the one that it has
     * @returns {Promise<boolean>} false: that is not its password
     */
    protect: (kind, password) => Daftar.protect(api, kind, password),
    /** Whether something can be written at the caret of a protected document: it can have parts for that. */
    canType: () => Boolean(Daftar.canType?.(api)),
    /** The parts of a protected file that everybody may change. */
    countOpenParts: () => Daftar.countOpenParts(api),
    isOpenPart: () => Daftar.isOpenPart(api),
    openPart: (isOpen) => Daftar.openPart(api, isOpen),
    /** Chooses the one at the caret, or the next one. */
    goToOpenPart: () => Daftar.goToOpenPart(api),
    /** @param {'all'|'final'|'original'} how  with all changes to be seen, or the file as it will be, or as it was. In the last two nobody can write; what is saved stays the same. */
    showChanges(how) {
      Daftar.finishWord();
      Daftar.showChanges(api, how);
    },
    changesShown: () => Daftar.changesShown(api),
    /** Puts `by` into the chosen place, or into all. fn(count) of onReplaced() is called when that is done. */
    replace: (text, options, by, isAll) => Daftar.replace(api, text, options, by, isAll),
    endFind: () => api.asc_endFindText(),
    /** @returns {[number, number]|null} which of the found places is chosen, 0 for none of them, and how many there are. null: nothing is looked for */
    place: () => Daftar.place(api),
    /** All found places get a colour. */
    showFound: (isOn) => api.asc_selectSearchingResults(isOn),
    onPlace: (fn) => ['asc_onSetSearchCurrent', 'asc_onSearchEnd'].forEach((event) => on(event, () => fn())),
    // The engine tells it a little before it is ready for more.
    onReplaced: (fn) => on(type === 'cell' ? 'asc_onRenameCellTextEnd' : 'asc_onReplaceAll', (found, count) => setTimeout(() => fn(count))),
    selectWord: () => Daftar.selectWord(api),
    /** Tells the buttons once more what is chosen and how it looks. After some changes the engine does not. */
    refresh: () => Daftar.refresh(api),
    /** The number in the chosen cell of a sheet, or null. */
    numberHere: () => Daftar.numberHere(api),
    /** The line under the letters of cells: 'none', 'single', 'double', 'singleAccounting' or 'doubleAccounting'. @param {object} look  from the engine */
    underlineOf: (look) => Daftar.underlineOf(look),
    setUnderline: (kind) => Daftar.setUnderline(api, kind),
    /** The styles for paragraphs, as {name, size, bold, italic, colour, own}. */
    styles: () => Daftar.styles(api),
    /** The names of all fonts that the file asks for. */
    fontNames: () => Daftar.fontNames(api),
    /** The address of the letters in which a font is shown here. */
    fontAddress: (name) => `${ROOT}fonts/${Daftar.fontFile(name)}`,
    /** Keeps the look of the chosen text, or of the text at the caret. */
    copyLook() {
      hasLook = true;
      Daftar.copyLook(api);
    },
    /** Whether a look is kept that can be given to what is chosen. In a sheet it is always that of cells. @param {string} kind  see selection() */
    hasLook: (kind) => hasLook && !(kind === 'object' && api.asc_getCellInfo),
    /** Gives the kept look to what is chosen now, once. */
    pasteLook() {
      hasLook = false;
      Daftar.pasteLook(api);
    },
    /**
     * What is chosen, and where that is in the holder.
     * kind: 'text', 'caret', 'object' (pictures, boxes …), 'cells' or 'slide' (nothing on it)
     * box: [left, top, right, bottom], for a slide null. word: is the caret at a word? all: is there anything to choose?
     * @returns {{kind: string, box: number[]|null, word: boolean, all: boolean}|null}  null: nothing, or the finger chooses cells for a line of the menu
     */
    selection: () => (onCells ? null : Daftar.selection(api)),
    /** Is there something that can be cut or copied? */
    hasChosen: () => ['text', 'object', 'cells'].includes(Daftar.selection(api)?.kind),
    /**
     * For a finger that stays: chooses the word, the cell or the box under it, unless that is chosen already.
     * @returns {boolean} false: the finger is not on the file, or it holds a handle
     */
    chooseAt: (x, y, target) => Daftar.chooseAt(api, { pageX: x, pageY: y, target }),
    /** That finger has only tapped. Call it with the same place before the engine hears of its end. */
    takeAsTap: (x, y, target) => Daftar.takeAsTap(api, { pageX: x, pageY: y, target }),
    /** Presentations only: puts the caret into the title of the open slide, if that is empty. */
    editTitle: () => Daftar.editTitle(api),
    focusText: () => Daftar.showKeyboard(),
    hasKeyboard: () => Daftar.hasKeyboard(),
    leaveText: () => Daftar.hideKeyboard(),
  };
}

/** The first letters of a name, vowel signs with them. Word takes nine signs at most. */
function initialsOf(name) {
  const letters = new Intl.Segmenter('hi');
  return name.split(/\s+/).filter(Boolean).map((word) => [...letters.segment(word)][0].segment).reduce((all, one) => (all.length + one.length > 9 ? all : all + one), '');
}

async function load(type) {
  window.AscNotLoadAllScript = true; // sdk-all.js comes from here, not from the engine itself
  if (type === 'cell') {
    for (const href of [`${ROOT}sdkjs/cell/css/main-mobile.css`, new URL('cell.css', import.meta.url).href]) {
      document.head.append(Object.assign(document.createElement('link'), { rel: 'stylesheet', href }));
    }
  }
  // The engine gets ready to run macros by making code from text. The page's policy forbids that, and so do we.
  const { Function } = window;
  window.Function = new Proxy(Function, { construct: () => () => { throw new Error('macros are switched off'); } });
  const files = ['sdkjs/vendor/polyfill.js', 'sdkjs/vendor/jquery.min.js', 'sdkjs/vendor/xregexp-all-min.js', 'fonts/AllFonts.js',
    `sdkjs/${type}/sdk-all-min.js`, `sdkjs/${type}/sdk-all.js`];
  await Promise.all(files.map((file) => new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = ROOT + file;
    script.async = false; // fetched together, run in this order
    script.onload = resolve;
    script.onerror = () => reject(new Error(`${file} is missing`));
    document.head.append(script);
  })));
  window.Function = Function;
}
