// The engine's viewer of PDFs behind a small interface. It only shows the file: nothing here can change it.
import { ConvertError } from '../converter/error.js';
import { load } from '../editor/load.js';
import { engineTexts, getLanguage } from '../strings.js';

const WAIT = 300; // ms after the last letter of what is looked for, for a long file takes a moment each time

/**
 * Opens a PDF in `holder`. A page holds one for its whole life.
 * @param {{holder: HTMLElement, bytes: Uint8Array, askPassword: (wrong: boolean) => Promise<string|null>}} options  askPassword: null when the person has none
 * @returns {Promise<object|null>} null: it stays closed without a password
 * @throws {ConvertError} 'damaged' or 'memory'
 */
export async function openPdf({ holder, bytes, askPassword }) {
  const view = document.createElement('div');
  view.id = 'editor_sdk'; // the engine looks for this id
  view.style.cssText = 'position: relative; isolation: isolate; width: 100%; height: 100%; overflow: hidden'; // isolated: its layers stay below ours
  holder.append(view);
  await load('word');

  const { Asc, Daftar } = window;
  const api = new Asc.PDFEditorApi({ 'id-view': view.id, mobile: true, translate: engineTexts[getLanguage()] });
  const on = (event, fn) => api.asc_registerCallback(event, (...values) => { fn(...values); }); // it never calls an async function
  let contents = [];
  on('asc_onViewerBookmarksUpdate', (found) => { contents = found ?? []; });

  if (!await start()) return null;
  if (!api.getCountPages()) throw new ConvertError('damaged', 'it has no pages');
  Daftar.fitPdf(api, 'width');
  new ResizeObserver(() => Daftar.resizePdf(api)).observe(holder);

  /** @returns {Promise<boolean>} whether the file is open */
  async function start() {
    const info = new Asc.asc_CDocInfo();
    info.put_Id('file');
    info.put_Url('_offline_');
    info.put_Title('file.pdf');
    info.put_Format('pdf');
    info.put_UserInfo(new Asc.asc_CUserInfo());
    const stopped = new AbortController();
    try {
      return await new Promise((resolve, reject) => {
        const fail = (reason) => reject(new ConvertError(/memory|allocation/i.test(reason) ? 'memory' : 'damaged', `the engine can't open this: ${reason}`));
        window.addEventListener('error', (event) => fail(event.message), { signal: stopped.signal });
        on('asc_onError', (code, level) => level === Asc.c_oAscError.Level.Critical && fail(code));
        on('asc_onDocumentContentReady', () => resolve(true));
        let times = 0;
        on('asc_onAdvancedOptions', async () => { // it asks for the password, and again after a wrong one
          const password = await askPassword(times++ > 0);
          if (password === null) resolve(false);
          else Daftar.openPdfWith(api, password);
        });
        on('asc_onGetEditorPermissions', () => {
          api.asc_setViewMode(true);
          api.asc_setPdfViewer(true);
          api.asc_LoadDocument();
        });
        Daftar.setDocument(bytes, {});
        api.asc_setDocInfo(info);
        api.asc_getEditorPermissions();
      });
    } finally {
      stopped.abort();
    }
  }

  let tellPlace = () => {}, sought = null, isLooking = false, timer; // sought: what is looked for now
  const search = {
    onPlace: (fn) => { tellPlace = fn; },
    /** @returns {[number, number]|null} which of how many places. null: it is not known yet */
    place: () => (sought === null || isLooking ? null : Daftar.placeInPdf(api)),
    /** @param {1|-1|0} where  the next place, the last one, or any while somebody still writes what to look for */
    find(text, { matchCase, whole }, where) {
      const wanted = JSON.stringify([text, matchCase, whole]);
      clearTimeout(timer);
      if (where === 0 && wanted === sought) return;
      const look = () => {
        sought = wanted;
        isLooking = true;
        Daftar.findInPdf(api, text, { matchCase, whole }, where >= 0, () => {
          isLooking = false;
          tellPlace();
        });
      };
      if (where) return look();
      sought = null;
      timer = setTimeout(look, WAIT);
    },
    endFind() {
      clearTimeout(timer);
      sought = null;
      Daftar.endFindInPdf(api);
    },
    showFound: () => {},
    finishTyping: () => true,
  };

  return {
    count: () => api.getCountPages(),
    /** Pages count from 0 here. */
    current: () => api.getCurrentPage(),
    goTo: (page) => api.goToPage(page),
    onPage: (fn) => on('asc_onCurrentPage', fn),
    /** @returns {{description: string, level: number, page: number}[]} what the file gives as its contents */
    contents: () => contents,
    goToContent: (index) => api.asc_viewerNavigateTo(index),
    /** @returns {{Title?, Author?, Subject?, Keywords?, Creator?, Producer?, CreationDate?, ModDate?}} */
    about: () => api.asc_getPdfProps() || {},
    /** @param {(address: string) => void} fn  Links to a place in the file go there by themselves. */
    onLink: (fn) => on('asc_onOpenLinkPdfForm', (address, _, goOn) => {
      fn(address);
      goOn?.();
    }),
    /** @param {'width'|'page'} what  is to be seen as a whole */
    fit: (what) => Daftar.fitPdf(api, what),
    zoomAt: (x, y) => Daftar.zoomPdfAt(api, x, y),
    zoom: () => Daftar.pdfZoom(api),
    scrollBy(distance) {
      const { x, y } = api.getCurScroll();
      api.scrollToXY(x, Math.max(0, y + distance));
    },
    onPainted: (fn) => Daftar.onPdfPainted(fn),
    /** @returns {{start: {top, bottom}, end: {top, bottom}}|null} where the chosen text begins and ends, each a {x, y} from the corner of the holder */
    chosen: () => Daftar.chosenInPdf(api),
    chosenText: () => api.asc_GetSelectedText(),
    chooseWord: (x, y) => Daftar.choosePdfWord(api, x, y),
    chooseAll: () => Daftar.chooseAllInPdf(api),
    chooseNothing: () => Daftar.choosePdfNothing(api),
    holdEnd: (isLast) => Daftar.holdPdfEnd(api, isLast),
    moveEnd: (x, y) => Daftar.movePdfEnd(api, x, y),
    search,
  };
}
