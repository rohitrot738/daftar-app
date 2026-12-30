// Brings the files of the ONLYOFFICE engine into a page. It can hold one of its editors, for its whole life.
export const ROOT = new URL('../../', import.meta.url).pathname;

/** @param {'word'|'cell'|'slide'} type  The one for documents shows PDFs, too. */
export async function load(type) {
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
