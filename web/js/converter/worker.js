// Runs one conversion and is then thrown away, with all the memory it took. A classic
// worker, because x2t.js can only be loaded with importScripts.
self.onmessage = async ({ data: { compiled, script, action, args } }) => {
  try {
    const { answerForHeif } = await import('./heif.js');
    const x2t = await new Promise((resolve, reject) => {
      self.Module = {
        print() {},
        printErr() {},
        instantiateWasm(imports, done) {
          let running;
          answerForHeif(imports, self.Module, () => running);
          WebAssembly.instantiate(compiled, imports).then((instance) => done(running = instance, compiled), reject);
          return {};
        },
        onRuntimeInitialized: () => resolve(self.Module),
      };
      importScripts(script);
    });
    const core = await import('./core.js');
    self.postMessage({ result: core[action](x2t, ...args) });
  } catch (error) {
    self.postMessage({ error: { code: error.code ?? 'failed', message: String(error.stack ?? error) } });
  }
};
