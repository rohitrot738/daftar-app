// x2t is built without the library for HEIF, the format of photos in newer phones. It asks for that
// format last, about every picture that it does not know, and gives up the whole file when the library
// is missing. So this answers in its place: it is no HEIF picture.
const NOT_HEIF = 2; // heif_error_Invalid_input

/**
 * @param {object} imports  what x2t.js gives to x2t.wasm. The answers are put into it.
 * @param {object} x2t  x2t.onStrangePicture(path) then hears of every picture in an unknown format
 * @param {() => WebAssembly.Instance} instance  there when x2t runs
 */
export function answerForHeif(imports, x2t, instance) {
  const memory = () => Object.values(instance().exports).find((it) => it instanceof WebAssembly.Memory).buffer;
  const no = (error) => { new Int32Array(memory(), error, 1)[0] = NOT_HEIF; };
  const answers = {
    _heif_context_alloc: () => 0,
    _heif_context_free() {},
    _heif_context_read_from_memory_without_copy: no,
    _heif_context_read_from_file(error, context, path) {
      const bytes = new Uint8Array(memory(), path);
      x2t.onStrangePicture?.(new TextDecoder().decode(bytes.subarray(0, bytes.indexOf(0))));
      no(error);
    },
  };
  for (const functions of Object.values(imports))
    for (const key in functions) functions[key] = answers[functions[key].name] ?? functions[key];
}
