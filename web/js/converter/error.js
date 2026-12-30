export class ConvertError extends Error {
  /** @param {'password'|'wrongPassword'|'damaged'|'unsupported'|'tooLarge'|'memory'|'failed'|'tooLong'|'empty'} code
   *   password: it needs one. The last two: for a PDF */
  constructor(code, message = code) {
    super(message);
    this.name = 'ConvertError';
    this.code = code;
  }
}
