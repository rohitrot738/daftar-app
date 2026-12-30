// Names of cells, like Sheet1!B2:C4.

/** Without the $ signs that keep them in place when a formula is copied; those in the name of a sheet stay. */
export const withoutDollars = (cells) => cells.replace(/('(?:[^']|'')*')|\$/g, (_, sheet) => sheet ?? '');

/** Cells as a person writes them: B2:B4, D1. What are no cells stays as it is. */
export function plainCells(engine, text, sheet) {
  const pieces = engine.fullCells(text)?.match(/(?:'(?:[^']|'')*'|[^,'])+/g);
  return pieces ? pieces.map((piece) => withoutSheet(withoutDollars(piece), sheet)).join(', ') : text.trim();
}

/** Cells of the sheet with this name do without it, as long as they are the only ones. */
export function withoutSheet(cells, name) {
  const start = [`${name}!`, `'${name.replaceAll("'", "''")}'!`].find((start) => cells.startsWith(start));
  return start && !/[,!]/.test(cells.slice(start.length)) ? cells.slice(start.length) : cells;
}
