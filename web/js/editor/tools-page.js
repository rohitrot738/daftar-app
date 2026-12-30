// The buttons that documents and presentations have in common.
import { fromAlign, fromTextColour, textTools, toAlign, toColour } from './tools-text.js';

/**
 * The buttons for text. Keeps what they show up to date in `state`.
 * @param {{sizes?: number[], colourOf?: (hex: string|null) => object}} [options]  colourOf: a colour as the engine wants it
 */
export function pageText(engine, state, { sizes, colourOf = (hex) => toColour(engine, hex) } = {}) {
  const { api, on } = engine;
  // One after the other, bold first and the colour last. Where the text has several colours the engine says nothing about them.
  on('asc_onBold', (bold) => state.set({ bold: Boolean(bold), colour: undefined }));
  on('asc_onItalic', (italic) => state.set({ italic: Boolean(italic) }));
  on('asc_onUnderline', (underline) => state.set({ underline: Boolean(underline) }));
  on('asc_onFontSize', (size) => state.set({ size }));
  on('asc_onTextColor', (colour) => state.set({ colour: fromTextColour(colour) }));
  on('asc_onPrAlign', (align) => state.set({ align: fromAlign(align) }));
  return textTools({
    bold: (on) => api.put_TextPrBold(on),
    italic: (on) => api.put_TextPrItalic(on),
    underline: (on) => api.put_TextPrUnderline(on),
    size: (size) => api.put_TextPrFontSize(size),
    colour: (hex) => api.put_TextColor(colourOf(hex)),
    align: (name) => api.put_PrAlign(toAlign(name ?? 'left')),
  }, sizes);
}

/** Adds a table. In a table it offers what can be done with it. */
export const tableTool = ({ api }) => ({
  id: 'table',
  icon: 'table',
  run: () => api.put_Table(3, 3),
  opens: (now) => now.inTable,
  choices: [
    { id: 'rowBelow', icon: 'row-insert-bottom', wide: true, run: () => api.addRowBelow(1) },
    { id: 'columnRight', icon: 'column-insert-right', wide: true, run: () => api.addColumnRight(1) },
    { id: 'deleteRow', icon: 'row-remove', wide: true, run: () => api.remRow() },
    { id: 'deleteColumn', icon: 'column-remove', wide: true, run: () => api.remColumn() },
    { id: 'deleteTable', icon: 'table-off', wide: true, run: () => api.remTable() },
  ],
});
