// What the menus of a sheet do with whole cells.

/**
 * Whole cells change after the open one is finished. One with a mistake in its formula stays open, and nothing else happens.
 * @param {(value: any) => any} change
 */
export const wholeCells = (engine, change) => (value) => (engine.finishTyping() ? change(value) : undefined);
