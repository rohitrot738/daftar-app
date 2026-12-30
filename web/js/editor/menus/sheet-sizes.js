// Cells, rows and columns: more of them, fewer, larger, smaller, and hidden.
import { t } from '../../strings.js';

/** @param {(change: (value: any) => void) => (value: any) => void} cells  changes whole cells */
export function sizeParts(engine, cells) {
  const { api, Asc: { c_oAscInsertOptions: PUT, c_oAscDeleteOptions: TAKE } } = engine;
  const insert = (way) => cells(() => api.asc_insertCells(way));
  const remove = (way) => cells(() => api.asc_deleteCells(way));
  const show = (id, what) => ({ id, icon: 'eye', isOff: () => !engine.hasHidden(what), hint: 'hint.noHidden', run: cells(() => engine.showHidden(what)) });
  return [
    {
      id: 'insertCells', needs: 'newLines', needsAll: 'sheet',
      page: () => [
        { note: t('asManyAsChosen') },
        { id: 'cellsRight', icon: 'arrow-bar-to-right', run: insert(PUT.InsertCellsAndShiftRight) },
        { id: 'cellsDown', icon: 'arrow-bar-to-down', run: insert(PUT.InsertCellsAndShiftDown) },
        { id: 'rowAbove', needs: 'newRows', icon: 'row-insert-top', run: insert(PUT.InsertRows) },
        { id: 'rowBelow', needs: 'newRows', icon: 'row-insert-bottom', run: cells(() => engine.addBehind('rows')) },
        { id: 'columnLeft', needs: 'newColumns', icon: 'column-insert-left', run: insert(PUT.InsertColumns) },
        { id: 'columnRight', needs: 'newColumns', icon: 'column-insert-right', run: cells(() => engine.addBehind('columns')) },
      ],
    },
    {
      id: 'cutCells', needs: 'noLines', needsAll: 'sheet',
      page: () => [
        { id: 'cellsLeft', icon: 'arrow-bar-to-left', run: remove(TAKE.DeleteCellsAndShiftLeft) },
        { id: 'cellsUp', icon: 'arrow-bar-to-up', run: remove(TAKE.DeleteCellsAndShiftTop) },
        { id: 'deleteRow', needs: 'noRows', icon: 'row-remove', run: remove(TAKE.DeleteRows) },
        { id: 'deleteColumn', needs: 'noColumns', icon: 'column-remove', run: remove(TAKE.DeleteColumns) },
      ],
    },
    {
      id: 'rowSizes', needsAll: 'rowSizes',
      page: () => [
        { id: 'rowHeight', step: 0.75, min: 0.75, max: 409.5, unit: t('unit.point'), value: () => api.asc_getRowHeight(), set: cells((height) => api.asc_setRowHeight(height)) }, // 0.75: a dot of the screen
        { id: 'rowFit', icon: 'arrow-autofit-height', run: cells(() => api.asc_autoFitRowHeight()) },
        { id: 'rowsHide', icon: 'eye-off', run: cells(() => api.asc_hideRows()) }, show('rowsShow', 'rows'),
      ],
    },
    {
      id: 'columnSizes', needsAll: 'columnSizes',
      page: () => [
        { id: 'columnWidth', step: 1, min: 1, max: 255, unit: t('unit.letters'), value: () => api.asc_getColumnWidth(), set: cells((width) => api.asc_setColumnWidth(width)) },
        { id: 'columnFit', icon: 'arrow-autofit-width', run: cells(() => api.asc_autoFitColumnWidth()) },
        { id: 'columnsHide', icon: 'eye-off', run: cells(() => api.asc_hideColumns()) }, show('columnsShow', 'columns'),
      ],
    },
  ];
}
