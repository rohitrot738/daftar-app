// Tables in documents and presentations: the caret stays beside the place where it was when rows and
// columns come and go, so that the next button does what the person sees.
// Compiled together with the engine.
(function () {
	function goTo(table, row, cell) {
		table.RemoveSelection();
		const target = table.GetRow(Math.min(row, table.GetRowsCount() - 1));
		table.CurCell = target.GetCell(Math.min(cell, target.GetCellsCount() - 1));
		table.CurCell.Content.MoveCursorToStartPos();
		table.Document_SetThisElementCurrent(true);
	}

	// The engine chooses all cells that are new. "Delete row" after a new column took the whole table.
	function goIntoNew(add, isBeside) {
		return function () {
			const row = this.CurCell.Row.Index, cell = this.CurCell.Index;
			const result = add.apply(this, arguments);
			if (this.IsCellSelection()) { // the new cells are not in a table within this one
				const places = this.GetSelectionArray();
				const place = places.find((place) => isBeside(place, row, cell)) || places[0];
				goTo(this, place.Row, place.Cell);
			}
			return result;
		};
	}
	const Table = CTable.prototype;
	Table.AddTableRow = goIntoNew(Table.AddTableRow, (place, row, cell) => place.Cell === cell);
	Table.AddTableColumn = goIntoNew(Table.AddTableColumn, (place, row) => place.Row === row);

	// The engine goes to the first cell of the next row or to the first row, after the last row even
	// out of the table.
	function stay(remove) {
		return function () {
			const row = this.CurCell.Row.Index, cell = this.CurCell.Index, before = countCells(this);
			const result = remove.apply(this, arguments);
			const after = countCells(this);
			if (after && after !== before)
				goTo(this, row, cell);
			return result;
		};
	}
	function countCells(table) {
		let count = 0;
		for (let i = 0; i < table.GetRowsCount(); ++i)
			count += table.GetRow(i).GetCellsCount();
		return count;
	}
	Table.RemoveTableRow = stay(Table.RemoveTableRow);
	Table.RemoveTableColumn = stay(Table.RemoveTableColumn);
	Table.RemoveTableCells = stay(Table.RemoveTableCells); // documents delete a column with this one
})();
