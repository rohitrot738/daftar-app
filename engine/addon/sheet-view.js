// How a sheet is seen, for the menu "view": what stays in place when it is moved, what is shown of it and how large. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const PX = 0;
	const MOST_IN_PLACE = 0.7; // of the screen. The rest of the sheet has to have some room too
	const SMALLEST = 10, LARGEST = 400; // percent, as in Excel
	const {normal: NORMAL, pageBreakPreview: WITH_PAGES} = Asc.c_oAscESheetViewType;

	/** Whatever it changes is one step to undo. */
	function inOneStep(action) {
		const {History} = AscCommon;
		History.Create_NewPoint();
		History.StartTransaction();
		try {
			action();
		} finally {
			History.EndTransaction();
		}
	}

	/** Does the sheet still have room to move when so many of its first columns and rows stay in place? hidden: px of it that the menu covers for now */
	function hasRoom(view, hidden, columns, rows) {
		const width = view.getCellLeft(columns, PX) - view.getCellLeft(0, PX), height = view.getCellTop(rows, PX) - view.getCellTop(0, PX);
		return width <= MOST_IN_PLACE * (view.getCtxWidth() - view.getCellLeft(0, PX)) && height <= MOST_IN_PLACE * (view.objectRender.getContextHeight() + hidden * AscCommon.AscBrowser.retinaPixelRatio - view.getCellTop(0, PX));
	}

	/** columns, rows: how many of the first ones stay in place. before: the same for the active cell, and cell: its name. hasRoom, mayStay: see hasRoom(), for these two. hidden: also there */
	Daftar["sheetView"] = function (api, hidden) {
		const view = api.wb.getWorksheet(), sheet = view.model, settings = sheet.getSheetViewSettings(), pane = view.topLeftFrozenCell;
		const {row, col} = sheet.getSelection().activeCell, joined = sheet.getMergedByCell(row, col), first = joined ? {row: joined.r1, col: joined.c1} : {row, col};
		const columns = pane ? pane.getCol0() : 0, rows = pane ? pane.getRow0() : 0;
		return {
			"withPages": WITH_PAGES === api.asc_GetSheetViewType(), "isTurned": Boolean(settings.asc_getRightToLeft()), "zerosShown": Boolean(settings.asc_getShowZeros()),
			"columns": columns, "rows": rows, "hasRoom": hasRoom(view, hidden, columns, rows),
			"cell": new Asc.Range(first.col, first.row, first.col, first.row).getName(), "before": {"columns": first.col, "rows": first.row}, "mayStay": hasRoom(view, hidden, first.col, first.row)
		};
	};

	/** @param {object} change  withPages, isTurned or zerosShown, with what it is to be */
	Daftar["changeSheetView"] = function (api, change) {
		if ("withPages" in change)
			api.asc_SetSheetViewType(change["withPages"] ? WITH_PAGES : NORMAL);
		if ("zerosShown" in change)
			api.asc_setShowZeros(change["zerosShown"]);
		if ("isTurned" in change)
			inOneStep(() => api.asc_setRightToLeft(change["isTurned"]));
	};

	/** So many of the first columns and rows stay in place when the sheet is moved. None: 0, 0 */
	Daftar["freeze"] = function (api, columns, rows) {
		api.asc_freezePane(null, columns, rows);
	};

	// ---- how large ----

	Daftar["zoom"] = (api) => Math.round(api.asc_getZoom() * 100);
	Daftar["setZoom"] = function (api, percent) {
		api.asc_setZoom(Math.min(LARGEST, Math.max(SMALLEST, percent)) / 100);
	};
	/** This cell is the first one that is seen beside what stays in place. */
	function showFirst(view, column, row) {
		const {c1, r1} = view.getVisibleRange();
		view.scrollVertical((view.getCellTop(row, PX) - view.getCellTop(r1, PX) - view.getScrollCorrect()) / view.getVScrollStep());
		view.scrollHorizontal((view.getCellLeft(column, PX) - view.getCellLeft(c1, PX) - view.getHorizontalScrollCorrect()) / view.getHScrollStep());
	}
	/** The chosen cells fill the screen. Of whole rows and columns those count that have something in them. */
	Daftar["zoomToChosen"] = function (api) {
		const view = api.wb.getWorksheet(), sheet = view.model, {c1, r1, c2, r2} = sheet.getSelection().getLast(), before = Daftar["zoom"](api);
		const {gc_nMaxCol0: LAST_COLUMN, gc_nMaxRow0: LAST_ROW} = AscCommon;
		const right = LAST_COLUMN === c2 ? Math.max(c1, sheet.getColsCount() - 1) : c2, bottom = LAST_ROW === r2 ? Math.max(r1, sheet.getRowsCount() - 1) : r2;
		const pane = view.topLeftFrozenCell, columns = pane ? pane.getCol0() : 0, rows = pane ? pane.getRow0() : 0;
		// The names of the rows and columns, and what stays in place, stand beside the cells and grow with them.
		const width = view.getCellLeft(right + 1, PX) - view.getCellLeft(Math.max(c1, columns), PX) + view.getCellLeft(columns, PX);
		const height = view.getCellTop(bottom + 1, PX) - view.getCellTop(Math.max(r1, rows), PX) + view.getCellTop(rows, PX);
		Daftar["setZoom"](api, Math.floor(before * 0.97 * Math.min(view.getCtxWidth() / width, view.objectRender.getContextHeight() / height)));
		showFirst(api.wb.getWorksheet(), Math.max(c1, columns), Math.max(r1, rows));
	};
})();
