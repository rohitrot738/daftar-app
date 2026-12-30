// Rows and columns: what the engine's own functions for them do not do. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];

	/** The hidden rows or columns among the chosen ones and right beside them: [[first, last], …]. Those that a filter hides belong to the filter. */
	function hiddenRuns(sheet, what) {
		const {r1, r2, c1, c2} = sheet.selectionRange.getLast(), areRows = "rows" === what, runs = [];
		const isHidden = areRows ? (row) => sheet.getRowHidden(row) && !sheet.autoFilters.containInFilter(row, true) : (column) => sheet.getColHidden(column);
		const most = (areRows ? sheet.getRowsCount() : sheet.getColsCount()) - 1;
		let from = areRows ? r1 : c1, to = Math.min(areRows ? r2 : c2, most);
		while (from > 0 && isHidden(from - 1))
			--from;
		while (to < most && isHidden(to + 1))
			++to;
		for (let i = from; i <= to; ++i) {
			if (!isHidden(i))
				continue;
			const last = runs[runs.length - 1];
			if (last && last[1] === i - 1)
				last[1] = i;
			else
				runs.push([i, i]);
		}
		return runs;
	}

	/** @param {string} what  "rows" or "columns" */
	Daftar["hasHidden"] = (api, what) => hiddenRuns(api.wb.getWorksheet().model, what).length > 0;

	Daftar["showHidden"] = function (api, what) {
		const {model: {selectionRange}, model} = api.wb.getWorksheet(), {History} = AscCommon, runs = hiddenRuns(model, what), chosen = selectionRange.ranges;
		if (!runs.length)
			return;
		History.Create_NewPoint();
		History.StartTransaction();
		// The engine does this with whole chosen rows or columns.
		selectionRange.ranges = runs.map(([from, to]) => ("rows" === what ? new Asc.Range(0, from, AscCommon.gc_nMaxCol0, to) : new Asc.Range(from, 0, to, AscCommon.gc_nMaxRow0)));
		if ("rows" === what)
			api.asc_showRows();
		else
			api.asc_showColumns();
		selectionRange.ranges = chosen;
		History.EndTransaction();
		api.wb.getWorksheet().draw();
	};

	/** As many new rows below the chosen ones, or columns to the right of them. The new ones are chosen then. */
	Daftar["addBehind"] = function (api, what) {
		const view = api.wb.getWorksheet(), {r1, r2, c1, c2} = view.model.selectionRange.getLast(), {gc_nMaxCol0, gc_nMaxRow0} = AscCommon;
		if ("rows" === what) {
			view.setSelection(new Asc.Range(0, r2 + 1, gc_nMaxCol0, Math.min(r2 + 1 + r2 - r1, gc_nMaxRow0)));
			api.asc_insertCells(Asc.c_oAscInsertOptions.InsertRows);
		} else {
			view.setSelection(new Asc.Range(c2 + 1, 0, Math.min(c2 + 1 + c2 - c1, gc_nMaxCol0), gc_nMaxRow0));
			api.asc_insertCells(Asc.c_oAscInsertOptions.InsertColumns);
		}
	};
})();
