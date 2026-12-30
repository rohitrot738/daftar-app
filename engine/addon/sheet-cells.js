// Ways to paste cells, and the lines around them. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const MOST = 60; // so many rows and columns are looked at for the lines that are there

	// ---- ways to paste ----

	/**
	 * Pastes a part of what is in the clipboard, or calculates with it.
	 * @param {{what: number, count: number, isTurned: boolean, skipsEmpty: boolean}} way  what and count: the engine's numbers. count: with the numbers that are there
	 */
	Daftar["pasteAs"] = function (api, way, text, html, pictures) {
		const helper = AscCommon.g_specialPasteHelper, parts = new Asc.SpecialPasteProps();
		parts.asc_setProps(way["what"]);
		parts.asc_setOperation(way["count"]);
		parts.asc_setSkipBlanks(way["skipsEmpty"]);
		if (way["isTurned"]) {
			parts.asc_setTranspose(true);
			parts.formatTable = null; // a table can't be turned, its cells can
		}
		helper.specialPasteProps = parts;
		const pasted = Daftar["paste"](api, text, html, pictures);
		if (!pasted)
			helper.specialPasteProps = null;
		return pasted;
	};

	/** The cells that were copied last, as long as nothing has been changed since then. */
	function copiedCells(api) {
		if (null !== api.wb.cutIdSheet)
			return null;
		const view = Object.values(api.wb.wsViews).find((view) => view && view.getCutRange());
		return view && 1 === view.getCutRange().length ? {sheet: view.model, range: view.getCutRange()[0]} : null;
	}
	Daftar["canLink"] = (api) => Boolean(copiedCells(api));

	/** The chosen cells show what is in the copied ones, now and later. */
	Daftar["pasteLinks"] = function (api) {
		const {sheet, range} = copiedCells(api), view = api.wb.getWorksheet(), chosen = view.model.selectionRange.getLast(), isOne = range.isOneCell();
		const to = isOne ? chosen.clone() : new Asc.Range(chosen.c1, chosen.r1,
			Math.min(chosen.c1 + Math.min(range.c2, sheet.getColsCount() - 1) - range.c1, AscCommon.gc_nMaxCol0),
			Math.min(chosen.r1 + Math.min(range.r2, sheet.getRowsCount() - 1) - range.r1, AscCommon.gc_nMaxRow0));
		const nameOf = (row, column) => new Asc.Range(column, row, column, row).getName(isOne ? AscCommonExcel.referenceType.A : AscCommonExcel.referenceType.R);
		view.checkProtectRangeOnEdit([to], function (isOpen) {
			if (!isOpen)
				return;
			change(api, to, function () {
				view.model.getRange3(to.r1, to.c1, to.r2, to.c2)._foreach(function (cell, row, column) {
					const name = isOne ? nameOf(range.r1, range.c1) : nameOf(range.r1 + row - to.r1, range.c1 + column - to.c1);
					cell.setValue("=" + (sheet === view.model ? name : AscCommon.parserHelp.get3DRef(sheet.getName(), name)));
				});
			});
			view.setSelection(to);
		});
	};

	/**
	 * How a series would go on is told by the first row or column of the chosen cells, and only by those that hold something. The engine
	 * looks at every chosen cell and makes the ones that are not there: a million of them in a whole column, only to look.
	 */
	const {prepare} = Asc.asc_CSeriesSettings.prototype;
	Asc.asc_CSeriesSettings.prototype.prepare = function (view) {
		const sheet = view && view.model, range = sheet && sheet.selectionRange.ranges[0];
		if (!range || view.activeFillHandle)
			return prepare.call(this, view);
		const {r1, c1, r2, c2} = range, isAcross = c2 - c1 >= r2 - r1, {getRange3} = sheet;
		const last = isAcross ? [r1, Math.max(c1, Math.min(c2, sheet.getColsCount() - 1))] : [Math.max(r1, Math.min(r2, sheet.getRowsCount() - 1)), c1];
		sheet.getRange3 = (...place) => getRange3.apply(sheet, place[0] === r1 && place[1] === c1 && place[2] === r2 && place[3] === c2 ? [r1, c1, ...last] : place);
		try {
			prepare.call(this, view);
		} finally {
			delete sheet.getRange3; // the one of all sheets is there again
		}
	};

	/** Of whole rows and columns only the part up to the last cell that holds something. A cell with nothing but a colour holds nothing. */
	Daftar["filledPart"] = function (sheet, range) {
		const areColumns = range.r2 === AscCommon.gc_nMaxRow0, areRows = range.c2 === AscCommon.gc_nMaxCol0, part = range.clone(true);
		let row = -1, column = -1;
		if (areColumns || areRows)
			sheet.getRange3(range.r1, range.c1, range.r2, range.c2)._foreachNoEmpty(function (cell, r, c) {
				if (cell.isNullText())
					return;
				row = Math.max(row, r);
				column = Math.max(column, c);
			});
		if (areColumns && row >= 0)
			part.r2 = row;
		if (areRows && column >= 0)
			part.c2 = column;
		return part;
	};

	/** The sum of whole columns or rows stands right behind what is in them, not at the end of the sheet where nobody sees it. */
	const {autoCompleteFormula} = AscCommonExcel.WorksheetView.prototype;
	AscCommonExcel.WorksheetView.prototype.autoCompleteFormula = function (name, isFromList) {
		const chosen = this.model.selectionRange.getLast(), part = Daftar["filledPart"](this.model, chosen);
		if (!isFromList && !part.isEqual(chosen)) {
			this.cleanSelection();
			chosen.assign2(part);
		}
		return autoCompleteFormula.call(this, name, isFromList);
	};

	/**
	 * The cells for a series without a last number: those of whole columns end where the sheet does, and so do those of whole rows. A million
	 * cells would take all the memory of a phone.
	 */
	function seriesPart(sheet, range, goesDown) {
		const all = Daftar["filledPart"](sheet, new Asc.Range(0, 0, AscCommon.gc_nMaxCol0, AscCommon.gc_nMaxRow0)), part = range.clone(true);
		if (goesDown && range.r2 === AscCommon.gc_nMaxRow0)
			part.r2 = Math.max(range.r1, all.r2);
		if (!goesDown && range.c2 === AscCommon.gc_nMaxCol0)
			part.c2 = Math.max(range.c1, all.c2);
		return part;
	}
	/** Whether a series in the chosen cells needs a last number, because nothing says how far it goes. */
	Daftar["needsLastNumber"] = function (api, goesDown) {
		const sheet = api.wbModel.getActiveWs(), range = sheet.selectionRange.getLast(), part = seriesPart(sheet, range, goesDown);
		return !part.isEqual(range) && (goesDown ? part.r1 === part.r2 : part.c1 === part.c2);
	};
	const {applySeriesSettings} = AscCommonExcel.WorksheetView.prototype;
	AscCommonExcel.WorksheetView.prototype.applySeriesSettings = function (type, settings) {
		const sheet = this.model, before = sheet.selectionRange, isOpen = type === Asc.c_oAscFillType.series && settings && null === settings.asc_getStopValue() && !this.activeFillHandle;
		const parts = isOpen ? before.ranges.map((range) => seriesPart(sheet, range, settings.asc_getSeriesIn() === Asc.c_oAscSeriesInType.columns)) : before.ranges;
		if (parts.every((part, i) => part.isEqual(before.ranges[i])))
			return applySeriesSettings.call(this, type, settings);
		const chosen = before.clone();
		chosen.ranges = parts;
		this.cleanSelection();
		sheet.selectionRange = chosen;
		try {
			return applySeriesSettings.call(this, type, settings);
		} finally {
			this.cleanSelection();
			sheet.selectionRange = before;
			this._drawSelection();
		}
	};

	/** The number that the engine keeps for a day like "2024-01-31", or null. */
	Daftar["dayNumber"] = function (api, day) {
		const time = Date.parse(day);
		return isNaN(time) ? null : Math.round(new Asc.cDate(time).getExcelDate());
	};

	/** Changes cells in one step that can be undone, if they may be changed. */
	const change = Daftar["changeCells"] = function (api, range, act) {
		const view = api.wb.getWorksheet();
		view._isLockedCells(range, null, function (isFree) {
			if (!isFree)
				return;
			AscCommon.History.Create_NewPoint();
			AscCommon.History.StartTransaction();
			view.model.workbook.dependencyFormulas.lockRecal();
			act();
			view.model.workbook.dependencyFormulas.unlockRecal();
			AscCommon.History.EndTransaction();
			view._updateRange(range);
			view.draw();
			view.handlers.trigger("selectionChanged");
		});
	};

	// ---- lines ----

	const has = (line) => line && !line.isEmpty();
	const toHex = Daftar["hexOf"] = (colour) => ("00000" + ((colour ? colour.getRgb() : 0) & 0xFFFFFF).toString(16)).slice(-6).toUpperCase();

	/**
	 * The lines of the chosen cells: {top, bottom, left, right, rows, columns, down, up}, each {kind, colour}, or null when one of the cells has none
	 * there. kind: the engine's number. rows, columns: undefined when there is only one.
	 */
	Daftar["linesHere"] = function (api) {
		const sheet = api.wbModel.getActiveWs(), {r1, c1, r2, c2} = sheet.selectionRange.getLast(), known = {};
		const lastRow = Math.min(r2, r1 + MOST), lastColumn = Math.min(c2, c1 + MOST);
		const cell = (row, column) => known[row + ":" + column] = known[row + ":" + column] || sheet.getRange3(row, column, row, column).getBorderFull();
		function along(fromRow, toRow, fromColumn, toColumn, lineOf) {
			let first = null;
			for (let row = fromRow; row <= toRow; row++)
				for (let column = fromColumn; column <= toColumn; column++) {
					const line = lineOf(cell(row, column));
					if (!has(line))
						return null;
					first = first || line;
				}
			return {"kind": first.s, "colour": toHex(first.c)};
		}
		return {
			"top": along(r1, r1, c1, lastColumn, (lines) => lines.t), "bottom": along(r2, r2, c1, lastColumn, (lines) => lines.b),
			"left": along(r1, lastRow, c1, c1, (lines) => lines.l), "right": along(r1, lastRow, c2, c2, (lines) => lines.r),
			"rows": r1 === r2 ? undefined : along(r1, Math.min(lastRow, r2 - 1), c1, lastColumn, (lines) => lines.b),
			"columns": c1 === c2 ? undefined : along(r1, lastRow, c1, Math.min(lastColumn, c2 - 1), (lines) => lines.r),
			"down": along(r1, lastRow, c1, lastColumn, (lines) => lines.dd && lines.d), "up": along(r1, lastRow, c1, lastColumn, (lines) => lines.du && lines.d)
		};
	};

	/** Takes away some lines of the chosen cells, also those that the cells beside them have there. The engine can only take away all. */
	Daftar["eraseLines"] = function (api, sides) {
		const sheet = api.wbModel.getActiveWs(), {r1, c1, r2, c2} = sheet.selectionRange.getLast(), none = () => new AscCommonExcel.BorderProp();
		const wide = new Asc.Range(Math.max(c1 - 1, 0), Math.max(r1 - 1, 0), Math.min(c2 + 1, AscCommon.gc_nMaxCol0), Math.min(r2 + 1, AscCommon.gc_nMaxRow0));
		function erase(fromRow, toRow, fromColumn, toColumn, act) {
			if (fromRow > toRow || fromColumn > toColumn || fromRow < 0 || fromColumn < 0 || toRow > AscCommon.gc_nMaxRow0 || toColumn > AscCommon.gc_nMaxCol0)
				return;
			const without = function (item) {
				if (!item.xfs || !item.xfs.border)
					return;
				const lines = item.xfs.border.clone();
				act(lines);
				item.setBorder(lines);
			};
			sheet.getRange3(fromRow, fromColumn, toRow, toColumn)._setPropertyNoEmpty(without, without, without);
		}
		const noTop = (lines) => { lines.t = none(); }, noBottom = (lines) => { lines.b = none(); };
		const noLeft = (lines) => { lines.l = none(); }, noRight = (lines) => { lines.r = none(); };
		function diagonal(lines) {
			if (!lines.dd && !lines.du)
				lines.d = none();
		}
		const ERASE = {
			"top": function () { erase(r1, r1, c1, c2, noTop); erase(r1 - 1, r1 - 1, c1, c2, noBottom); },
			"bottom": function () { erase(r2, r2, c1, c2, noBottom); erase(r2 + 1, r2 + 1, c1, c2, noTop); },
			"left": function () { erase(r1, r2, c1, c1, noLeft); erase(r1, r2, c1 - 1, c1 - 1, noRight); },
			"right": function () { erase(r1, r2, c2, c2, noRight); erase(r1, r2, c2 + 1, c2 + 1, noLeft); },
			"rows": function () { erase(r1, r2 - 1, c1, c2, noBottom); erase(r1 + 1, r2, c1, c2, noTop); },
			"columns": function () { erase(r1, r2, c1, c2 - 1, noRight); erase(r1, r2, c1 + 1, c2, noLeft); },
			"down": function () { erase(r1, r2, c1, c2, function (lines) { lines.dd = false; diagonal(lines); }); },
			"up": function () { erase(r1, r2, c1, c2, function (lines) { lines.du = false; diagonal(lines); }); }
		};
		change(api, wide, function () { sides.forEach((side) => ERASE[side]()); });
	};
})();
