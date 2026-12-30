// Cells that are named or chosen for something else than to change them: for a chart, a rule, a table of sums. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const PIECES = /(?:'(?:[^']|'')*'|[^,'])+/g; // what stands between commas, but not between those in the name of a sheet

	/** 'b2:C4' or 'Sheet1!B2:C4', or several with commas between them, as the engine writes them: Sheet1!$B$2:$C$4. null: these are no cells of this file. */
	Daftar["fullCells"] = function (api, text) {
		const pieces = text.trim().replace(/^=/, "").match(PIECES) || [];
		const names = pieces.map(function (piece) {
			const name = piece.trim(), inSheet = AscCommon.parserHelp.parse3DRef(name), sheet = inSheet ? inSheet.sheet : api.wbModel.getActiveWs().getName();
			const range = AscCommonExcel.g_oRangeCache.getAscRange((inSheet ? inSheet.range : name).toUpperCase());
			return range && api.wbModel.getWorksheetByName(sheet) ? AscCommon.parserHelp.get3DRef(sheet, range.getAbsName()) : null;
		});
		return names.length && !names.includes(null) ? names.join(",") : null;
	};

	// The engine remembers what was chosen before, and goes on showing that with the two handles for a finger. A finger needs
	// them at the cells that it chooses now: also while a formula is being written.
	const workbook = AscCommonExcel.WorkbookView.prototype, sheet = AscCommonExcel.WorksheetView.prototype;
	const {GetSelectionRectsBounds: bounds, isActive: isOnOwnSheet} = workbook, {_drawSelection: draw, cleanSelection: clean} = sheet;
	let isChoosing = false, isDrawing = false;

	/** What act() does without the cells that were chosen before. */
	function asChosen(model, act) {
		const before = model.copySelection;
		if (!model.selectionRange)
			return act();
		model.copySelection = null;
		try {
			return act();
		} finally {
			model.copySelection = before;
		}
	}
	workbook.GetSelectionRectsBounds = function (checkVisibleRange) {
		return this.selectionDialogMode ? asChosen(this.getWorksheet().model, () => bounds.call(this, checkVisibleRange)) : bounds.call(this, checkVisibleRange);
	};
	/** Is this the sheet that was open before? On others the engine draws only a thin line around the cells, and no handles. */
	workbook.isActive = function () {
		return isDrawing || isOnOwnSheet.call(this);
	};
	sheet._drawSelection = function () {
		if (isChoosing) {
			isDrawing = true;
			try {
				return asChosen(this.model, () => draw.call(this));
			} finally {
				isDrawing = false;
			}
		}
		draw.call(this);
		if (this.getSelectionDialogMode() && this.model.selectionRange && !this.workbook.isActive())
			this.handlers.trigger("drawMobileSelection", this.workbook.mainOverlay, this.settings.activeCellBorderColor);
	};
	sheet.cleanSelection = function (range, isFrozen) {
		return isChoosing ? asChosen(this.model, () => clean.call(this, range, isFrozen)) : clean.call(this, range, isFrozen);
	};

	/** From now on the finger chooses cells for something else: the callback asc_onSelectionRangeChanged tells which. What was chosen before is chosen again at the end. */
	Daftar["startChoosing"] = function (api, cells) {
		api.wb.getWorksheet().cleanSelection();
		isChoosing = true;
		api.asc_setSelectionDialogMode(Asc.c_oAscSelectionDialogType.Chart, cells || "");
		const view = api.wb.getWorksheet(), chosen = view.model.selectionRange;
		if (cells && chosen) { // what they are for may lie elsewhere, like a chart, and is in sight now
			const {c1, r1} = chosen.getLast();
			view._scrollToRange(new Asc.Range(c1, r1, c1, r1));
		}
	};
	Daftar["endChoosing"] = function (api) {
		api.wb.getWorksheet().cleanSelection();
		isChoosing = false;
		api.asc_setSelectionDialogMode(Asc.c_oAscSelectionDialogType.None);
	};
})();
