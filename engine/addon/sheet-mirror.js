// Sheets from right to left, with columns that stay in sight, and with a column that is half gone: the finger, and what is shown for it.
// Compiled together with sheets.
//
// The engine paints the cells of a sheet from right to left as if in a mirror. But it tells the places of the handles and of the menu beside the
// cells without it, and lets a finger push such a sheet the wrong way. And what it says about the place of a drawing leaves out by how much the first
// column and row that are seen have already left the screen.
(function () {
	const {CMobileTouchManager} = AscCommonExcel, workbook = AscCommonExcel.WorkbookView.prototype, sheet = AscCommonExcel.WorksheetView.prototype;
	const PX = 0, MM = 3; // so the engine calls them

	/** In px. from: where the cells begin. frozen: how much of them stays in sight. gone: how much has left the screen. */
	function across(view) {
		const count = view.topLeftFrozenCell ? view.topLeftFrozenCell.getCol0() : 0, from = view.cellsLeft, frozen = view._getColLeft(count) - view._getColLeft(0);
		const gone = view._getColLeft(view.visibleRange.c1) - from - frozen + view.getHorizontalScrollCorrect();
		return {from: from, frozen: frozen, gone: gone, mm: Asc.getCvtRatio(PX, MM, view._getPPIX())};
	}
	function down(view) {
		const count = view.topLeftFrozenCell ? view.topLeftFrozenCell.getRow0() : 0, from = view.cellsTop, frozen = view._getRowTop(count) - view._getRowTop(0);
		const gone = view._getRowTop(view.visibleRange.r1) - from - frozen + view.getScrollCorrect();
		return {from: from, frozen: frozen, gone: gone, mm: Asc.getCvtRatio(PX, MM, view._getPPIY())};
	}
	const toScreen = ({from, frozen, gone, mm}, place) => place / mm + from - (place / mm < frozen ? 0 : gone);
	const toSheet = ({from, frozen, gone, mm}, px) => (px - from + (px < from + frozen ? 0 : gone)) * mm;

	// The drawings of a sheet from right to left are not in a mirror: they are counted from the left side of the screen, when nothing has left it.
	const toMirror = ({from, frozen, gone, mm}, width, place) => place / mm - from + (place / mm >= width - frozen ? 0 : gone);
	const fromMirror = ({from, frozen, gone, mm}, width, px) => (px + from - (px >= width - from - frozen ? 0 : gone)) * mm;

	sheet.ConvertLogicToXY = function (x, y) {
		return {X: this.getRightToLeft() ? toMirror(across(this), this.getCtxWidth(), x) : toScreen(across(this), x), Y: toScreen(down(this), y)};
	};
	sheet.ConvertXYToLogic = function (x, y) {
		return {X: this.getRightToLeft() ? fromMirror(across(this), this.getCtxWidth(), x) : toSheet(across(this), x), Y: toSheet(down(this), y)};
	};

	const {GetSelectionRectsBounds: bounds} = workbook;
	workbook.GetSelectionRectsBounds = function () {
		const box = bounds.apply(this, arguments), view = this.getWorksheet();
		if (!box)
			return box;
		if (Asc.c_oAscSelectionType.RangeRow !== box.T)
			box.X += view.getHorizontalScrollCorrect(MM);
		if (Asc.c_oAscSelectionType.RangeCol !== box.T)
			box.Y += view.getScrollCorrect(MM);
		if (view.getRightToLeft()) {
			const columns = across(view), width = view.getCtxWidth(), end = fromMirror(columns, width, width - toScreen(columns, box.X));
			box.X = fromMirror(columns, width, width - toScreen(columns, box.X + box.W));
			box.W = end - box.X;
		}
		return box;
	};

	// ---- a step back ----

	// The engine writes down that a sheet was turned, and does nothing with it when somebody takes that back.
	const isTurn = (type) => AscCH.historyitem_Worksheet_SetRightToLeft === type;
	const changes = AscCommonExcel.UndoRedoWoorksheet.prototype, history = AscCommon.CHistory.prototype, {UndoRedo: change} = changes, {_addRedoObjectParam: remember} = history;
	changes.UndoRedo = function (type, data, sheetId, isUndo) {
		change.apply(this, arguments);
		if (!isTurn(type))
			return;
		const {wb: book} = Asc.editor, view = book.getWorksheetById(sheetId, true), value = isUndo ? data.from : data.to;
		this.wb.getWorksheetById(sheetId).setRightToLeft(value);
		if (book.getWorksheet() === view)
			book.checkScrollRtl(value);
		if (view && view.objectRender)
			view.objectRender.updateDrawingsTransform({target: AscCommonExcel.c_oTargetType.ColumnResize, col: 0});
	};
	history._addRedoObjectParam = function (about, step) {
		remember.apply(this, arguments);
		if (AscCommonExcel.g_oUndoRedoWorksheet === step.Class && isTurn(step.Type))
			about.oChangeWorksheetUpdate[step.SheetId] = step.SheetId; // it is drawn anew then
	};

	// ---- the finger ----

	const {Init: init} = CMobileTouchManager.prototype;
	CMobileTouchManager.prototype.Init = function () {
		init.apply(this, arguments);
		const scroll = this.iScroll, {_move: push} = scroll, book = this.delegate.WB;
		scroll._move = function (e) {
			if (book.getWorksheet().getRightToLeft())
				this.pointX = 2 * (e.touches ? e.touches[0] : e).pageX - this.pointX; // as if the finger had moved the other way
			push.call(this, e);
		};
	};
})();
