// The menu beside what is chosen (web/js/editor/popup.js) asks the engine what that is and where on
// the screen, and lets it choose what lies under a finger that stays.
// Compiled together with each editor, after adapter.js.
(function (window) {
	const mouse = AscCommon.global_mouseEvent;

	/** @returns {number[]} left, top, right, bottom */
	function around(points) {
		const xs = points.map(function (point) { return point.X; });
		const ys = points.map(function (point) { return point.Y; });
		return [Math.min.apply(null, xs), Math.min.apply(null, ys), Math.max.apply(null, xs), Math.max.apply(null, ys)];
	}

	/** A rectangle of the file, which may be turned, as a box on the screen. */
	function toBox(rect, matrix, toScreen) {
		return around([[0, 0], [1, 0], [0, 1], [1, 1]].map(function (corner) {
			const x = rect.X + corner[0] * rect.W, y = rect.Y + corner[1] * rect.H;
			return matrix ?
				toScreen(matrix.TransformPointX(x, y), matrix.TransformPointY(x, y), rect.Page) :
				toScreen(x, y, rect.Page);
		}));
	}

	function join(first, last) {
		return [Math.min(first[0], last[0]), Math.min(first[1], last[1]), Math.max(first[2], last[2]), Math.max(first[3], last[3])];
	}

	function has(box, margin) {
		return function (x, y) { return x >= box[0] - margin && x <= box[2] + margin && y >= box[1] - margin && y <= box[3] + margin; };
	}

	/** Chosen text: its first and its last line. */
	function text(first, last) {
		return {kind: "text", box: join(first, last), all: true, has: function (x, y) {
			return y >= first[1] && y <= last[3] && (y > first[3] || x >= first[0]) && (y < last[1] || x <= last[2]);
		}};
	}

	/** @param {object} content  a document, the text in a box, or a table */
	function inText(content, drawing, toScreen) {
		if (content.IsSelectionUse() && !content.IsSelectionEmpty()) {
			const bounds = content.IsNumberingSelection && content.IsNumberingSelection() ? null : content.GetSelectionBounds();
			if (!bounds || !bounds.Start || !bounds.End)
				return null;
			return text(toBox(bounds.Start, drawing.SelectionMatrix, toScreen), toBox(bounds.End, drawing.SelectionMatrix, toScreen));
		}
		const paragraph = content.GetCurrentParagraph();
		if (!paragraph)
			return null;
		const whole = paragraph.GetTopDocumentContent();
		const caret = {X: drawing.m_dTargetX, Y: drawing.m_dTargetY, W: 0, H: drawing.m_dTargetSize, Page: drawing.m_lTargetPage};
		return {
			kind: "caret",
			box: toBox(caret, drawing.TextMatrix, toScreen),
			word: !!paragraph.GetCurrentWord(),
			all: !whole || 1 !== whole.Content.length || !whole.Content[0].Is_Empty()
		};
	}

	function inBoxes(controller, toScreen) {
		const bounds = controller.getSelectedObjectsBounds();
		if (!bounds)
			return null;
		const rect = {X: bounds.minX, Y: bounds.minY, W: bounds.maxX - bounds.minX, H: bounds.maxY - bounds.minY, Page: bounds.pageIndex};
		const box = toBox(rect, null, toScreen);
		return {kind: "object", box: box, has: has(box, 12), answers: controller.getSelectedArray().some((one) => AscDFH.historyitem_type_SlicerView === one.getObjectType())}; // the handles of its corners too
	}

	function inDocument(control) {
		const logic = control.m_oLogicDocument, drawing = control.m_oDrawingDocument;
		const toScreen = function (x, y, page) { return drawing.ConvertCoordsToCursorWR(x, y, page); };
		return inBoxes(logic.DrawingObjects, toScreen) || inText(logic, drawing, toScreen);
	}

	function inPresentation(control) {
		const logic = control.m_oLogicDocument, drawing = control.m_oDrawingDocument;
		const controller = logic.GetCurrentController();
		if (!controller || logic.IsFocusOnThumbnails())
			return null;
		const toScreen = function (x, y) { return drawing.ConvertCoordsToCursorWR(x, y, 0, null, true); };
		const content = controller.getTargetDocContent(false, true);
		return content ? inText(content, drawing, toScreen) :
			inBoxes(controller, toScreen) || {kind: "slide", box: null, all: 0 < logic.GetCurrentSlide().cSld.spTree.length};
	}

	function inOpenCell(cell, view) {
		if (cell.isTopLineActive)
			return null; // the line above the cells is a field of the page: the phone has its own menu for it
		const place = cell.canvasOverlay.getBoundingClientRect(), whole = view.getBoundingClientRect();
		const left = place.left - whole.left, top = place.top - whole.top;
		const line = function (position) {
			const at = cell.calculateOffset(position);
			return [left + at[0], top + at[1], left + at[0], top + at[1] + cell.curHeight];
		};
		const start = Math.min(cell.selectionBegin, cell.selectionEnd), end = Math.max(cell.selectionBegin, cell.selectionEnd);
		if (start !== end)
			return text(line(start), line(end));
		const isEmpty = 0 === cell.textRender.getCharsCount();
		const x = left + cell.curLeft, y = top + cell.curTop;
		return {kind: "caret", box: [x, y, x, y + cell.curHeight], word: !isEmpty, all: !isEmpty};
	}

	function inSheet(api) {
		const workbook = api.wb;
		if (workbook.getCellEditMode())
			return inOpenCell(workbook.cellEditor, api.HtmlElement);
		const delegate = workbook.MobileTouchManager.delegate;
		const toScreen = function (x, y) { return delegate.ConvertCoordsToCursor(x, y, 0, false); };
		const cells = workbook.GetSelectionRectsBounds();
		if (!cells) {
			const controller = workbook.getWorksheet().objectRender.controller;
			const content = controller.getTargetDocContent(false, true);
			return content ? inText(content, delegate.DrawingDocument, toScreen) : inBoxes(controller, toScreen);
		}
		const box = toBox(cells, null, toScreen); // of whole rows and columns: their numbers and letters
		const types = Asc.c_oAscSelectionType;
		const isWide = types.RangeRow === cells.T || types.RangeMax === cells.T;
		const isHigh = types.RangeCol === cells.T || types.RangeMax === cells.T;
		return {kind: "cells", box: box, has: function (x, y) {
			return (isWide || (x >= box[0] && x <= box[2])) && (isHigh || (y >= box[1] && y <= box[3]));
		}};
	}

	/** The engine works out where the caret is only when it paints next, and not in the middle of something. */
	function updateCaret(api, control) {
		if (api.isLongAction() || api.isLockTargetUpdate)
			return;
		control.m_oDrawingDocument.UpdateTargetFromPaint = true;
		control.m_oLogicDocument.CheckTargetUpdate();
		control.m_oDrawingDocument.UpdateTargetFromPaint = false;
	}

	function look(api) {
		if (api.wb)
			return inSheet(api);
		const control = api.WordControl;
		updateCaret(api, control);
		return AscCommon.c_oEditorId.Word === api.editorId ? inDocument(control) : inPresentation(control);
	}

	function click(delegate, finger) {
		delegate.Drawing_OnMouseDown(finger);
		delegate.Drawing_OnMouseUp(finger);
	}

	function forgetClicks() {
		mouse.ClickCount = 0;
		mouse.LastClickTime = -1;
	}

	/**
	 * A finger rests on the file. What is chosen there already stays chosen, else the word, the cell or
	 * the box under the finger is.
	 * @param {{pageX: number, pageY: number, target: Element}} finger
	 * @returns {boolean} false: the finger is not on the file but on the list of the slides
	 */
	function chooseAt(api, finger) {
		const workbook = api.wb;
		const touch = workbook ? workbook.MobileTouchManager : api.WordControl.MobileTouchManager;
		if (!workbook && !api.WordControl.m_oMainView.HtmlElement.contains(finger.target))
			return false;
		const cell = isInOpenCell(api, finger) ? workbook.cellEditor : null;
		if (cell)
			tapsInCell = cell.clickCounter.clickCount;
		const now = look(api), view = api.HtmlElement.getBoundingClientRect();
		if (touch.rest(!!now && !!now.has && now.has(finger.pageX - view.left, finger.pageY - view.top)))
			return true;
		if (cell) {
			tapInCell(cell, finger, 2);
			return true;
		}
		forgetClicks();
		if (workbook && !workbook.getCellEditMode()) {
			const {X, Y} = touch.delegate.ConvertCoordsFromCursor(finger.pageX, finger.pageY);
			if (window["Daftar"]["chooseSlicerAt"](api, X, Y))
				return true;
		}
		click(touch.delegate, finger);
		if (!isCaret(api))
			return true;
		click(touch.delegate, finger); // the second one of two chooses the word
		if (!isCaret(api))
			return true;
		forgetClicks(); // no word here, only a place for the caret
		click(touch.delegate, finger);
		forgetClicks();
		return true;
	}

	let tapsInCell = 1; // up to the one of the finger that rests there

	function isInOpenCell(api, finger) {
		return !!api.wb && api.wb.getCellEditMode() && api.wb.cellEditor.canvasOuter.contains(finger.target);
	}

	function tapInCell(cell, finger, times) {
		cell.clickCounter.time = 0; // the last tap was another one
		for (let time = 1; time <= times; ++time) {
			cell._onMouseDown(finger);
			cell._onMouseUp(finger);
		}
	}

	/** The finger for which chooseAt() was called has only tapped. Call this before the engine hears of its end. */
	function takeAsTap(api, finger) {
		if (isInOpenCell(api, finger))
			tapInCell(api.wb.cellEditor, finger, tapsInCell);
		else
			(api.wb || api.WordControl).MobileTouchManager.takeAsTap();
	}

	function isCaret(api) {
		const now = api.wb && api.wb.getCellEditMode() ? null : look(api);
		return !!now && "caret" === now.kind;
	}

	window["Daftar"]["selection"] = function (api) {
		const now = look(api);
		return now && {"kind": now.kind, "box": now.box, "word": !!now.word, "all": !!now.all, "answers": !!now.answers};
	};
	window["Daftar"]["chooseAt"] = chooseAt;
	window["Daftar"]["takeAsTap"] = takeAsTap;
})(window);
