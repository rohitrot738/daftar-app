// Sheets, above all a cell that is being edited. Compiled together with the engine.
(function () {
	// Taking off a listener that is not there took off the only other one. The engine does that
	// after opening a file, and nobody heard any more which cell was chosen.
	const listeners = AscCommonExcel.asc_CHandlersList.prototype;
	const remove = listeners.remove;
	listeners.remove = function (event, listener) {
		const only = this.handlers[event];
		if (listener && "function" === typeof only && only !== listener)
			return false;
		return remove.call(this, event, listener);
	};

	// The engine writes the height that an ordinary row has on this screen into the file, for each
	// row that was written in and in place of the file's own usual height.
	const sheet = AscCommonExcel.Worksheet.prototype, row = AscCommonExcel.Row.prototype;
	const setHeight = sheet.setDefaultHeight, writeRow = row.toXLSB;
	sheet.setDefaultHeight = function (height) {
		const all = this.oSheetFormatPr.oAllRow;
		this.heightOnScreen = height;
		if (!all || !all.h)
			setHeight.call(this, height);
	};
	row.toXLSB = function () {
		const height = this.h;
		if (height === this.ws.heightOnScreen && !this.getCustomHeight())
			this.h = null;
		const isPlain = writeRow.apply(this, arguments);
		this.h = height;
		return isPlain;
	};

	// Two taps open the cell a moment later. By then a letter may have opened it, and opening a
	// cell with a formula once more stops the engine.
	const workbook = AscCommonExcel.WorkbookView.prototype;
	const twoTaps = workbook._onMouseDblClick;
	workbook._onMouseDblClick = function () {
		if (!this.getCellEditMode())
			twoTaps.apply(this, arguments);
	};

	// Undo inside the cell: the engine first asks whether the sheet has something to undo.
	const undoSheet = workbook.undo;
	workbook.undo = function (options) {
		if (this.getCellEditMode())
			this.cellEditor.undo();
		else
			undoSheet.call(this, options);
	};

	// Words: for the engine a vowel sign of Hindi ends the word, two taps on a word also take the
	// space after it, and two taps beside the text take the nearest word.
	const POSITION = -11; // kPosition in CellEditorView.js
	const SIGN = new RegExp("[\\p{L}\\p{M}\\p{N}\\u200c\\u200d']", "u");
	const text = AscCommonExcel.CellTextRender.prototype;
	const editor = AscCommonExcel.CellEditor.prototype;

	function isSign(code) {
		return undefined !== code && SIGN.test(String.fromCodePoint(code));
	}

	function isStart(codes, at) {
		return isSign(codes[at]) && !isSign(codes[at - 1]);
	}

	text.getPrevWord = function (pos) {
		let at = Math.min(pos, this.chars.length) - 1;
		while (at > 0 && !isStart(this.chars, at))
			--at;
		return Math.max(at, 0);
	};

	text.getNextWord = function (pos) {
		for (let at = Math.max(pos, 0) + 1; at < this.chars.length; ++at) {
			if (isStart(this.chars, at))
				return at;
		}
		return this.getEndOfLine(pos);
	};

	function select(cell, start, end) {
		const codes = cell.textRender.chars;
		let last = end;
		while (last > start && !isSign(codes[last - 1]))
			--last;
		cell._moveCursor(POSITION, start);
		cell._selectChars(POSITION, last > start ? last : end);
	}

	editor.selectWord = function () {
		const end = this.textRender.getNextWord(this.cursorPos);
		select(this, this.textRender.getPrevWord(end), end);
		return true;
	};

	/** Whether a finger is not further away from the line with the caret than half a line. */
	function isOnText(cell, finger) {
		const canvas = cell.canvasOverlay.getBoundingClientRect(), text = cell.textRender, half = cell.curHeight / 2;
		const start = cell.calculateOffset(text.getBeginOfLine(cell.cursorPos));
		const end = cell.calculateOffset(text.getEndOfLine(cell.cursorPos));
		const x = finger.pageX - canvas.left, y = finger.pageY - canvas.top - start[1];
		return x > start[0] - half && x < end[0] + half && y > -half && y < cell.curHeight + half;
	}

	const mouseDown = editor._onMouseDown;
	editor._onMouseDown = function (event) {
		// The line above waits for the end of the press that opened it, to take over its caret.
		// A finger is gone by then, and this press is another one.
		this.callTopLineMouseup = false;
		const caret = this.cursorPos, isOn = isOnText(this, event);
		const result = mouseDown.call(this, event);
		if (this.selectionBegin !== this.selectionEnd && 0 === this.clickCounter.getClickCount() % 2) {
			if (isOn)
				select(this, this.selectionBegin, this.selectionEnd);
			else
				this._moveCursor(POSITION, caret);
		}
		return result;
	};

	// The end of a search: the engine calls a function here that it does not have.
	Asc.spreadsheet_api.prototype["asc_endFindText"] = Asc.spreadsheet_api.prototype.asc_endFindText = function () {
		if (null === this.wb.SearchEngine.props)
			return;
		this.wb.SearchEngine.Clear();
		this.wb.drawWS();
	};

	/** Tells once more what is chosen and how it looks. After some changes the engine does not. */
	window["Daftar"]["refresh"] = function (api) {
		if (!api.wb.getCellEditMode())
			api.wb._onWSSelectionChanged();
	};

	// Names for cells and tables may have the signs of Hindi vowels. Formulas know that already, but not the check of new names. It takes brackets instead.
	const {rx_defName: names} = AscCommon, isName = names.test;
	const vowelSigns = new RegExp("\\p{M}", "gu"), allowed = new RegExp("^[^{}\\p{M}][^{}]*$", "u"); // the compiler does not take these as they are usually written
	names.test = (name) => allowed.test(name) && isName.call(names, name.replace(vowelSigns, ""));

	/** Goes to the place in the workbook where the link of the chosen cell leads. @returns {string|null} or its address */
	window["Daftar"]["followLink"] = function (api) {
		const link = api.asc_getCellInfo().asc_getHyperlink();
		if (Asc.c_oAscHyperlinkType.WebLink === link.asc_getType())
			return link.asc_getHyperlinkUrl();
		api._asc_setWorksheetRange(link);
		return null;
	};
})();
