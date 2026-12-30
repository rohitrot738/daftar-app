// What the menu "home" of a sheet needs and the engine keeps to itself. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const UNDERLINES = {"none": Asc.EUnderline.underlineNone, "single": Asc.EUnderline.underlineSingle, "double": Asc.EUnderline.underlineDouble,
		"singleAccounting": Asc.EUnderline.underlineSingleAccounting, "doubleAccounting": Asc.EUnderline.underlineDoubleAccounting};

	/** The names of all fonts that the file asks for. */
	Daftar["fontNames"] = function (api) {
		return api.wbModel.generateFontMap();
	};

	// ---- lines under letters ----

	/** @param {object} look  what the engine tells of a cell or of letters. @returns {string} one of the names above */
	Daftar["underlineOf"] = function (look) {
		const kind = look.getFont2().getUnderline();
		return Object.keys(UNDERLINES).find((name) => UNDERLINES[name] === kind);
	};
	Daftar["setUnderline"] = function (api, name) {
		if (api.wb.getWorksheet().objectRender.selectedGraphicObjectsExists())
			return api.asc_setCellUnderline("none" !== name);
		api.wb.setFontAttributes("u", UNDERLINES[name]);
		api.wb.restoreFocus();
	};

	// The engine draws two lines as one.
	const drawer = Object.getPrototypeOf(new AscCommonExcel.StringRender(null).drawState), drawLines = drawer.drawDecorations;
	drawer.drawDecorations = function () {
		const isDouble = ({prop}) => [UNDERLINES["double"], UNDERLINES["doubleAccounting"]].includes(prop.font.getUnderline());
		const lines = this.pendingDecorations.filter(isDouble), context = this.drawingCtx;
		drawLines.call(this);
		for (const {prop, baselineY, startX, endX} of lines) {
			const width = Asc.round(prop.font.getSize() * this.ppiy / 72 / 18) || 1;
			const y = Asc.round(baselineY + prop.lm.d * 0.4 * this.zoom) + (width >> 1) + 2 * width; // the first line, and as much between them as it is thick
			context.setStrokeStyle(prop.c || this.textColor).setLineWidth(width).beginPath();
			context.lineHor(startX, y, endX + 1);
			context.stroke();
		}
	};

	// ---- the look of a cell for others ----

	/** Keeps the look of the chosen cells. */
	Daftar["copyLook"] = function (api) {
		api.checkFormatPainterData();
	};
	/** Gives the kept look to the cells that are chosen now. */
	Daftar["pasteLook"] = function (api) {
		api.formatPainter.putState(AscCommon.c_oAscFormatPainterState.kOn);
		api.wb.getWorksheet().applyFormatPainter();
	};

	// ---- numbers ----

	/** The number in the chosen cell, or null for a text or nothing. */
	Daftar["numberHere"] = function (api) {
		const sheet = api.wbModel.getActiveWs(), at = sheet.selectionRange.activeCell;
		let number = null;
		sheet._getCellNoEmpty(at.row, at.col, function (cell) {
			if (cell && AscCommon.CellValueType.Number === cell.getType())
				number = cell.getNumberValue();
		});
		return number;
	};
})();
