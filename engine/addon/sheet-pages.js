// The pages of a sheet, for the menu "page layout": their size and margins, what goes on them and how large, and the words
// above and below. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {gc_nMaxCol0: LAST_COLUMN, gc_nMaxRow0: LAST_ROW} = AscCommon;

	/** @param {boolean} isAll  all sheets that can be seen, not only the open one */
	const sheetsOf = (api, isAll) => (isAll ? api.wbModel.aWorksheets.filter((sheet) => !sheet.getHidden()) : [api.wbModel.getActiveWs()]);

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

	// ---- what the engine changes without a way back ----

	const FIRST_OWN = 100; // the engine's numbers for changes of a page end at 15
	const PAGE_ORDER = 0, BLACK_ONLY = 1, FIRST_PAGE = 2, HEADER = 3, FOOTER = 4;
	const own = {
		[PAGE_ORDER]: {get: ({pageSetup}) => pageSetup.pageOrder, set: ({pageSetup}, value) => { pageSetup.pageOrder = value; }},
		[BLACK_ONLY]: {get: ({pageSetup}) => pageSetup.blackAndWhite, set: ({pageSetup}, value) => { pageSetup.blackAndWhite = value; }},
		[FIRST_PAGE]: {
			get: ({pageSetup}) => (pageSetup.useFirstPageNumber ? pageSetup.firstPageNumber : null),
			set({pageSetup}, value) {
				pageSetup.useFirstPageNumber = null !== value;
				pageSetup.firstPageNumber = value;
			}
		},
		[HEADER]: {get: ({pageMargins}) => pageMargins.header, set: ({pageMargins}, value) => { pageMargins.header = value; }},
		[FOOTER]: {get: ({pageMargins}) => pageMargins.footer, set: ({pageMargins}, value) => { pageMargins.footer = value; }}
	};
	function changeOwn(sheet, what, value) {
		const {get, set} = own[what], before = get(sheet.PagePrintOptions);
		if (before === value)
			return;
		set(sheet.PagePrintOptions, value);
		AscCommon.History.Add(AscCommonExcel.g_oUndoRedoLayout, FIRST_OWN + what, sheet.getId(), null, new AscCommonExcel.UndoRedoData_Layout(before, value));
	}
	const Layout = AscCommonExcel.UndoRedoRedoLayout.prototype, undoLayout = Layout.UndoRedo;
	Layout.UndoRedo = function (type, data, sheetId, isUndo) {
		const sheet = this.wb.getWorksheetById(sheetId);
		if (sheet && type >= FIRST_OWN)
			own[type - FIRST_OWN].set(sheet.PagePrintOptions, isUndo ? data.from : data.to);
		undoLayout.call(this, type, data, sheetId, isUndo);
	};

	// ---- a page that ends where somebody wants it ----

	/** The end of a page goes with its row or column when others come before it or go. The engine leaves it where it was. */
	function moveBreaks(sheet, isColumns, first, count) {
		const {bUndoChanges: isUndoing, bRedoChanges: isRedoing} = sheet.workbook, breaks = isColumns ? sheet.colBreaks : sheet.rowBreaks;
		if (isUndoing || isRedoing || !breaks)
			return;
		const change = ({id, min, max, man, pt}, to) => sheet._changeRowColBreaks(id, to, min, max, man, pt, isColumns, true), gone = first - count; // when count is below 0: up to the line before this one
		const all = breaks.getBreaks().slice().sort((a, b) => (count > 0 ? b.id - a.id : a.id - b.id));
		if (count < 0) {
			const isKept = all.some(({id}) => id === first);
			all.filter(({id}) => (id > first && id < gone) || (isKept && id === gone)).forEach((one) => change(one, null));
			all.filter(({id}) => id > gone || (!isKept && id === gone)).forEach((one) => change(one, one.id + count));
		} else {
			all.filter(({id}) => id >= first).forEach((one) => change(one, one.id + count));
		}
	}
	const Sheet = AscCommonExcel.Worksheet.prototype, {_insertRowsBefore: addRows, _removeRows: removeRows, _insertColsBefore: addColumns, _removeCols: removeColumns} = Sheet;
	Sheet._insertRowsBefore = function (index, count) {
		addRows.apply(this, arguments);
		moveBreaks(this, false, index, count);
	};
	Sheet._removeRows = function (start, stop) {
		const result = removeRows.apply(this, arguments);
		moveBreaks(this, false, start, start - stop - 1);
		return result;
	};
	Sheet._insertColsBefore = function (index, count) {
		addColumns.apply(this, arguments);
		moveBreaks(this, true, index, count);
	};
	Sheet._removeCols = function (start, stop) {
		const result = removeColumns.apply(this, arguments);
		moveBreaks(this, true, start, start - stop - 1);
		return result;
	};

	// ---- names that stand for a part of the sheet ----

	/** The cells of a name like Print_Area, or []. */
	function cellsOf(sheet, name) {
		const found = sheet.workbook.getDefinesNames(name, sheet.getId());
		let ranges = null;
		if (found && found.sheetId === sheet.getId())
			AscCommonExcel.executeInR1C1Mode(false, function () { ranges = AscCommonExcel.getRangeByRef(found.ref, sheet, true, true, true); });
		return (ranges || []).map(({bbox}) => bbox).filter(Boolean);
	}
	const nameOf = (range) => (range ? range.getName().replace(/\$/g, "") : "");
	/** "B2:C4" or, without the other direction, "2:4" and "B:C". The name of the sheet may stand before it. @returns {Asc.Range|null} */
	function rangeOf(sheet, text) {
		const [, name, cells] = text.trim().match(/^(?:(.*)!)?([^!]*)$/) || [], plain = (cells || "").replace(/\$/g, "").toUpperCase();
		if (name && name.replace(/^'|'$/g, "").replace(/''/g, "'") !== sheet.getName())
			return null;
		return AscCommonExcel.g_oRangeCache.getAscRange(/^(\d+|[A-Z]+)$/.test(plain) ? plain + ":" + plain : plain);
	}
	const isWhole = (range, isRows) => (isRows ? 0 === range.c1 && LAST_COLUMN === range.c2 : 0 === range.r1 && LAST_ROW === range.r2);

	/** The rows and columns that stay in sight, as a range or null. */
	function frozen(api, isRows) {
		const cell = api.wb.getWorksheet().topLeftFrozenCell, count = cell ? (isRows ? cell.getRow0() : cell.getCol0()) : 0;
		return count ? (isRows ? new Asc.Range(0, 0, LAST_COLUMN, count - 1) : new Asc.Range(0, 0, count - 1, LAST_ROW)) : null;
	}

	// ---- where a page ends ----

	/** The page breaks above and to the left of the active cell: {rows, columns}. can: such a break is possible there */
	function breaksHere(sheet) {
		const {row, col} = sheet.getSelection().activeCell, range = sheet.getPrintAreaRangeByRowCol(row, col);
		return {row, col, range, "above": Boolean(sheet.isBreak(row, range)), "left": Boolean(sheet.isBreak(col, range, true))};
	}
	const countOf = (breaks) => (breaks ? breaks.getBreaks().filter(({man}) => man).length : 0);

	// ---- all of it ----

	/** Lengths in mm. scale in percent. across, down: on how many pages it has to fit, 0: as many as it takes. area, rows, columns: names of cells. */
	Daftar["sheetPages"] = function (api) {
		const sheet = api.wbModel.getActiveWs(), options = sheet.PagePrintOptions, setup = options.asc_getPageSetup(), margins = options.asc_getPageMargins();
		const titles = cellsOf(sheet, "Print_Titles"), here = breaksHere(sheet), settings = sheet.getSheetViewSettings();
		return {
			"left": margins.asc_getLeft(), "right": margins.asc_getRight(), "top": margins.asc_getTop(), "bottom": margins.asc_getBottom(),
			"header": margins.asc_getHeader(), "footer": margins.asc_getFooter(),
			"middleAcross": Boolean(options.asc_getHorizontalCentered()), "middleDown": Boolean(options.asc_getVerticalCentered()),
			"isUpright": Asc.c_oAscPageOrientation.PageLandscape !== setup.asc_getOrientation(), "width": setup.asc_getWidth(), "height": setup.asc_getHeight(),
			"across": setup.asc_getFitToWidth() || 0, "down": setup.asc_getFitToHeight() || 0, "scale": setup.asc_getScale() || 100,
			"area": cellsOf(sheet, "Print_Area").map(nameOf).join(", "), "canAddArea": api.asc_CanAddPrintArea(),
			"rows": nameOf(titles.find((range) => isWhole(range, true))), "columns": nameOf(titles.find((range) => isWhole(range, false))),
			"frozenRows": nameOf(frozen(api, true)), "frozenColumns": nameOf(frozen(api, false)),
			"breaks": countOf(sheet.rowBreaks) + countOf(sheet.colBreaks), "isBreak": here["above"] || here["left"],
			"canBreak": (here.row > 0 && !here["above"]) || (here.col > 0 && !here["left"]),
			"gridPrinted": Boolean(options.asc_getGridLines()), "namesPrinted": Boolean(options.asc_getHeadings()),
			"gridShown": settings.asc_getShowGridLines(), "namesShown": settings.asc_getShowRowColHeaders(),
			"firstPage": own[FIRST_PAGE].get(options), "isOverFirst": 1 === setup.pageOrder, "blackPrinted": Boolean(setup.blackAndWhite),
			"sheets": sheetsOf(api, true).length
		};
	};

	const changes = {
		"left": (sheet, value) => sheet.PagePrintOptions.asc_getPageMargins().asc_setLeft(value),
		"right": (sheet, value) => sheet.PagePrintOptions.asc_getPageMargins().asc_setRight(value),
		"top": (sheet, value) => sheet.PagePrintOptions.asc_getPageMargins().asc_setTop(value),
		"bottom": (sheet, value) => sheet.PagePrintOptions.asc_getPageMargins().asc_setBottom(value),
		"header": (sheet, value) => changeOwn(sheet, HEADER, value),
		"footer": (sheet, value) => changeOwn(sheet, FOOTER, value),
		"middleAcross": (sheet, value) => sheet.PagePrintOptions.asc_setHorizontalCentered(value),
		"middleDown": (sheet, value) => sheet.PagePrintOptions.asc_setVerticalCentered(value),
		"isUpright": (sheet, value) => sheet.PagePrintOptions.asc_getPageSetup().asc_setOrientation(value ? Asc.c_oAscPageOrientation.PagePortrait : Asc.c_oAscPageOrientation.PageLandscape),
		"width": (sheet, value) => sheet.PagePrintOptions.asc_getPageSetup().asc_setWidth(value),
		"height": (sheet, value) => sheet.PagePrintOptions.asc_getPageSetup().asc_setHeight(value),
		"gridPrinted": (sheet, value) => sheet.PagePrintOptions.asc_setGridLines(value),
		"namesPrinted": (sheet, value) => sheet.PagePrintOptions.asc_setHeadings(value),
		"gridShown": (sheet, value) => sheet.setDisplayGridlines(value),
		"namesShown": (sheet, value) => sheet.setDisplayHeadings(value),
		"firstPage": (sheet, value) => changeOwn(sheet, FIRST_PAGE, value),
		"isOverFirst": (sheet, value) => changeOwn(sheet, PAGE_ORDER, value ? 1 : 0),
		"blackPrinted": (sheet, value) => changeOwn(sheet, BLACK_ONLY, value)
	};
	/** How large the cells are on paper. */
	function changeSize(api, sheet, across, down, scale) {
		const view = api.wb.wsViews[sheet.getIndex()], setup = sheet.PagePrintOptions.asc_getPageSetup();
		if (view)
			return view.fitToWidthHeight(across, down, across || down ? undefined : scale);
		sheet.setFitToPage(Boolean(across || down)); // its view is made when it is opened, and finds the size itself then
		setup.asc_setFitToWidth(across);
		setup.asc_setFitToHeight(down);
		if (!across && !down)
			setup.asc_setScale(scale);
	}

	/**
	 * @param {object} change  names and values as sheetPages() has them. scale puts an end to across and down
	 * @param {boolean} isAll  for all sheets
	 */
	Daftar["changeSheetPages"] = function (api, change, isAll) {
		const now = Daftar["sheetPages"](api);
		inOneStep(() => sheetsOf(api, isAll).forEach(function (sheet) {
			Object.entries(changes).forEach(([key, put]) => key in change && put(sheet, change[key]));
			if ("scale" in change)
				changeSize(api, sheet, 0, 0, change["scale"]);
			else if ("across" in change || "down" in change)
				changeSize(api, sheet, "across" in change ? change["across"] : now["across"], "down" in change ? change["down"] : now["down"], now["scale"]);
		}));
		redraw(api);
	};
	/** Lines show where the pages end from now on. */
	function redraw(api) {
		const view = api.wb.getWorksheet();
		view.recalcPrintScale();
		view.changeViewPrintLines(true);
		view.updateSelection();
		view.draw();
	}

	/** @param {string|null} text  cells like "A1:C5, E1:F5". null: all of the sheet  @returns {boolean} false: these are no cells */
	Daftar["setPrintArea"] = function (api, text) {
		const view = api.wb.getWorksheet(), {set, clear} = Asc.c_oAscChangePrintAreaType;
		const ranges = null === text ? [] : text.split(/[,;]/).filter((part) => part.trim()).map((part) => rangeOf(view.model, part));
		if (null !== text && (!ranges.length || ranges.includes(null)))
			return false;
		view.changePrintArea(null === text ? clear : set, ranges.length ? ranges : undefined);
		redraw(api);
		return true;
	};
	Daftar["chosenCells"] = (api) => api.wbModel.getActiveWs().getSelection().ranges.map(nameOf).join(", ");
	Daftar["addPrintArea"] = function (api) {
		api.asc_ChangePrintArea(Asc.c_oAscChangePrintAreaType.add);
		redraw(api);
	};

	/** The rows and columns that stand on every page. Any cells in them will do. "": none. undefined: as before  @returns {boolean} false: these are no cells */
	Daftar["setPrintTitles"] = function (api, rows, columns) {
		const now = Daftar["sheetPages"](api), [across, down] = [columns === undefined ? now["columns"] : columns, rows === undefined ? now["rows"] : rows].map((text) => (text ? rangeOf(api.wbModel.getActiveWs(), text) : undefined));
		if (null === across || null === down)
			return false;
		// The engine would like to have an address with cells of both directions, whichever it takes.
		inOneStep(() => api.wb.getWorksheet()._changePrintTitles(across && new Asc.Range(across.c1, 0, across.c2, LAST_ROW).getAbsName(), down && new Asc.Range(0, down.r1, LAST_COLUMN, down.r2).getAbsName()));
		redraw(api);
		return true;
	};

	/** A new page begins at the active cell: with its row and its column, as far as they are not the first ones. */
	Daftar["addPageBreak"] = function (api) {
		const sheet = api.wbModel.getActiveWs(), here = breaksHere(sheet);
		inOneStep(function () {
			if (here.row > 0 && !here["above"])
				sheet.changeRowColBreaks(null, here.row, here.range, false, true);
			if (here.col > 0 && !here["left"])
				sheet.changeRowColBreaks(null, here.col, here.range, true, true);
		});
		redraw(api);
	};
	Daftar["removePageBreak"] = function (api) {
		const sheet = api.wbModel.getActiveWs(), here = breaksHere(sheet);
		inOneStep(function () {
			if (here["above"])
				sheet.changeRowColBreaks(here.row, null, here.range, false, true);
			if (here["left"])
				sheet.changeRowColBreaks(here.col, null, here.range, true, true);
		});
		redraw(api);
	};
	Daftar["removeAllPageBreaks"] = function (api) {
		inOneStep(() => api.wbModel.getActiveWs().resetAllPageBreaks());
		redraw(api);
	};

	// ---- above and below the pages ----

	const words = {
		"all": {"header": [(one) => one.getOddHeader(), (one, text) => one.setOddHeader(text), "H"], "footer": [(one) => one.getOddFooter(), (one, text) => one.setOddFooter(text), "F"]},
		"first": {"header": [(one) => one.getFirstHeader(), (one, text) => one.setFirstHeader(text), "HFIRST"], "footer": [(one) => one.getFirstFooter(), (one, text) => one.setFirstFooter(text), "FFIRST"]},
		"even": {"header": [(one) => one.getEvenHeader(), (one, text) => one.setEvenHeader(text), "HEVEN"], "footer": [(one) => one.getEvenFooter(), (one, text) => one.setEvenFooter(text), "FEVEN"]}
	};
	const PLACES = ["L", "C", "R"]; // of pictures, in the order in which the engine counts the three parts

	/** The engine's name of the picture in a part. @param {string} pages, side  as in words  @param {number} place  0: left, 1: middle, 2: right */
	const pictureName = (pages, side, place) => PLACES[place] + words[pages][side][2];
	const pictureOf = (sheet, name) => { const found = sheet.getLegacyDrawingHFById(name); return found ? found.obj.graphicObject : null; };

	/** Words with their codes, as the file has them, for {all, first, even}: {header, footer, pictures: heights of the pictures in mm, by "header0" to "footer2"}. */
	Daftar["pageWords"] = function (api) {
		const sheet = api.wbModel.getActiveWs(), {headerFooter} = sheet;
		const result = {
			"isFirstOther": Boolean(headerFooter.getDifferentFirst()), "isEvenOther": Boolean(headerFooter.getDifferentOddEven()),
			"withMargins": headerFooter.getAlignWithMargins(), "withScale": false !== headerFooter.getScaleWithDoc(), "usualSize": AscCommonExcel.g_oDefaultFormat.Font.getSize()
		};
		Object.entries(words).forEach(function ([pages, sides]) {
			result[pages] = {"pictures": {}};
			Object.entries(sides).forEach(function ([side, [get]]) {
				const data = get(headerFooter);
				result[pages][side] = data ? data.getStr() : "";
				PLACES.forEach(function (_, place) {
					const picture = pictureOf(sheet, pictureName(pages, side, place));
					if (picture)
						result[pages]["pictures"][side + place] = picture.getXfrmExtY();
				});
			});
		});
		return result;
	};

	/** The pictures of an opened file do not know their sheet, and a change of them could not be undone then. */
	function knowSheet(sheet) {
		if (sheet.legacyDrawingHF)
			sheet.legacyDrawingHF.ws = sheet;
	}
	/** Pictures for which the words have no place any more go. */
	function dropPictures(sheet) {
		const {picture} = Asc.c_oAscHeaderFooterField, gone = [];
		Object.entries(words).forEach(([pages, sides]) => Object.entries(sides).forEach(function ([side, [get]]) {
			const data = get(sheet.headerFooter), parser = new AscCommonExcel.HeaderFooterParser();
			parser.parse(data ? data.getStr() : "");
			PLACES.forEach(function (_, place) {
				const name = pictureName(pages, side, place);
				if (pictureOf(sheet, name) && !(parser.tokens[place] || []).some((token) => token && picture === token.field))
					gone.push(name);
			});
		}));
		if (gone.length) {
			knowSheet(sheet);
			sheet.removeLegacyDrawingHFPictures(gone);
		}
	}
	function changeWords(sheet, change) {
		const {headerFooter} = sheet;
		if ("isFirstOther" in change)
			headerFooter.setDifferentFirst(change["isFirstOther"]);
		if ("isEvenOther" in change)
			headerFooter.setDifferentOddEven(change["isEvenOther"]);
		if ("withMargins" in change) {
			// The engine takes null, which means yes, for the same as no, and changes nothing then.
			if (null === headerFooter.alignWithMargins)
				headerFooter.alignWithMargins = true;
			headerFooter.setAlignWithMargins(change["withMargins"]);
		}
		if ("withScale" in change)
			headerFooter.setScaleWithDoc(change["withScale"]);
		Object.entries(words).forEach(([pages, sides]) => Object.entries(sides).forEach(function ([side, [, set]]) {
			if (change[pages] && side in change[pages])
				set(headerFooter, change[pages][side] || null);
		}));
		dropPictures(sheet);
	}
	/** Gets the fonts of the words, and those for letters that they do not have. They are seen on the printed pages only. */
	function loadFonts(api) {
		const names = {}, text = Object.values(words).flatMap((sides) => Object.values(sides).map(([get]) => get(api.wbModel.getActiveWs().headerFooter))).map((data) => (data ? data.getStr() : "")).join("");
		api.wbModel.getActiveWs().headerFooter.getAllFonts(names);
		AscFonts.FontPickerByCharacter.checkText(text, api, () => api._loadFonts(names, function () {}));
	}
	/** @param {object} change  as pageWords() has it, only with what is new */
	Daftar["setPageWords"] = function (api, change, isAll) {
		inOneStep(() => sheetsOf(api, isAll).forEach((sheet) => changeWords(sheet, change)));
		loadFonts(api);
	};

	const PX = 25.4 / 96; // in mm
	/** Puts a picture, and nothing else, in the place of the one that was there. */
	function putPicture(sheet, name, url, width, height) {
		knowSheet(sheet);
		sheet.changeLegacyDrawingHFPictures({[name]: {src: url, Image: {width: width / PX, height: height / PX}}});
		// The engine takes whole mm only.
		const {spPr: {xfrm}} = pictureOf(sheet, name);
		xfrm.setExtX(width);
		xfrm.setExtY(height);
	}
	/**
	 * @param {Blob} picture
	 * @param {number} height  in mm, at most
	 * @param {object} change  the words with the place for it
	 */
	Daftar["addPagePicture"] = function (api, pages, side, place, picture, height, change, isAll) {
		return new Promise(function (resolve, reject) {
			AscCommon.UploadImageFiles([picture], "", "", "", "", "", "", function (error, urls) {
				if (!urls || !urls.length)
					return reject(new Error("no picture"));
				const name = AscCommon.g_oDocumentUrls.getImageLocal(urls[0]), address = AscCommon.getFullImageSrc2(name);
				api.ImageLoader.LoadImagesWithCallback([address], function () {
					const {Image: image} = api.ImageLoader.map_image_index[address] || {}, usual = image ? image.height * PX : height, now = Math.min(usual, height);
					inOneStep(() => sheetsOf(api, isAll).forEach(function (sheet) {
						putPicture(sheet, pictureName(pages, side, place), address, image ? image.width * PX * now / usual : height, now);
						changeWords(sheet, change);
					}));
					resolve();
				});
			});
		});
	};
	/** @param {number} height  in mm. The width goes with it */
	Daftar["sizePagePicture"] = function (api, pages, side, place, height, isAll) {
		const name = pictureName(pages, side, place);
		inOneStep(() => sheetsOf(api, isAll).forEach(function (sheet) {
			const picture = pictureOf(sheet, name);
			if (picture)
				putPicture(sheet, name, picture.getImageUrl(), picture.getXfrmExtX() * height / picture.getXfrmExtY(), height);
		}));
	};

	// The engine throws away all pictures that stand behind the one that goes.
	AscCommonExcel.CLegacyDrawingHF.prototype.removePicture = function ({id}) {
		this.drawings = this.drawings.filter((drawing) => drawing.id !== id);
	};
	// And without any picture it would write an empty drawing into the file.
	const {changePicture} = AscCommonExcel.CLegacyDrawingHF.prototype;
	AscCommonExcel.CLegacyDrawingHF.prototype.changePicture = function (...args) {
		changePicture.apply(this, args);
		if (this.ws && !this.drawings.length)
			this.ws.legacyDrawingHF = null;
	};
})();
