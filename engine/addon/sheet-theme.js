// The theme of a workbook, for the menu "page layout". The engine can change its colours. Here come its fonts: the letters
// of the cells have to follow them. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	/** Runs an action when the letters of these fonts are here. */
	function withFonts(api, names, action) {
		const fonts = {};
		names.filter(Boolean).forEach((name) => { fonts[name] = 1; });
		api._loadFonts(fonts, action);
	}

	Daftar["themeColours"] = (api) => Daftar["coloursOf"](api, api.wbModel.theme);
	Daftar["themeFonts"] = (api) => Daftar["fontsOf"](api.wbModel.theme);

	// ---- the letters in the cells ----

	/** All that say in the workbook how letters look, and take their font from the theme. */
	function followers(book) {
		const fonts = new Set(Object.values(AscCommonExcel.g_StyleCache.fonts.vals));
		fonts.add(AscCommonExcel.g_oDefaultFormat.Font).add(AscCommonExcel.g_oDefaultFormat.xfs.font);
		book.CellStyles.CustomStyles.concat(book.CellStyles.DefaultStyles).forEach(({xfs}) => xfs && fonts.add(xfs.font));
		for (let i = 1; i <= book.sharedStrings.getCount(); ++i) { // the engine reads them when they are first needed
			const text = book.sharedStrings.get(i);
			if (Array.isArray(text))
				text.forEach(({format}) => fonts.add(format));
		}
		return [...fonts].filter((font) => font && null != font.scheme && Asc.EFontScheme.fontschemeNone !== font.scheme);
	}
	const namesBefore = new WeakMap(); // the fonts of a theme that was changed → a map of the names that all these had

	/** Gives the letters the fonts that the theme has now. After "undo" they get back what they had. */
	function follow(book) {
		const {fontScheme} = book.theme.themeElements, known = namesBefore.get(fontScheme), {fonts} = AscCommonExcel.g_StyleCache;
		followers(book).forEach(function (font) {
			const {latin} = Asc.EFontScheme.fontschemeMajor === font.scheme ? fontScheme.majorFont : fontScheme.minorFont;
			font.fn = (known && known.get(font)) || latin || font.fn;
			font._hash = undefined;
		});
		const all = Object.values(fonts.vals);
		fonts.vals = {};
		all.forEach((font) => { fonts.vals[font.getHash()] = font; });
	}

	/** Widths of columns are counted in digits of the usual font, and rows are as high as their letters. */
	function measureAnew(api) {
		const {wb} = api;
		wb._calcMaxDigitWidth();
		Object.values(wb.wsViews).forEach(function (view) {
			view.maxDigitWidth = wb.maxDigitWidth;
			view._initWorksheetDefaultWidth();
			view._initWorksheetDefaultWidthForPrint();
			view._updateRange(new Asc.Range(0, 0, AscCommon.gc_nMaxCol0, AscCommon.gc_nMaxRow0));
		});
		api.wbModel.aWorksheets.forEach(function ({Drawings}) {
			(Drawings || []).forEach(({graphicObject}) => graphicObject && graphicObject.handleUpdateTheme());
		});
		wb.recalculateDrawingObjects(null, true);
		wb.getWorksheet()._recalculate();
		wb.getWorksheet().draw();
		wb._onWSSelectionChanged();
	}

	let isAnew = false; // the theme has other fonts now, and the sheets do not show it yet
	const Theme = AscFormat.CTheme.prototype, refresh = Theme.Refresh_RecalcData;
	Theme.Refresh_RecalcData = function (change) {
		refresh.apply(this, arguments);
		if (change && AscDFH.historyitem_ThemeSetFontScheme === change.Type)
			isAnew = true;
	};
	const Undo = AscCommon.CHistory.prototype, endUndo = Undo.UndoRedoEnd;
	Undo.UndoRedoEnd = function () {
		const {workbook: book} = this, isWanted = isAnew;
		isAnew = false;
		if (isWanted)
			follow(book);
		endUndo.apply(this, arguments);
		if (isWanted)
			measureAnew(book.oApi);
	};

	/** @param {number|null} colours  their index  @param {object|null} fonts  like those of themeFonts() */
	Daftar["setTheme"] = function (api, colours, fonts) {
		const {wbModel: book} = api, {History} = AscCommon, {theme} = book;
		withFonts(api, fonts ? Object.values(fonts) : [], function () {
			History.Create_NewPoint();
			History.StartTransaction();
			if (null !== colours)
				api.asc_ChangeColorSchemeByIdx(colours);
			if (fonts) {
				namesBefore.set(theme.themeElements.fontScheme, new Map(followers(book).map((font) => [font, font.fn])));
				Daftar["putFonts"](theme, fonts);
				follow(book);
			}
			History.EndTransaction();
			if (fonts)
				measureAnew(api);
		});
	};
})();
