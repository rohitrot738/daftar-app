// The pages of the open file as drawing commands. web/js/converter/core.js makes a PDF of them.
// Compiled together with the engine.
(function (window) {
	// The engine writes the address of a picture. Outside of this page only its name says which one it is.
	const nameOf = (address) => AscCommon.g_oDocumentUrls.getLocal(address) || address;

	const drawImage = AscCommon.CMetafile.prototype.drawImage;
	AscCommon.CMetafile.prototype.drawImage = function (address, x, y, w, h) {
		return drawImage.call(this, nameOf(address), x, y, w, h, true);
	};
	const fillWithPicture = AscCommon.CMetafile.prototype.put_brushTexture;
	AscCommon.CMetafile.prototype.put_brushTexture = function (address, mode) {
		return fillWithPicture.call(this, nameOf(address), mode);
	};

	// The names of the files with the app's fonts. The engine has one more, for its own signs, which is no file.
	window["Daftar"]["getFonts"] = () => AscFonts.g_font_files.map((file) => file.Id).filter((name) => /^\d+$/.test(name));

	// ---- how much a phone can take ----

	// bytes. The converter needs several times as much memory. A test makes it less.
	window["Daftar"]["mostOfPages"] = 64e6;

	const tooLong = () => Object.assign(new Error("too long for a PDF"), { "code": "tooLong" });

	const beginPage = AscCommon.CDocumentRenderer.prototype.BeginPage;
	AscCommon.CDocumentRenderer.prototype.BeginPage = function (...size) {
		if (this.Memory.GetCurPosition() > window["Daftar"]["mostOfPages"])
			throw tooLong();
		return beginPage.apply(this, size);
	};

	if (window["AscCommonExcel"] && AscCommonExcel.WorkbookView) {
		const view = AscCommonExcel.WorkbookView.prototype;
		// The engine leaves out what comes after so many pages, without a word.
		const countPages = view.calcPagesPrint;
		view.calcPagesPrint = function (...options) {
			const pages = countPages.apply(this, options);
			if (pages.arrPages.length >= AscCommonExcel.c_kMaxPrintPages)
				throw tooLong();
			return pages;
		};
		// The view must find its zoom again also after a fault.
		const withoutZoom = view._executeWithoutZoom;
		view._executeWithoutZoom = function (action) {
			let fault = null;
			const result = withoutZoom.call(this, () => {
				try {
					return action();
				} catch (error) {
					fault = error;
				}
			});
			if (fault)
				throw fault;
			return result;
		};
	}

	// ---- the pages ----

	/** All sheets, as the person has set up their pages. With options for asc_nativeGetPDF() the engine would press each onto one page, without header and footer. */
	function writeSheets(api) {
		const all = new Asc.asc_CAdjustPrint();
		all.asc_setPrintType(Asc.c_oAscPrintType.EntireWorkbook);
		all.asc_setIgnorePrintArea(false);
		window.AscDesktopEditor_PrintOptions = { advancedOptions: all };
		return api["asc_nativeGetPDF"]();
	}

	const MM_PER_DOT = 25.4 / 96;

	/** @param {string} name  the name of the file with its ending. A sheet can have it above or below its pages */
	window["Daftar"]["getPages"] = function (api, name) {
		if (api.DocInfo)
			api.DocInfo.asc_putTitle(name);
		const drawing = api.WordControl && api.WordControl.m_oDrawingDocument;
		if (!drawing)
			return window["Daftar"]["getContent"](() => writeSheets(api));
		const write = () => window["Daftar"]["getContent"](() => api["asc_nativeGetPDF"]({}));
		// What lies outside of a cell is cut off one dot beside it. How large a dot is must not depend on the zoom.
		const byZoom = drawing.GetMMPerDot;
		drawing.GetMMPerDot = (dots) => dots * MM_PER_DOT;
		try {
			return window["Daftar"]["inPageView"] ? window["Daftar"]["inPageView"](api, write) : write();
		} finally {
			drawing.GetMMPerDot = byZoom;
		}
	};
})(window);
