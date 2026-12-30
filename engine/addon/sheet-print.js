// How a sheet is printed, where the engine does not do it like Excel: in which order the pages come, what number they have,
// the words above and below them, and all of it in black and white. Compiled together with sheets.
(function () {
	const View = AscCommonExcel.WorksheetView.prototype, Parser = AscCommonExcel.HeaderFooterParser.prototype;
	const setupOf = (sheet) => sheet.PagePrintOptions.asc_getPageSetup();

	// ---- the order of the pages ----

	const OVER_FIRST = 1; // else down first, and then to the right. The engine always goes to the right first
	const countPages = View._calcPagesPrint;
	View._calcPagesPrint = function (range, options, sheet, pages, ...rest) {
		const from = pages.length;
		countPages.call(this, range, options, sheet, pages, ...rest);
		if (OVER_FIRST === setupOf(this.model).pageOrder)
			return;
		const columns = new Map(); // the pages that stand below each other
		pages.splice(from).forEach(function (page) {
			const place = page.pageRange.c1 + "/" + (page.startOffset || 0);
			columns.set(place, [...(columns.get(place) || []), page]);
		});
		columns.forEach((below) => pages.push(...below));
	};

	// How large the cells are when they have to fit on some pages is found out anew for each printing. That is no change by
	// the person, which could be undone or would have to be saved.
	View.recalcPrintScale = function () {
		const setup = setupOf(this.model), across = setup.asc_getFitToWidth(), down = setup.asc_getFitToHeight(), scale = across || down ? this.calcPrintScale(across, down) : NaN;
		if (!isNaN(scale))
			setup.asc_setScale(scale, true);
	};

	// ---- their numbers ----

	/** They go on from sheet to sheet, unless one of them says where it begins. */
	function numberOf(book, pages, index) {
		let number = 0;
		for (let i = 0; i <= index; ++i) {
			const {useFirstPageNumber, firstPageNumber} = setupOf(book.getWorksheet(pages[i].indexWorksheet)), isFirst = !i || pages[i].indexWorksheet !== pages[i - 1].indexWorksheet;
			number = isFirst && useFirstPageNumber && null != firstPageNumber ? firstPageNumber : number + 1;
		}
		return number;
	}
	let number = null; // of the page that is being drawn
	let isBlack = false; // it is to have no colours

	const drawPage = View.drawForPrint;
	View.drawForPrint = function (ctx, page, index, pages) {
		number = page && pages ? numberOf(this.model.workbook, pages, index) : null;
		isBlack = Boolean(setupOf(this.model).blackAndWhite);
		try {
			return drawPage.apply(this, arguments);
		} finally {
			number = null;
			isBlack = false;
		}
	};
	const drawWords = View.drawHeaderFooter;
	View.drawHeaderFooter = function (ctx, page, index, count) {
		// All that the engine reads from the index is whether the page is the first one of its sheet, and whether its number is even.
		const isFirst = 0 === index && this.model.headerFooter.getDifferentFirst();
		return drawWords.call(this, ctx, page, null === number || isFirst ? index : number % 2 ? 2 : 1, count);
	};
	const fillIn = Parser.calculateTokens;
	Parser.calculateTokens = function (view, index, count, isForced) {
		fillIn.call(this, view, index, count, isForced);
		if (null === number)
			return;
		for (const part of this.tokens) {
			for (const token of part || []) {
				if (token && Asc.c_oAscHeaderFooterField.pageNumber === token.field)
					token._calculatedText = String(number);
			}
		}
	};

	// ---- the words above and below ----

	// The engine reads the end of an underlined text as if it began once more.
	const switched = Object.setPrototypeOf({
		line: null,
		get u() {
			return this.line;
		},
		set u(line) {
			this.line = this.line === line ? null : line;
		}
	}, AscCommonExcel.Font.prototype);
	const parse = Parser.parse;
	Parser.parse = function (text) {
		const {Font} = AscCommonExcel;
		AscCommonExcel.Font = function () {
			const font = new Font();
			delete font.u;
			return Object.setPrototypeOf(font, switched);
		};
		try {
			return parse.call(this, text);
		} finally {
			AscCommonExcel.Font = Font;
		}
	};

	// ---- black and white ----

	const BLACK = new AscCommon.CColor(0, 0, 0);
	let areCells = false; // they are being drawn, and not the names of the columns, which have a white background of their own
	const drawCells = View._drawCellsAndBorders;
	View._drawCellsAndBorders = function () {
		areCells = isBlack;
		try {
			return drawCells.apply(this, arguments);
		} finally {
			areCells = false;
		}
	};
	const {drawFillCell} = AscCommonExcel;
	AscCommonExcel.drawFillCell = function () {
		if (!areCells)
			drawFillCell.apply(this, arguments);
	};
	const Printer = AscCommonExcel.CPdfPrinter.prototype, {setFillStyle, setStrokeStyle} = Printer;
	Printer.setFillStyle = function (colour) {
		return setFillStyle.call(this, areCells ? BLACK : colour);
	};
	Printer.setStrokeStyle = function (colour) {
		return setStrokeStyle.call(this, areCells ? BLACK : colour);
	};
	const drawPart = View._drawHeaderFooter;
	View._drawHeaderFooter = function (ctx, page, data, ...rest) {
		const formats = isBlack ? data.parser.tokens.flatMap((part) => (part || []).map((token) => token.format)) : [], colours = formats.map((format) => format.c);
		formats.forEach((format) => { format.c = null; });
		drawPart.call(this, ctx, page, data, ...rest);
		formats.forEach((format, i) => { format.c = colours[i]; });
	};
})();
