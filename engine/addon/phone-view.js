// The phone view of a document: the engine's reading layout, which breaks the lines at the edge of
// the screen. The engine made it for reading only. Tables and indents get as narrow as the screen
// asks for, and whatever changes the document would write these widths into the file. So everything
// that changes or copies something gets the widths of the printed page here.
// Compiled together with the engine.
(function (window) {
	const Daftar = window["Daftar"];
	let on = false;

	// ---- the view ----

	const PIXELS_PER_MM = 4.5; // letters of 11 points get 17 pixels high
	const EDGE = 5; // mm beside the lines, as wide on the screen with larger letters
	let width = 0; // that the lines are made for, in pixels
	let letters = 1; // so many times as large as usual

	function setLayout(api) {
		const logicDocument = api.WordControl.m_oLogicDocument;
		width = api.HtmlElement.clientWidth;
		// Pages of the usual shape. In lower ones tables and pictures would get smaller, too.
		const reading = logicDocument.Layouts.Read, columns = width / PIXELS_PER_MM / letters, edge = EDGE / letters;
		reading.Set(columns, columns * 297 / 210, 1);
		AscCommon.ExecuteNoHistory(() => reading.SectPr.SetPageMargins(edge, edge, edge, edge), logicDocument);
		logicDocument.Layout = on ? logicDocument.Layouts.Read : logicDocument.Layouts.Print;
	}

	/** The engine sets its own margins again in there. */
	function inReadMode(logicDocument) {
		const {Layout: reading} = logicDocument, set = reading.Set;
		reading.Set = () => {};
		try {
			logicDocument.SetDocumentReadMode(reading.W, reading.H, 1);
		} finally {
			reading.Set = set;
		}
	}

	function show(api) {
		const logicDocument = api.WordControl.m_oLogicDocument;
		if (on)
			logicDocument.EndHdrFtrEditing(true); // headers and footers are not shown in it, so nobody can go on in one
		setLayout(api);
		api.WordControl.m_oDrawingDocument.m_bUpdateAllPagesOnFirstRecalculate = true;
		if (on)
			inReadMode(logicDocument);
		else
			logicDocument.SetDocumentPrintMode();
		api.zoomFitToWidth();
	}

	// The first layout of the document is already the right one.
	const Api = window["Asc"]["asc_docs_api"];
	const openEnd = Api.prototype._openDocumentEndCallback;
	Api.prototype._openDocumentEndCallback = function () {
		if (on && !this.isDocumentLoadComplete && this.WordControl && this.WordControl.m_oLogicDocument)
			setLayout(this);
		return openEnd.apply(this, arguments);
	};

	// The engine looks for the section of the page, and the phone's own page is in none: every page had the number 0.
	const numberOfPage = CDocument.prototype.Get_SectionPageNumInfo2;
	CDocument.prototype.Get_SectionPageNumInfo2 = function (page) {
		const info = numberOfPage.apply(this, arguments);
		return on && info.Invalid && this.Pages[page] ? {FirstPage: 1, CurPage: page + 1, SectIndex: 0} : info;
	};

	// The notes have the numbers that their section asks for. The phone's own page knows nothing of it.
	for (const {prototype: reference} of [AscWord.CRunFootnoteReference, AscWord.CRunEndnoteReference]) {
		const update = reference.UpdateNumber;
		reference.UpdateNumber = function (state) {
			const {Paragraph: paragraph} = state, section = on && paragraph && paragraph.GetLogicDocument().SectionsInfo.GetSectPrByElement(paragraph);
			if (!section)
				return update.apply(this, arguments);
			state.GetSectPr = () => section;
			try {
				return update.apply(this, arguments);
			} finally {
				delete state.GetSectPr;
			}
		};
	}

	const resize = Daftar["resize"];
	Daftar["resize"] = function (api) {
		if (on && width !== api.HtmlElement.clientWidth)
			show(api);
		resize(api);
	};

	Daftar["setPhoneView"] = function (api, value) {
		if (on === value)
			return;
		on = value;
		if (api.isDocumentLoadComplete) {
			show(api);
			resize(api); // brings the caret back into view
		}
	};

	Daftar["isPhoneView"] = function () { return on; };

	// ---- larger letters ----

	const LEAST = 0.5, MOST = 3;

	/** In percent of the usual size. */
	Daftar["letterSize"] = () => Math.round(letters * 100);
	/**
	 * The lines are made anew, so they still end at the edge of the screen. The one that is `y` pixels below the top of what
	 * is seen stays there.
	 */
	Daftar["setLetterSize"] = function (api, percent, y) {
		const {WordControl: control} = api, logicDocument = control.m_oLogicDocument, drawing = control.m_oDrawingDocument;
		letters = Math.min(MOST, Math.max(LEAST, percent / 100));
		if (!on || !api.isDocumentLoadComplete)
			return;
		const place = drawing.ConvertCoordsFromCursor2(control.X, control.Y + (y || 0));
		const line = logicDocument.GetDocumentPositionByXY(place.Page, 0, place.Y);
		const topOf = ({Page: page, Y: top}) => drawing.ConvertCoordsToCursor(0, top, page).Y;
		const before = line && topOf(logicDocument.private_GetXYByDocumentPosition(line));
		show(api);
		if (line) {
			// Most pages are laid out only later. The engine scrolls no further than to the last one it has counted.
			if (drawing.m_lPagesCount < drawing.m_lCountCalculatePages) {
				drawing.m_lPagesCount = drawing.m_lCountCalculatePages;
				control.CalculateDocumentSize();
			}
			const mm = before * g_dKoef_pix_to_mm * 100 / control.m_nZoomValue;
			logicDocument.ViewPosition = {AnchorPos: line, AlignTop: true, Distance: mm, Type: AscWord.ViewPositionType.Common};
			logicDocument.CheckViewPosition();
		}
		api.sync_zoomChangeCallback(control.m_nZoomValue, control.m_nZoomType);
	};

	/** How far two fingers can go, in percent of the engine's zoom. */
	AscCommon.CMobileTouchManager.prototype.CheckZoomCriticalValues = function () {
		const fit = this.Api.WordControl.calculate_zoom_FitToWidth();
		this.ZoomValueMin = Math.max(5, fit * (on ? LEAST / letters : 0.4));
		this.ZoomValueMax = on ? fit * MOST / letters : 500;
	};

	// Two fingers enlarge the picture of the page while they move. When one is lifted the letters get that size, and the line
	// that was between them stays there.
	const touchManager = AscCommon.CMobileTouchManager.prototype, touchEnd = touchManager.mainOnTouchEnd;
	touchManager.mainOnTouchEnd = function () {
		const fingers = Object.values(this.pointerTouchesCoords), {WordControl: control} = this.Api;
		const result = touchEnd.apply(this, arguments), larger = control.m_nZoomValue / control.calculate_zoom_FitToWidth();
		if (on && fingers.length === 2 && Math.abs(larger - 1) > 0.02)
			Daftar["setLetterSize"](this.Api, Math.round(letters * larger * 10) * 10, (fingers[0].Y + fingers[1].Y) / 2 - control.Y);
		return result;
	};

	// Does something with the pages as they are printed, all of them laid out.
	Daftar["inPageView"] = function (api, action) {
		const wasOn = on, logicDocument = api.WordControl.m_oLogicDocument;
		on = false;
		try {
			if (wasOn) {
				api.WordControl.m_oDrawingDocument.m_bUpdateAllPagesOnFirstRecalculate = true;
				logicDocument.SetDocumentPrintMode();
			}
			logicDocument.RecalculateAllAtOnce(true);
			return action();
		} finally {
			on = wasOn;
			if (on) {
				show(api);
				resize(api);
			}
		}
	};

	// ---- indents ----

	let changing = false; // the document is being changed or copied, but not laid out

	function during(value, action) {
		const before = changing;
		changing = value;
		try {
			return action();
		} finally {
			changing = before;
		}
	}

	const startAction = CDocument.prototype.StartAction;
	CDocument.prototype.StartAction = function () {
		startAction.apply(this, arguments);
		changing = true;
	};
	const finalizeAction = CDocument.prototype.FinalizeAction;
	CDocument.prototype.FinalizeAction = function () {
		if (!this.Action.Depth)
			changing = false;
		return finalizeAction.apply(this, arguments);
	};
	const recalculate = CDocument.prototype.private_Recalculate;
	CDocument.prototype.private_Recalculate = function () {
		return during(false, () => recalculate.apply(this, arguments));
	};

	function inPrintLayout(element, action) {
		const logicDocument = element.GetLogicDocument();
		const layout = logicDocument.Layout;
		logicDocument.Layout = logicDocument.Layouts.Print;
		try {
			return action();
		} finally {
			logicDocument.Layout = layout;
		}
	}

	/** Runs an action that draws something of its own, not in the measure of the phone view. */
	Daftar["asPrinted"] = (document, action) => inPrintLayout({GetLogicDocument: () => document}, action);

	const paragraphPr = Paragraph.prototype.Get_CompiledPr2;
	Paragraph.prototype.Get_CompiledPr2 = function (copy) {
		const pr = paragraphPr.call(this, copy);
		if (!on || !changing || !this.Parent || !this.GetLogicDocument())
			return pr;
		return inPrintLayout(this, () => this.Internal_CompileParaPr2());
	};
	// The buttons show the distances that the printed page has.
	const calculatedPr = CDocument.prototype.GetCalculatedParaPr;
	CDocument.prototype.GetCalculatedParaPr = function () {
		return during(true, () => calculatedPr.apply(this, arguments));
	};
	const tablePr = CTable.prototype.Get_CompiledPr;
	CTable.prototype.Get_CompiledPr = function (copy) {
		const pr = tablePr.call(this, copy);
		if (!on || !changing || !this.Parent || !this.GetLogicDocument())
			return pr;
		const compiled = this.CompiledPr.Pr; // stays the same until the table changes
		compiled.onPage = compiled.onPage || inPrintLayout(this, () => this.Internal_Compile_Pr().TablePr);
		return Object.assign({}, pr, {TablePr: copy === false ? compiled.onPage : compiled.onPage.Copy()});
	};

	// ---- tables ----

	// The width of the place on the printed page in which a paragraph or a table stands.
	function widthOnPage(element) {
		const logicDocument = element.GetLogicDocument();
		let place = element.GetParent();
		while (place.IsBlockLevelSdtContent())
			place = place.Parent.GetParent();
		const cell = place.IsTableCellContent(true);
		if (cell)
			return cellWidthOnPage.call(cell.GetTable(), cell);
		if (place !== logicDocument) // a text box
			return (place.XLimit - place.X) / element.getLayoutScaleCoefficient();
		const sectPr = logicDocument.GetSections().GetSectPrByElement(element);
		return 1 < sectPr.GetColumnCount() ? sectPr.GetMinColumnWidth() : sectPr.GetContentFrameWidth();
	}

	// The page numbers of a table of contents stand at the right edge of the page. Such tabs come nearer, as the edge does.
	const placeOfTab = Paragraph.prototype.private_RecalculateGetTabPos;
	Paragraph.prototype.private_RecalculateGetTabPos = function (state, X, pr, page, isNumbering) {
		const isFixed = ({Value: kind}) => kind === tab_Left || kind === tab_Clear, tabs = pr.Tabs.Tabs;
		if (on && this.GetLogicDocument() && this.GetParent() && !tabs.every(isFixed)) {
			const place = this.GetPageContentFrame(page), part = (place.XLimit - place.X) / widthOnPage(this), nearer = new CParaTabs();
			nearer.Tabs = tabs.map((tab) => (isFixed(tab) ? tab : new CParaTab(tab.Value, tab.Pos * part, tab.Leader)));
			pr = Object.assign(Object.create(Object.getPrototypeOf(pr)), pr, {Tabs: nearer});
		}
		return placeOfTab.call(this, state, X, pr, page, isNumbering);
	};

	// Runs a function of a table while the table has the widths of the printed page.
	function withPageWidths(action) {
		return function () {
			if (!on || this.hasPageWidths || !this.Parent || !this.GetLogicDocument())
				return action.apply(this, arguments);
			const range = this.TableWidthRange, sum = this.TableSumGrid, columns = this.TableGridCalc;
			const X = this.X || 0, XLimit = this.XLimit;
			this.XLimit = X + widthOnPage(this);
			this.TableWidthRange = this.XLimit - X;
			this.hasPageWidths = true;
			try {
				return during(true, () => inPrintLayout(this, () => {
					this.RecalcInfo.TableGrid = true;
					this.private_RecalculateGrid({X: X, Y: this.Y, XLimit: this.XLimit, YLimit: this.YLimit});
					const onPage = this.TableSumGrid;
					const result = action.apply(this, arguments);
					if (onPage === this.TableSumGrid) {
						this.TableSumGrid = sum;
						this.TableGridCalc = columns;
					}
					return result;
				}));
			} finally {
				this.hasPageWidths = false;
				this.XLimit = XLimit;
				this.TableWidthRange = range;
				this.RecalcInfo.TableGrid = true; // the next layout begins with the widths of the file
			}
		};
	}

	/** Runs an action while the table has the widths that it has on paper. */
	Daftar["withPageWidths"] = (table, action) => withPageWidths(action).call(table);

	// What a cell's content needs is remembered until the next layout. It differs between the views.
	const contentWidth = CTableCell.prototype.RecalculateMinMaxContentWidth;
	CTableCell.prototype.RecalculateMinMaxContentWidth = function () {
		const logicDocument = this.GetTable().GetLogicDocument();
		if (logicDocument && this.measuredIn !== logicDocument.Layout) {
			this.measuredIn = logicDocument.Layout;
			this.CachedMinMax.RecalcId = -1;
		}
		return contentWidth.apply(this, arguments);
	};

	const cellWidthOnPage = withPageWidths(function (cell) {
		const margins = cell.GetMargins();
		return cell.GetCalculatedW() - margins.Left.W - margins.Right.W;
	});

	const Table = CTable.prototype;
	Table.AddTableColumn = withPageWidths(Table.AddTableColumn);
	Table.RemoveTableColumn = withPageWidths(Table.RemoveTableColumn);
	Table.RemoveTableCells = withPageWidths(Table.RemoveTableCells);
	Table.MergeTableCells = withPageWidths(Table.MergeTableCells);
	Table.SplitTableCells = withPageWidths(Table.SplitTableCells);
	Table.DistributeColumns = withPageWidths(Table.DistributeColumns);
	Table.SetColumnWidth = withPageWidths(Table.SetColumnWidth);
	Table.Set_Props = withPageWidths(Table.Set_Props);
	Table.GetSelectedContent = withPageWidths(Table.GetSelectedContent);

	// A new table fills the place in which it stands.
	let newWidth = 0;
	const addTable = CDocument.prototype.controller_AddInlineTable;
	CDocument.prototype.controller_AddInlineTable = function () {
		newWidth = on ? widthOnPage(this.Content[this.CurPos.ContentPos]) : 0;
		try {
			return addTable.apply(this, arguments);
		} finally {
			newWidth = 0;
		}
	};
	const pageFields = CDocument.prototype.Get_PageFields;
	CDocument.prototype.Get_PageFields = function () {
		const fields = pageFields.apply(this, arguments);
		if (newWidth)
			fields.XLimit = fields.X + newWidth;
		return fields;
	};
	const addInnerTable = CDocumentContent.prototype.AddInlineTable;
	CDocumentContent.prototype.AddInlineTable = function () {
		const XLimit = this.XLimit;
		if (on)
			this.XLimit = this.X + widthOnPage(this.Content[this.CurPos.ContentPos]);
		try {
			return addInnerTable.apply(this, arguments);
		} finally {
			this.XLimit = XLimit;
		}
	};

	const insertTableContent = withPageWidths(Table.InsertTableContent);
	Table.InsertTableContent = function (cell, row, table) {
		return withPageWidths(() => insertTableContent.call(this, cell, row, table)).call(table);
	};

	// ---- copying for other apps ----

	const copy = Daftar["copy"];
	Daftar["copy"] = function (api, cut) {
		return during(true, () => copy(api, cut));
	};
	const Html = AscCommon.CopyProcessor.prototype;
	const paragraphStyle = Html.Commit_pPr;
	Html.Commit_pPr = function (paragraph) {
		const compiled = paragraph.CompiledPr.Pr;
		paragraph.CompiledPr.Pr = paragraph.Get_CompiledPr2(false);
		try {
			return paragraphStyle.apply(this, arguments);
		} finally {
			paragraph.CompiledPr.Pr = compiled;
		}
	};
	const copyTable = Html.CopyTable;
	Html.CopyTable = function (target, table, rows) {
		return withPageWidths(() => copyTable.call(this, target, table, rows)).call(table);
	};

	// ---- drawings that are smaller here ----

	// The engine measures a path without a size of its own, as the lines of a SmartArt and shapes drawn by hand have it, always as large as on paper.
	const {Path: {prototype: path}, Geometry: {prototype: geometry}} = AscFormat, placeOf = path.calculateCommandCoord, measure = geometry.Recalculate, MM = 1 / 36000;
	let scale = 1;
	path.calculateCommandCoord = function (guides, formula, times, unit) {
		return placeOf.call(this, guides, formula, times, unit === MM ? MM * scale : unit);
	};
	geometry.Recalculate = function (width, height, isNew) {
		const owner = this.parent, shape = owner && !owner.getScaleCoefficient ? owner.parent : owner, before = scale;
		scale = shape && shape.getScaleCoefficient ? shape.getScaleCoefficient() : 1;
		try {
			measure.call(this, width, height, isNew);
		} finally {
			scale = before;
		}
	};
})(window);
