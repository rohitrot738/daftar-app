// What the menus "insert", "picture", "shape" and "chart" of a sheet need and the engine keeps to itself. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const SIZE = 50, SHARE = 0.6; // of a new shape: mm, and how much of what is seen it may cover at most
	const WIDEST = 0.9; // the same for letters with a look of their own
	const SMART = 127; // mm, the longer side of a SmartArt, as in Office
	const LEAST = 15; // mm of the sheet that count as seen, when nearly all that is seen stays in sight
	const PREVIEW = 210; // width of the picture of a chart that is offered, in px
	const MM = 3; // so the engine calls them

	const viewOf = (api) => api.wb.getWorksheet();
	const objectsOf = (api) => viewOf(api).objectRender;

	/** What is seen of the part of the sheet that moves, in mm as the places of drawings. */
	function seen(view) {
		const {c1, r1} = view.getVisibleRange(), objects = view.objectRender, mm = (px) => objects.convertMetric(px, 0, MM), pane = view.topLeftFrozenCell;
		const frozenWidth = pane ? view._getColLeft(pane.getCol0()) - view._getColLeft(0) : 0, frozenHeight = pane ? view._getRowTop(pane.getRow0()) - view._getRowTop(0) : 0;
		return {
			left: view.getRightToLeft() ? view.ConvertXYToLogic(0, 0).X : view.getCellLeft(c1, MM) - mm(view.cellsLeft), top: view.getCellTop(r1, MM) - mm(view.cellsTop),
			width: Math.max(LEAST, mm(objects.getContextWidth() - view.cellsLeft - frozenWidth)), height: Math.max(LEAST, mm(objects.getContextHeight() - view.cellsTop - frozenHeight))
		};
	}

	Daftar["seenOfSheet"] = (api) => seen(viewOf(api)); // for the other files here

	const BESIDE = 3; // mm that are left beside a drawing that is brought into view

	/** Scrolls until the chosen drawing is seen, or its upper part, after a menu or the keyboard has covered it. */
	Daftar["bringDrawing"] = function (api) {
		const view = viewOf(api), [first] = view.objectRender.controller.selectedObjects, pane = view.topLeftFrozenCell;
		if (!first || pane && first.bounds.t < view.getCellTop(pane.getRow0(), MM))
			return; // or it is in what stays in sight
		const {top, height} = seen(view), above = first.bounds.t - BESIDE - top, below = first.bounds.b + BESIDE - top - height, way = above < 0 ? above : Math.max(0, Math.min(above, below));
		if (way < -BESIDE || way > 2 * BESIDE) // it goes by rows, never quite as far: else the sheet would move a little each time
			view.scrollVertical(view.objectRender.convertMetric(way, MM, 0) / view.getVScrollStep());
	};

	/** Makes a shape in the middle of what is seen of the sheet. */
	function makeShape(api, preset) {
		const view = viewOf(api), {controller} = view.objectRender, room = seen(view);
		const extents = AscFormat.fGetDefaultShapeExtents(preset), scale = Math.min(SIZE / Math.max(extents.x, extents.y), room.width * SHARE / extents.x, room.height * SHARE / extents.y);
		const width = extents.x * scale, height = extents.y * scale, X = room.left + (room.width - width) / 2, Y = room.top + (room.height - height) / 2;
		controller.resetSelection();
		const track = new AscFormat.NewShapeTrack(preset, X, Y, controller.getTheme(), null, null, null, 0);
		track.track({}, X + width, Y + height);
		const shape = track.getShape(false, controller.getDrawingDocument(), null);
		shape.setWorksheet(view.model);
		shape.addToDrawingObjects(undefined, AscCommon.c_oAscCellAnchorType.cellanchorTwoCell);
		shape.checkDrawingBaseCoords();
		shape.select(controller, 0);
		return shape;
	}
	function show(api) {
		objectsOf(api).controller.startRecalculate();
		viewOf(api).setSelectionShape(true);
	}

	// The engine put a SmartArt where it would lie on a slide, and as large.
	const addSmartArt = Asc.spreadsheet_api.prototype._createSmartArt;
	Asc.spreadsheet_api.prototype._createSmartArt = function (smart) {
		const room = seen(viewOf(this)), {xfrm} = smart.spPr;
		smart.fitForSizes(Math.min(SMART, room.height * WIDEST), Math.min(SMART, room.width * WIDEST));
		xfrm.setOffX(room.left + (room.width - xfrm.extX) / 2);
		xfrm.setOffY(room.top + (room.height - xfrm.extY) / 2);
		addSmartArt.call(this, smart);
	};

	/** Adds a shape in the middle of what is seen of the sheet, and chooses it. The next letters go into a box for text. */
	Daftar["addShape"] = function (api, preset) {
		History.Create_NewPoint();
		History.StartTransaction();
		const shape = makeShape(api, preset);
		show(api);
		History.EndTransaction();
		if ("textRect" === preset)
			writeIn(api, shape);
	};
	function writeIn(api, shape) {
		const {controller} = objectsOf(api);
		controller.selection.textSelection = shape;
		shape.getDocContent().MoveCursorToEndPos(false);
		controller.updateSelectionState();
		viewOf(api).setSelectionShape(true);
	}

	/** Puts a new one in the middle of what is seen. It begins where that begins if it is higher, as when a menu covers much of the sheet. */
	function toMiddle(drawing, room) {
		const {xfrm} = drawing.spPr;
		xfrm.setOffX(room.left + (room.width - xfrm.extX) / 2);
		xfrm.setOffY(Math.max(room.top, room.top + (room.height - xfrm.extY) / 2));
		drawing.checkDrawingBaseCoords();
	}

	/** Adds letters with a look of their own in the middle of what is seen, small enough to be seen as a whole. */
	Daftar["addWordArt"] = function (api, number) {
		const view = viewOf(api), objects = view.objectRender, room = seen(view);
		History.Create_NewPoint();
		History.StartTransaction();
		objects.addTextArt(number);
		const [letters] = objects.controller.getSelectedArray(), share = room.width * WIDEST / letters.spPr.xfrm.extX;
		if (share < 1) {
			const {FontSize} = objects.controller.getParagraphTextPr();
			objects.controller.setCellFontSize(Math.floor(FontSize * share));
			letters.recalculate();
		}
		toMiddle(letters, room);
		show(api);
		History.EndTransaction();
	};

	// ---- new charts ----

	/** Puts a chart that the engine has made in the middle of what is seen, no wider than that, and chooses it. */
	function putChart(api, chart) {
		const view = viewOf(api), objects = view.objectRender, room = seen(view);
		History.Create_NewPoint();
		History.StartTransaction();
		objects.controller.resetSelection(); // else the chosen chart would become this one
		objects.addChartSpace(chart);
		const [added] = objects.controller.getSelectedArray(), {xfrm} = added.spPr, share = room.width * WIDEST / xfrm.extX;
		if (share < 1) {
			xfrm.setExtX(xfrm.extX * share);
			xfrm.setExtY(xfrm.extY * share);
		}
		toMiddle(added, room);
		show(api);
		History.EndTransaction();
	}

	/**
	 * Does something as if the cells for a chart were chosen: instead of a single one the table around it, as in Excel, and of whole columns only the part down to the last
	 * numbers, else the chart would have a million points.
	 */
	function withCellsForChart(api, action) {
		const sheet = viewOf(api).model, chosen = sheet.selectionRange, last = {row: Math.max(sheet.getRowsCount() - 1, 0), column: Math.max(sheet.getColsCount() - 1, 0)};
		const cut = ({r1, c1, r2, c2}) => new Asc.Range(c1, r1, AscCommon.gc_nMaxCol0 === c2 ? Math.max(c1, last.column) : c2, AscCommon.gc_nMaxRow0 === r2 ? Math.max(r1, last.row) : r2);
		sheet.selectionRange = chosen.clone();
		sheet.selectionRange.ranges = 1 === chosen.ranges.length && chosen.ranges[0].isOneCell() ? [sheet.autoFilters.expandRange(chosen.ranges[0], true)] : chosen.ranges.map(cut);
		try {
			return action();
		} finally {
			sheet.selectionRange = chosen;
		}
	}

	/** Are there any in the chosen cells, or in the table around the only one? */
	Daftar["hasNumbers"] = (api) => withCellsForChart(api, function () {
		let isThere = false;
		for (const range of viewOf(api).getRangesForCharts() || [])
			range._foreachNoEmpty(function (cell) {
				isThere = isThere || null !== cell.getNumberValue();
				return isThere || undefined; // anything else than undefined ends it
			});
		return isThere;
	});

	/** A chart of the chosen cells, or of the table around the only one. false: there are no numbers in them. */
	Daftar["addChart"] = function (api, type) {
		if (!Daftar["hasNumbers"](api))
			return false;
		const charts = withCellsForChart(api, () => api.asc_getChartData(type)); // the rows as its series, and the columns
		if (!charts || !charts.length)
			return false;
		const count = (chart) => chart.getAllSeries().length;
		putChart(api, charts.reduce((best, chart) => count(chart) <= count(best) ? chart : best)); // so does Excel: few series with many points
		return true;
	};

	/** Pictures of the charts that suit the numbers in the chosen cells. */
	Daftar["chartsThatSuit"] = (api) => Object.values(withCellsForChart(api, () => api.asc_getRecommendedChartData()) || {}).flat()
		.map((chart) => ({"type": chart.getChartType(), "picture": chart.asc_getPreview(PREVIEW, PREVIEW * 0.6), "add": () => putChart(api, chart)}));

	/** Adds a written equation, like a^2+b^2=c^2 or \frac{a}{b}, in the form that it has in books. */
	Daftar["addEquation"] = (api, text) => Daftar["withMathFont"](api, function () {
		const objects = objectsOf(api), before = api.getMathInputType();
		History.Create_NewPoint();
		History.StartTransaction();
		api.asc_SetMathInputType(text.includes("\\") ? Asc.c_oAscMathInputType.LaTeX : Asc.c_oAscMathInputType.Unicode);
		objects.addMath();
		objects.controller.enterText(Array.from(text, (letter) => letter.codePointAt(0))); // the function of the api writes nothing while a field of the menu is in use
		objects.convertMathView(false, true);
		api.asc_SetMathInputType(before);
		History.EndTransaction();
	});

	// ---- all drawings of the sheet ----

	const kindOf = (shape) => shape.isChart() ? "chart" : AscDFH.historyitem_type_SlicerView === shape.getObjectType() ? "slicer" : shape.isImage() ? "picture" : shape.isSmartArtObject() ? "smartArt" : shape.isGroup() ? "group" : "shape";
	function textIn(shape) {
		if (shape.isGroup())
			return shape.spTree.map(textIn).filter(Boolean).join(" ");
		const content = shape.getDocContent && shape.getDocContent();
		return content ? content.GetText({}).trim() : "";
	}
	const drawingsOf = (api) => objectsOf(api).getDrawingObjects().map(({graphicObject}) => graphicObject).filter((one) => one && !one.bDeleted);

	/**
	 * The pictures, shapes and charts of the open sheet, from the lowest to the uppermost.
	 * @returns {{id, kind, title, text, floats, isChosen, turn, name, isHidden}[]}  turn: the how-many-eth of the chosen ones, from 0;  kind: "picture", "shape", "chart", "slicer", "smartArt" or "group"
	 */
	Daftar["drawings"] = function (api) {
		const chosen = objectsOf(api).controller.selectedObjects;
		return drawingsOf(api).map((one) => ({"id": one.Get_Id(), "kind": kindOf(one), "title": one.getTitle() || one.getDescription() || "", "text": textIn(one).slice(0, 60), "floats": true, "isChosen": chosen.includes(one), "turn": chosen.indexOf(one), "name": Daftar["nameOfDrawing"](one), "isHidden": Daftar["isSwitchedOff"](one)}));
	};

	/** Chooses these of them, one after the other, and nothing else. Without any of them the cells are chosen again. */
	Daftar["chooseDrawings"] = function (api, ids) {
		const view = viewOf(api), {controller} = view.objectRender, all = drawingsOf(api), drawings = ids.map((id) => all.find((one) => id === one.Get_Id())).filter(Boolean);
		if (!drawings.length) {
			view._endSelectionShape();
			return api.wb._onWSSelectionChanged();
		}
		controller.resetSelection();
		Daftar["fromList"](() => drawings.forEach((one) => controller.selectObject(one, 0)));
		view.setSelectionShape(true);
		controller.updateSelectionState();
		controller.updateOverlay();
	};

	/** What is chosen as a picture: the address of a PNG, or null. */
	Daftar["drawingAsPicture"] = function (api) {
		const chosen = objectsOf(api).controller.getSelectedArray();
		return chosen.length ? Daftar["pictureOf"](chosen) : null;
	};
})();
