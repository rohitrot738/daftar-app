// What the menus "picture", "shape" and "chart" of a document need and the engine keeps to itself. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;

	const kindOf = (shape) => shape.isChart() ? "chart" : shape.isImage() ? "picture" : shape.isSmartArtObject() ? "smartArt" : shape.isGroup() ? "group" : "shape";
	function textIn(shape) {
		if (shape.isGroup())
			return shape.spTree.map(textIn).filter(Boolean).join(" ");
		const content = shape.getDocContent && shape.getDocContent();
		return content ? content.GetText({}).trim() : "";
	}
	/** The page that a drawing is on, or null if it is not shown. */
	const pageOf = (drawing) => AscFormat.isRealNumber(drawing.PageNum) ? drawing.PageNum : AscFormat.isRealNumber(drawing.pageIndex) ? drawing.pageIndex : null;

	/** All that stands in the text where the person is: the pages, or a header. */
	function drawingsOf(api) {
		const document = documentOf(api), header = docpostype_HdrFtr === document.GetDocPosType() ? document.HdrFtr.CurHdrFtr : null;
		return (header ? header.Content : document).GetAllDrawingObjects().filter(function (drawing) {
			const content = drawing.GetDocumentContent();
			return drawing.GraphicObj && content && (content.IsHdrFtr(true) || null) === header && !drawing.IsInForm() && drawing.IsUseInDocument();
		});
	}

	/**
	 * The pictures, shapes and charts of the text where the person is, in its order.
	 * floats: it has a place of its own on the page. Only those can be chosen together
	 * @returns {{id, kind, title, text, floats, isChosen, turn, name, isHidden}[]}  turn: the how-many-eth of the chosen ones, from 0;  kind: "picture", "shape", "chart", "smartArt" or "group"
	 */
	Daftar["drawings"] = function (api) {
		const chosen = documentOf(api).DrawingObjects.selectedObjects;
		return drawingsOf(api).map((drawing) => ({
			"id": drawing.GetId(), "kind": kindOf(drawing.GraphicObj), "title": drawing.docPr && (drawing.docPr.title || drawing.docPr.descr) || "",
			"text": textIn(drawing.GraphicObj).slice(0, 60), "floats": drawing_Anchor === drawing.DrawingType, "isChosen": chosen.includes(drawing.GraphicObj), "turn": chosen.indexOf(drawing.GraphicObj), "name": Daftar["nameOfDrawing"](drawing.GraphicObj), "isHidden": Daftar["isSwitchedOff"](drawing.GraphicObj)
		}));
	};

	/** Chooses these of them, one after the other, and nothing else. */
	Daftar["chooseDrawings"] = function (api, ids) {
		const document = documentOf(api), objects = document.DrawingObjects, all = drawingsOf(api), drawings = ids.map((id) => all.find((drawing) => id === drawing.GetId())).filter(Boolean);
		if (!drawings.length)
			return document.RemoveSelection();
		const header = drawings[0].GetDocumentContent().IsHdrFtr(true);
		objects.resetSelection();
		document.RemoveSelection();
		document.SetDocPosType(header ? docpostype_HdrFtr : docpostype_DrawingObjects);
		const contents = header ? [document, header.Content] : [document];
		if (header)
			header.Content.SetDocPosType(docpostype_DrawingObjects);
		for (const content of contents)
			content.Selection.Use = content.Selection.Start = true;
		document.Selection.Start = false;
		Daftar["fromList"](() => drawings.forEach((drawing) => objects.selectObject(drawing.GraphicObj, pageOf(drawing) || 0)));
		document.Document_UpdateInterfaceState();
		document.Document_UpdateSelectionState();
		objects.updateOverlay();
	};

	// To align or spread several, the engine puts them in the order in which they lie over each other, but not their sizes,
	// which it has counted before. So they have to be in that order from the beginning.
	const inOrder = (action) => function () {
		const group = this.selection.groupSelection, all = group ? group.arrGraphicObjects : this.getDrawingArray();
		(group || this).selectedObjects.sort((a, b) => all.indexOf(a) - all.indexOf(b));
		return action.apply(this, arguments);
	};
	const its = CGraphicObjects.prototype;
	its.putShapesAlign = inOrder(its.putShapesAlign);
	its.distributeHor = inOrder(its.distributeHor);
	its.distributeVer = inOrder(its.distributeVer);

	/** Does something while the drawings are as large as in print: the phone view shows them smaller, and lays out what is in them anew. */
	function atRealSize(drawings, action) {
		const places = drawings.map((one) => AscFormat.getParaDrawing(one)).filter((place) => place && 1 !== place.GetScaleCoefficient());
		const layOut = () => drawings.forEach((one) => { one.handleUpdateExtents(); one.recalculate(); });
		if (!places.length)
			return action();
		places.forEach((place) => { place.GetScaleCoefficient = () => 1; });
		try {
			layOut();
			return action();
		} finally {
			places.forEach((place) => { delete place.GetScaleCoefficient; });
			layOut();
		}
	}

	/** What is chosen as a picture: the address of a PNG, or null. */
	Daftar["drawingAsPicture"] = function (api) {
		const chosen = documentOf(api).DrawingObjects.getSelectedArray().map((one) => one.isObjectInSmartArt() ? one.group.group : one);
		return chosen.length ? atRealSize(chosen, () => Daftar["pictureOf"](chosen)) : null;
	};

	/**
	 * The document for a program that can't have charts, and pictures of them. In what is written, each has a name that no other drawing has.
	 * @param {function(): T} write
	 * @returns {{written: T, charts: {name: string, title: string, picture: string}[]}}  title: what it is called. picture: the address of a PNG
	 */
	Daftar["withChartPictures"] = function (api, write) {
		const all = documentOf(api).GetAllDrawingObjects().filter((one) => one.docPr && one.GraphicObj && one.GraphicObj.isChart());
		const charts = all.map(({docPr, GraphicObj: chart}, number) => ({"name": "daftar-chart-" + number, "title": docPr.name || "", "picture": atRealSize([chart], () => Daftar["pictureOf"]([chart]))}));
		const names = all.map((one) => one.docPr.name);
		all.forEach((one, number) => { one.docPr.name = charts[number]["name"]; });
		try {
			return {"written": write(), "charts": charts};
		} finally {
			all.forEach((one, number) => { one.docPr.name = names[number]; });
		}
	};

	// ---- taking a group or a SmartArt apart ----

	/** Whether the engine could take one of the chosen apart. One that stands in a line of the text, too: see ungroup. */
	Daftar["canUngroup"] = (api) => api.getGraphicController().selectedObjects.some((shape) => shape.canUnGroup());
	/** What stands in a line as a letter does gets a place of its own first, with the text above and below, for shapes have no line to stand in together. One step to undo. */
	Daftar["ungroup"] = function (api) {
		const apply = function (set) {
			const props = new Asc.asc_CImgProperty();
			set(props);
			api.ImgApply(props);
		};
		Daftar["inOneStep"](api.WordControl.m_oLogicDocument, function () {
			if (api.getGraphicController().selectedObjects.some((shape) => shape.parent && shape.parent.Is_Inline()))
				apply((props) => props.asc_putWrappingStyle(Asc.c_oAscWrapStyle2.TopAndBottom));
			apply((props) => props.asc_putGroup(-1));
		});
	};
})();
