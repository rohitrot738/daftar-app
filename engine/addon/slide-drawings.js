// What the menus "picture", "shape" and "chart" of a presentation need and the engine keeps to itself. Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;
	const controllerOf = (api) => presentationOf(api).GetCurrentController(); // of the open slide, or of its notes. null: there is no slide
	const chosenOf = (api) => { const its = controllerOf(api); return its ? its.getSelectedArray() : []; }; // in a group: those that are chosen in it

	/** These drawings, and those in groups among them. */
	const allOf = (drawings) => drawings.flatMap((one) => (one.isGroup() ? allOf(one.spTree) : [one]));
	const nameOf = (drawing) => drawing.getCNvProps(); // what holds it

	/** The presentation for a program that can't have charts, and pictures of them: see drawing.js, which has the same for documents. */
	Daftar["withChartPictures"] = function (api, write) {
		const {Slides: slides, slideMasters: masters} = presentationOf(api), places = [...slides, ...masters.flatMap((master) => [master, ...master.sldLayoutLst])];
		const all = places.flatMap((place) => allOf(place.cSld.spTree)).filter((one) => one.isChart() && nameOf(one)), names = all.map((one) => nameOf(one).name);
		const charts = all.map((chart, number) => ({"name": "daftar-chart-" + number, "title": names[number] || "", "picture": Daftar["pictureOf"]([chart])}));
		all.forEach((one, number) => { nameOf(one).name = charts[number]["name"]; });
		try {
			return {"written": write(), "charts": charts};
		} finally {
			all.forEach((one, number) => { nameOf(one).name = names[number]; });
		}
	};

	// ---- all that lies on the open slide ----

	const kindOf = (one) => one.isChart() ? "chart" : one.isTable && one.isTable() ? "table" : one.isImage() ? "picture" : one.isSmartArtObject() ? "smartArt" : one.isGroup() ? "group" : "shape";
	function textIn(one) {
		if (one.isGroup())
			return one.spTree.map(textIn).filter(Boolean).join(" ");
		const content = one.getDocContent && one.getDocContent();
		return Daftar["linesOf"](content).replace(/\s+/g, " ");
	}
	const lyingOn = (api) => { const slide = presentationOf(api).GetCurrentSlide(); return slide ? slide.cSld.spTree : []; };

	/**
	 * From the lowest to the uppermost.
	 * @returns {{id, kind, title, text, floats, isChosen, turn, name, isHidden}[]}  turn: the how-many-eth of the chosen ones, from 0;  kind: "picture", "shape", "chart", "table", "smartArt" or "group"
	 */
	Daftar["drawings"] = function (api) {
		const its = controllerOf(api), chosen = its ? its.selectedObjects : [];
		return lyingOn(api).map((one) => ({
			"id": one.Get_Id(), "kind": kindOf(one), "title": one.getTitle() || one.getDescription() || "", "text": textIn(one).slice(0, 60), "floats": true, "isChosen": chosen.includes(one), "turn": chosen.indexOf(one), "name": Daftar["nameOfDrawing"](one), "isHidden": Daftar["isSwitchedOff"](one)
		}));
	};

	/** Chooses these of them, one after the other, and nothing else. */
	Daftar["chooseDrawings"] = function (api, ids) {
		const presentation = presentationOf(api), its = controllerOf(api);
		if (!its)
			return;
		its.resetSelection();
		const all = lyingOn(api);
		Daftar["fromList"](() => ids.map((id) => all.find((one) => id === one.Get_Id())).filter(Boolean).forEach((one) => its.selectObject(one, 0)));
		its.updateSelectionState();
		its.updateOverlay();
		presentation.Document_UpdateInterfaceState();
	};

	/** What is chosen as a picture: the address of a PNG, or null. */
	Daftar["drawingAsPicture"] = function (api) {
		const chosen = chosenOf(api);
		return chosen.length ? Daftar["pictureOf"](chosen) : null;
	};

	// ---- what is chosen ----

	// What the engine tells a sheet about the text in them. A presentation has other ways for that, and nobody who would hear it.
	AscFormat.DrawingObjectsController.prototype.prepareParagraphProperties = () => {};

	/** The same objects as for a document or a sheet: what the api of a presentation gives has no fills and no lines in it. */
	Daftar["chosenDrawings"] = function (api) {
		const its = controllerOf(api);
		return its && its.selectedObjects.length ? its.getGraphicObjectProps() : [];
	};

	// The file knows a picture by its name, the browser by its address.
	const localName = (address) => AscCommon.g_oDocumentUrls.getImageLocal(address) || address;
	/**
	 * Runs an action when the pictures in these fills are there: at once if there are none.
	 * @param {(asc_CShapeFill|null|undefined)[]} fills
	 * @param {string[]} [others]  the names of more pictures
	 */
	Daftar["withPictures"] = function (api, fills, action, others) {
		const looks = fills.filter((fill) => fill && Asc.c_oAscFill.FILL_TYPE_BLIP === fill.type && fill.fill && fill.fill.asc_getUrl()).map((fill) => fill.fill);
		looks.forEach((look) => look.asc_putUrl(localName(look.asc_getUrl())));
		const pictures = looks.map((look) => look.asc_getUrl()).concat(others || []);
		if (!pictures.length)
			return action();
		api.ImageLoader.LoadImagesWithCallback(pictures.map((name) => AscCommon.getFullImageSrc2(name)), action);
	};

	/** @param {asc_CImgProperty} props  what is to be another way. All of it is one step to undo */
	Daftar["changeDrawings"] = function (api, props) {
		if (AscFormat.isRealNumber(props.ChangeLevel)) {
			const its = presentationOf(api);
			return [() => its.bringToFront(), () => its.bringForward(), () => its.sendToBack(), () => its.bringBackward()][props.ChangeLevel](); // the engine's numbers
		}
		const look = props.ShapeProperties;
		if (props.ImageUrl)
			props.ImageUrl = localName(props.ImageUrl);
		Daftar["withPictures"](api, [look && look.fill], function () {
			const its = controllerOf(api);
			if (!its)
				return;
			its.checkSelectedObjectsAndCallback(function () {
				this.applyDrawingProps(props);
				if (look)
					this.applyDrawingProps(look);
			}, [], false, AscDFH.historydescription_Presentation_SetImageProps, its.getConnectorsForCheck2());
			presentationOf(api).Document_UpdateInterfaceState();
		}, props.ImageUrl ? [props.ImageUrl] : []);
	};

	// ---- its place on the slide ----

	/** The corner of a drawing before it was turned, on the slide, also if it is in a group. */
	function cornerOf(one) {
		const {transform, extX, extY} = one;
		return {x: transform.TransformPointX(extX / 2, extY / 2) - extX / 2, y: transform.TransformPointY(extX / 2, extY / 2) - extY / 2};
	}
	const same = (values) => values.length && values.every((value) => Math.abs(value - values[0]) < 0.005) ? values[0] : undefined;

	/** How far what is chosen is from the left and from the top, in mm. Without a number: some are elsewhere. */
	Daftar["placeOnSlide"] = function (api) {
		const corners = chosenOf(api).map(cornerOf);
		return {"x": same(corners.map(({x}) => x)), "y": same(corners.map(({y}) => y))};
	};

	/** @param {{x?: number, y?: number}} place  in mm. What is not there stays as it is */
	Daftar["moveOnSlide"] = function (api, place) {
		const its = controllerOf(api), {selection: {groupSelection: group}} = its, chosen = group ? group.selectedObjects : its.selectedObjects;
		if (!chosen.length)
			return;
		const before = its.curState, state = group ? new AscFormat.MoveInGroupState(its, chosen[0], group, 0, 0) : new AscFormat.MoveState(its, chosen[0], 0, 0);
		const way = (key, now) => (undefined === place[key] ? 0 : place[key] - now);
		its.checkSelectedObjectsForMove();
		its.swapTrackObjects();
		its.arrTrackObjects.forEach(function (track) {
			const {x, y} = cornerOf(track.originalObject);
			track.track(way("x", x), way("y", y), 0);
		});
		state.bSamePos = false;
		state.onMouseUp({}, 0, 0, 0);
		its.curState = before;
		presentationOf(api).Document_UpdateInterfaceState();
	};
})();
