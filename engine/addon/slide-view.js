// How a presentation is shown: how large, its notes below the open slide, its masters with their layouts, and the lines that
// help to put things into their places. Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;
	/** A change of its own. @param {function} act */
	const change = (api, act) => Daftar["inOneStep"](presentationOf(api), function () {
		const presentation = presentationOf(api);
		presentation.StartAction(0);
		act(presentation);
		presentation.FinalizeAction();
	});

	Daftar["zoom"] = (api) => Math.round(api.WordControl.m_nZoomValue);
	Daftar["setZoom"] = (api, percent) => api.zoom(percent);
	/** @param {"width"|"page"} what  is to be seen of the slide */
	Daftar["showAll"] = (api, what) => "width" === what ? api.zoomFitToWidth() : api.zoomFitToPage();

	/** The texts of all slides but for their titles, a line for each paragraph. @returns {string[]} */
	Daftar["outline"] = (api) => presentationOf(api).Slides.map(function (slide) {
		const title = slide.getMatchingShape(AscFormat.phType_title, null);
		const textsOf = (drawings) => drawings.flatMap(function (drawing) {
			if (drawing === title)
				return [];
			if (drawing.spTree)
				return textsOf(drawing.spTree);
			const text = drawing.getDocContent && drawing.getObjectType() === AscDFH.historyitem_type_Shape ? Daftar["linesOf"](drawing.getDocContent()) : "";
			return text ? [text] : [];
		});
		return textsOf(slide.cSld.spTree).join("\n");
	});

	// ---- the notes below the slide ----

	/** The engine has them switched off on phones. @param {number} height  in px, 0 for none */
	Daftar["showNotes"] = function (api, height) {
		const page = api.WordControl, [, border] = page.splitters;
		page.IsSupportNotes = AscCommon.GlobalSkin.SupportNotes = height > 0;
		border.initialPosition = height * AscCommon.g_dKoef_pix_to_mm;
		border.setPosition(border.initialPosition);
		page.onSplitterResize();
		page.OnResize(true);
		presentationOf(api).CheckNotesShow();
	};
	/** Is the caret in the notes? */
	Daftar["isInNotes"] = (api) => presentationOf(api).IsFocusOnNotes();
	/** For fingers, which the engine does not know there: they move what is longer than its place. */
	Daftar["scrollNotes"] = function (api, by) {
		const bar = api.WordControl.m_oScrollNotesApi;
		if (bar)
			bar.scrollByY(by);
	};

	// ---- masters and layouts ----

	Daftar["isMaster"] = (api) => api.isMasterMode();
	/** Shows them in the place of the slides, or the slides again. */
	Daftar["showMaster"] = (api, isMaster) => api.asc_changePresentationViewMode(isMaster ? Asc.c_oAscPresentationViewMode.masterSlide : Asc.c_oAscPresentationViewMode.normal);
	const layoutOf = (api) => { const open = api.isMasterMode() && presentationOf(api).GetCurrentSlide(); return open && open.isLayout() ? open : null; };
	const placeOf = (layout, type) => layout.getMatchingShape(type, null, false, {});

	/** Each master, and behind it its layouts. mayGo: nothing needs it. @returns {{name: string, isLayout: boolean, isOpen: boolean, mayGo: boolean}[]} */
	Daftar["masters"] = function (api) {
		const presentation = presentationOf(api), open = api.isMasterMode() ? presentation.GetCurrentSlide() : null;
		return presentation.slideMasters.flatMap((master) => [
			{"name": master.getName() || "", "isLayout": false, "isOpen": master === open, "mayGo": presentation.CanRemoveMaster(master)},
			...master.sldLayoutLst.map((layout) => ({"name": layout.getName() || "", "isLayout": true, "isOpen": layout === open, "mayGo": presentation.CanRemoveLayout(layout) && master.sldLayoutLst.length > 1}))
		]);
	};
	/** Of the open layout, or null: does it have a place for the title, and for date, footer and number? @returns {{hasTitle: boolean, hasFooter: boolean}|null} */
	Daftar["layoutHas"] = function (api) {
		const layout = layoutOf(api);
		return layout && {
			"hasTitle": Boolean(placeOf(layout, AscFormat.phType_title) || placeOf(layout, AscFormat.phType_ctrTitle)),
			"hasFooter": [AscFormat.phType_ftr, AscFormat.phType_dt, AscFormat.phType_sldNum].some((type) => placeOf(layout, type))
		};
	};
	const KINDS = {
		"any": null, "text": AscFormat.phType_body, "picture": AscFormat.phType_pic, "chart": AscFormat.phType_chart, "table": AscFormat.phType_tbl, "smartArt": AscFormat.phType_dgm
	};
	/** Puts a new place for something into the middle of the open layout. @param {string} kind  see KINDS @param {boolean} isUpright  its letters stand */
	Daftar["addPlace"] = (api, kind, isUpright) => change(api, function (presentation) {
		const layout = layoutOf(api), across = presentation.GetWidthMM(), down = presentation.GetHeightMM(), its = layout.graphicObjects;
		const place = AscCommonSlide.CreatePlaceholder(KINDS[kind], isUpright), {xfrm} = place.spPr;
		const numbers = layout.cSld.spTree.map((drawing) => Number(drawing.getPlaceholderIndex && drawing.getPlaceholderIndex()) || 0), count = numbers.filter((number) => number >= 10).length;
		xfrm.setExtX(across / 3);
		xfrm.setExtY(down / 3);
		xfrm.setOffX(across / 3 + count * 4); // so that several do not hide each other
		xfrm.setOffY(down / 3 + count * 4);
		place.checkDrawingUniNvPr();
		const names = place.getNvProps();
		if (names && names.ph) {
			names.ph.setIdx(String(Math.max(9, ...numbers) + 1));
			if (isUpright)
				names.ph.setOrient(AscFormat.orientPh_vert); // PowerPoint knows such a place by this, and not only by how its letters stand
		}
		place.setParent(layout);
		layout.addToSpTreeToPos(undefined, place);
		its.resetSelection();
		its.selectObject(place, 0);
	});

	// ---- lines that help ----

	const UNIT = 25.4 / 576; // mm. The file counts the places of these lines so
	const linesOf = function (api) {
		const {viewPr: view} = presentationOf(api), its = view && view.slideViewPr && view.slideViewPr.cSldViewPr;
		return its ? its.guideLst : [];
	};
	/** place: in mm from the left or the top. @returns {{id: string, isUpright: boolean, place: number}[]} */
	Daftar["guides"] = (api) => linesOf(api).map((line) => ({"id": line.Id, "isUpright": line.isVertical(), "place": line.pos * UNIT}));
	Daftar["moveGuide"] = function (api, id, place) {
		change(api, () => linesOf(api).find((line) => line.Id === id).setPos(Math.round(place / UNIT)));
		presentationOf(api).RedrawCurSlide();
	};
})();
