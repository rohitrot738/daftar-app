// Presentations on a phone: the list of the slides is a strip below the open slide, or beside it
// when the phone lies on its side. The engine makes that list a third of the screen, lets the
// numbers run into the frame of the chosen slide, and moves the open slide out of the middle.
// Compiled together with the engine.
(function (window) {
	const PLACES = {
		"below": {position: AscCommon.thumbnailsPositionMap.bottom, size: 92, left: 12, top: 22},
		"beside": {position: AscCommon.thumbnailsPositionMap.left, size: 124, left: 28, top: 12}
	};
	let margins = null;

	// For the number above or beside each slide, and for the frame around the chosen one.
	function leaveMargins() {
		const px = AscCommon.AscBrowser.retinaPixelRatio;
		this.const_offset_x = Math.round(margins.left * px);
		this.const_offset_y = Math.round(margins.top * px);
		this.const_offset_r = Math.round(10 * px);
		this.const_offset_b = Math.round(8 * px);
		this.const_border_w = Math.round(6 * px);
	}

	// The list also knows which slides are chosen. While it is away the engine did not tell it of new slides and of slides that
	// are gone, so that what the person did next was done to another slide than the open one.
	function keepCount(list) {
		if (list.isThumbnailsShown())
			return;
		const pages = list.m_arrPages, file = list.m_oWordControl.m_oLogicDocument, {CurPage} = file, count = file.GetSlidesCount(); // or masters
		while (pages.length < count)
			pages.push(new CThPage());
		pages.length = count;
		if (pages[CurPage] && !pages.some((page) => page.IsSelected))
			pages[CurPage].IsSelected = true;
	}
	function teachList(list) {
		const {SelectPage: selectPage, SelectSlides: selectSlides, GetSelectedArray: getSelectedArray, GetSelectedSlidesRange: getSelectedSlidesRange} = list;
		list.SelectPage = function () { keepCount(this); return selectPage.apply(this, arguments); };
		list.SelectSlides = function () { keepCount(this); return selectSlides.apply(this, arguments); };
		list.GetSelectedArray = function () { keepCount(this); return getSelectedArray.apply(this, arguments); };
		list.GetSelectedSlidesRange = function () { keepCount(this); return getSelectedSlidesRange.apply(this, arguments); };
	}
	let taught = null;

	// where: "below", "beside", or null for no list
	window["Daftar"]["showSlides"] = function (api, where) {
		const page = api.WordControl, border = page.splitters[0];
		margins = PLACES[where] || margins || PLACES["below"];
		page.Thumbnails.calculateThumbnailsOffsets = leaveMargins;
		if (page.Thumbnails !== taught)
			teachList(taught = page.Thumbnails);
		api.thumbnailsPosition = margins.position;
		border.initialPosition = where ? margins.size * AscCommon.g_dKoef_pix_to_mm : 0;
		border.setPosition(border.initialPosition);
		page.recalculateThumbnailsBounds();
		page.recalculateMainContentBounds();
		page.checkNeedRules(); // the line before made room for rulers
		page.onSplitterResize();
	};

	/** Does something that is one step to undo, whatever steps the engine makes of it. What changes nothing is none. */
	window["Daftar"]["inOneStep"] = function (presentation, act) {
		const {History} = AscCommon;
		History.startGroupPoints();
		try {
			return act();
		} finally {
			presentation.Recalculate();
			History.endGroupPoints();
			if (History.Is_LastPointEmpty())
				History.RemoveLastPoint();
			presentation.Document_UpdateInterfaceState();
			presentation.Document_UpdateUndoRedoState();
		}
	};

	/** What is written in a shape, a line for each paragraph. */
	window["Daftar"]["linesOf"] = (content) => (content ? content.Content.map((paragraph) => paragraph.GetText({ParaSeparator: ""})).join("\n").trim() : "");
	const titleOf = (slide) => {
		const title = slide && slide.getMatchingShape(AscFormat.phType_title, null);
		return title && title.getDocContent();
	};
	window["Daftar"]["slideTitle"] = (slide) => window["Daftar"]["linesOf"](titleOf(slide)).replace(/\s+/g, " ");

	// The caret goes into the title of the open slide if nothing is written there yet.
	window["Daftar"]["editTitle"] = function (api) {
		const presentation = api.WordControl.m_oLogicDocument, text = titleOf(presentation.GetCurrentSlide());
		if (!text || !text.Is_Empty())
			return;
		text.Set_CurrentElement(0, false);
		presentation.Document_UpdateInterfaceState();
		presentation.Document_UpdateSelectionState();
	};

	// With Enter the engine opened the link at the caret, and there was no way to a new line in it.
	const onKeyDown = CPresentation.prototype.OnKeyDown;
	CPresentation.prototype.OnKeyDown = function (event) {
		if (13 !== event.KeyCode)
			return onKeyDown.call(this, event);
		this.IsCursorInHyperlink = () => null;
		try {
			return onKeyDown.call(this, event);
		} finally {
			delete this.IsCursorInHyperlink;
		}
	};

	const Api = window["Asc"]["asc_docs_api"];

	// ---- colours ----

	// The engine reports the new colour of a text before it has worked out how it looks, as black.
	const report = Api.prototype.sync_TextColor2;
	Api.prototype.sync_TextColor2 = function (fill) {
		const presentation = this.WordControl.m_oLogicDocument;
		fill.check(presentation.Get_Theme(), presentation.Get_ColorMap());
		report.call(this, fill);
	};
})(window);
