// How a document is shown, and its headings, as the menu "view" needs them. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;

	// ---- zoom ----

	/** In the phone view: how large the letters are. 100 is the usual size. */
	Daftar["zoom"] = (api) => (Daftar["isPhoneView"]() ? Daftar["letterSize"]() : Math.round(api.WordControl.m_nZoomValue));
	Daftar["setZoom"] = function (api, percent) {
		if (Daftar["isPhoneView"]())
			return Daftar["setLetterSize"](api, percent);
		api.zoom(percent);
	};

	/** @param {"width"|"page"|"pages"} what  is to be seen of the printed pages. "pages": two and more beside each other */
	Daftar["showAll"] = function (api, what) {
		const control = api.WordControl;
		if (what === "pages") {
			api.zoom(Math.max(10, Math.floor(control.calculate_zoom_FitToWidth() / 2.15))); // with some room between them
			api.SetMultipageViewMode(true);
			return;
		}
		api.SetMultipageViewMode(false);
		what === "page" ? api.zoomFitToPage() : api.zoomFitToWidth();
	};

	// ---- what is seen ----

	/** The text of the line at a place on the screen, in CSS pixels from the corner of the file. */
	Daftar["textAt"] = function (api, x, y) {
		const drawing = api.WordControl.m_oDrawingDocument, place = drawing.ConvertCoordsFromCursor2(api.WordControl.X + x, api.WordControl.Y + y);
		const position = documentOf(api).GetDocumentPositionByXY(place.Page, place.X, place.Y);
		return position ? position[position.length - 1].Class.GetParagraph().GetText({Numbering: false}).trim() : "";
	};

	/** The page of the file and what is around it. The PDF and the paper stay white. */
	Daftar["setDark"] = function (api, isDark) {
		api.asc_setContentDarkMode(isDark);
		api.asc_setSkin(isDark ? "theme-dark" : "theme-light");
	};

	// ---- headings ----

	/** The outline of the engine, up to date. */
	function outlineOf(api) {
		const {DocumentOutline: outline} = documentOf(api);
		outline.SetUse(true);
		return outline;
	}
	/** Without the text before the first heading, which has a place there, too. */
	const headingsOf = (outline) => outline.Elements.filter(({Paragraph: paragraph}) => paragraph);
	const numberOf = (outline, number) => number + (outline.Elements.length - headingsOf(outline).length);

	/**
	 * @returns {{text: string, level: number, isHere: boolean, canGoUp: boolean, canGoDown: boolean}[]} in the order of the file.
	 * level: from 1. isHere: the caret is in what stands under it. Only of that one it is known whether it can move
	 */
	Daftar["headings"] = function (api) {
		const outline = outlineOf(api), headings = headingsOf(outline), current = outline.Elements[outline.GetCurrentPosition()];
		return headings.map((one, i) => {
			const isHere = one === current;
			return {
				"text": outline.GetText(numberOf(outline, i)).trim(), "level": one.Lvl + 1, "isHere": isHere,
				"canGoUp": isHere && wayOf(headings, i, true) !== null, "canGoDown": isHere && wayOf(headings, i, false) !== null,
			};
		});
	};

	/** The end of what stands under a heading: the number of the next one that is not below it. */
	function endOf(headings, number) {
		const next = headings.findIndex(({Lvl: level}, i) => i > number && level <= headings[number].Lvl);
		return next < 0 ? headings.length : next;
	}
	/** How a heading can move: [the one that goes up, the one to whose place it goes], or null. */
	function wayOf(headings, number, isUp) {
		const {Lvl: level} = headings[number], isAtTop = (i) => headings[i].Paragraph.GetParent() instanceof CDocument;
		const from = isUp ? number : endOf(headings, number);
		const to = isUp ? headings.findLastIndex(({Lvl: other}, i) => i < number && other <= level) : number;
		return to < 0 || from >= headings.length || !isAtTop(from) || !isAtTop(to) ? null : [from, to];
	}

	/** Moves a heading and all that stands under it before the heading above, or behind what stands under the next one. */
	Daftar["moveHeading"] = function (api, number, isUp) {
		const document = documentOf(api), outline = outlineOf(api), headings = headingsOf(outline), mine = headings[number].Paragraph;
		const [from, to] = wayOf(headings, number, isUp), end = endOf(headings, from);
		document.UpdateContentIndexing();
		const start = headings[from].Paragraph.GetIndex(), target = headings[to].Paragraph;
		const count = (end < headings.length ? headings[end].Paragraph.GetIndex() : document.GetElementsCount()) - start;
		if (document.IsTrackRevisions())
			moveRecorded(document, start, count, target);
		else
			move(document, start, count, target);
		const heading = mine.IsUseInDocument() ? mine : target;
		document.RemoveSelection();
		heading.MoveCursorToStartPos();
		heading.Document_SetThisElementCurrent(true);
	};

	function move(document, start, count, target) {
		if (document.Document_Is_SelectionLocked(AscCommon.changestype_Document_Content))
			return;
		document.StartAction(AscDFH.historydescription_Document_DragText);
		const moved = document.Content.slice(start, start + count);
		document.RemoveFromContent(start, count);
		document.UpdateContentIndexing();
		const place = target.GetIndex();
		moved.forEach((element, i) => document.AddToContent(place + i, element));
		if (!document.Content[document.GetElementsCount() - 1].IsParagraph()) // a file ends with one
			document.AddToContent(document.GetElementsCount(), new AscWord.Paragraph());
		document.Recalculate();
		document.UpdateInterface();
		document.FinalizeAction();
	}

	/** Like a finger that drags the text there: the engine records both places then. */
	function moveRecorded(document, start, count, target) {
		document.RemoveSelection();
		document.SelectRange(start, start + count - 1);
		document.OnEndTextDrag({Paragraph: target, ContentPos: target.Get_StartPos(), transform: null}, false);
	}

	Daftar["goToHeading"] = (api, number) => { const outline = outlineOf(api); outline.GoTo(numberOf(outline, number)); };
	/** @param {-1|1} by  1: one level lower. Those below it go with it */
	Daftar["shiftHeading"] = function (api, number, by) {
		const outline = outlineOf(api);
		by < 0 ? outline.Promote(numberOf(outline, number)) : outline.Demote(numberOf(outline, number));
	};
	/** A new one of the same level, behind all that stands under this one. */
	Daftar["addHeading"] = (api, number) => { const outline = outlineOf(api); outline.InsertHeader(numberOf(outline, number), false); };
	/** Chooses the heading and all that stands under it. */
	Daftar["chooseHeading"] = (api, number) => { const outline = outlineOf(api); outline.SelectContent(numberOf(outline, number)); };
	Daftar["removeHeading"] = function (api, number) {
		Daftar["chooseHeading"](api, number);
		api.asc_Remove();
	};
})();
