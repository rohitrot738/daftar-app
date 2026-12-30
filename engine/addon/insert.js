// What the menu "insert" needs and the engine keeps to itself. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const SIZE = 50; // mm, of a new shape

	/** Adds a shape in the middle of what is seen of the page, and chooses it. */
	Daftar["addShape"] = function (api, preset) {
		const document = api.WordControl.m_oLogicDocument, objects = document.DrawingObjects;
		const view = api.HtmlElement.getBoundingClientRect();
		const middle = api.WordControl.m_oDrawingDocument.ConvertCoordsFromCursor2(view.left + view.width / 2, view.top + view.height / 2);
		const page = Math.max(0, middle.Page), limits = document.Get_PageLimits(page);
		const extents = AscFormat.fGetDefaultShapeExtents(preset), scale = SIZE / Math.max(extents.x, extents.y);
		const width = extents.x * scale, height = extents.y * scale;
		const within = (value, size, limit) => Math.max(0, Math.min(value - size / 2, limit - size));
		const X = within(middle.X, width, limits.XLimit), Y = within(middle.Y, height, limits.YLimit);
		const header = docpostype_HdrFtr === document.GetDocPosType() ? document.HdrFtr.CurHdrFtr : null;
		const place = header ? header.Content : document;
		place.SetDocPosType(docpostype_DrawingObjects);
		for (const part of header ? [document, place] : [document])
			part.Selection.Use = part.Selection.Start = true;
		objects.changeCurrentState(new AscFormat.StartAddNewShape(objects, preset));
		objects.OnMouseDown({}, X, Y, page);
		objects.OnMouseMove({IsLocked: true}, X + width, Y + height, page);
		objects.OnMouseUp({}, X, Y, page);
		document.Document_UpdateInterfaceState();
		document.Document_UpdateSelectionState();
	};

	/** Adds a written equation, like a^2+b^2=c^2 or \frac{a}{b}, in the form that it has in books. */
	Daftar["addEquation"] = function (api, text) {
		const document = api.WordControl.m_oLogicDocument;
		Daftar["withMathFont"](api, function () {
			const before = api.getMathInputType();
			api.asc_SetMathInputType(text.includes("\\") ? Asc.c_oAscMathInputType.LaTeX : Asc.c_oAscMathInputType.Unicode);
			document.StartAction(AscDFH.historydescription_Document_AddMath);
			document.AddParaMath();
			document.AddTextWithPr(text);
			document.ConvertMathView(false);
			document.FinalizeAction();
			api.asc_SetMathInputType(before);
		});
	};

	/** The engine's own way is two taps on the page. They chose text, and the next letter replaced it. */
	Daftar["leaveHeader"] = (api) => api.WordControl.m_oLogicDocument.EndHdrFtrEditing(true);

	// ---- links ----

	// With Enter the engine opened the link at the caret, and there was no way to a new line in it.
	const onKeyDown = CDocument.prototype.OnKeyDown;
	CDocument.prototype.OnKeyDown = function (event) {
		if (13 !== event.KeyCode)
			return onKeyDown.call(this, event);
		this.IsCursorInHyperlink = () => null;
		try {
			return onKeyDown.call(this, event);
		} finally {
			delete this.IsCursorInHyperlink;
		}
	};

	// The name of a bookmark for a heading had the end of the paragraph in it, a line break, when the heading was short.
	const nameForHeading = CBookmarksManager.prototype.GetNameForHeadingBookmark;
	CBookmarksManager.prototype.GetNameForHeadingBookmark = function () {
		return nameForHeading.apply(this, arguments).replace(new RegExp("[^\\p{L}\\p{M}\\p{N}_]", "gu"), "");
	};

	/** Where a link in the document leads: the name of the bookmark, and the text of the paragraph that has it. Null for an address. */
	Daftar["placeOf"] = function (api, link) {
		const name = link.get_InternalHyperlink() && link.get_InternalHyperlink().GetAnchor();
		if (!name || link.get_Value()) // that is a place in a page of the web
			return null;
		const bookmark = api.WordControl.m_oLogicDocument.GetBookmarksManager().GetBookmarkByName(name);
		return {"bookmark": name, "text": bookmark ? bookmark[0].GetParagraph().GetText().trim().slice(0, 60) : ""};
	};
})();
