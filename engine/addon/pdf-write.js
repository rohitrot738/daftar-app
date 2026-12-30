// Text of one's own on the page of a PDF, and moving it and what was drawn. The text is an annotation that other programs know as
// a text box; around it there is neither a frame nor white paper, so that the lines of a form stay to be seen.
// Compiled together with the editor for documents, which the viewer is a part of.
(function (window) {
	const Daftar = window["Daftar"];
	const TextBox = AscPDF.CAnnotationFreeText.prototype;
	const MM = 72 / 25.4; // points
	const INSET = 0.5, SPARE = 0.5; // mm: so far the engine keeps letters from the edge of a box, and so much more room is there that no line breaks by a hair
	const LEAST = 72; // points: a text is at least so wide before its lines break
	const PLAIN = ["bold", "italic", "strikethrough", "underlined", "vertical", "alignment", "rtl"];

	// ---- what the engine does in its own way ----

	const show = TextBox.private_UpdateRichContent;
	TextBox.private_UpdateRichContent = function () { // it takes a text apart where a sign is longer than two bytes
		const rich = this._richContents;
		this._richContents = rich && rich.map(function (part) { return Object.assign({}, part, {"text": inSigns(part["text"])}); });
		try {
			show.call(this);
		} finally {
			this._richContents = rich;
		}
	};
	function inSigns(text) {
		const signs = Array.from(text, function (sign) { return {charCodeAt: function () { return sign.codePointAt(0); }}; });
		signs.toString = function () { return text; };
		return signs;
	}

	const contentsOf = TextBox.GetRichContents;
	TextBox.GetRichContents = function (isFromPage) { // it cuts such signs also when it makes the text again from what is on the page. This goes into the file
		const parts = contentsOf.apply(this, arguments);
		if (!isFromPage || !parts)
			return parts;
		const runs = [], content = this.GetDocContent();
		for (let i = 0; i < content.GetElementsCount(); ++i)
			for (let k = 0; k < content.GetElement(i).GetElementsCount(); ++k)
				runs.push(content.GetElement(i).GetElement(k));
		return parts.map(function (part, i) { return Object.assign({}, part, {"text": withLongSigns(part["text"], runs[i]), "color": part["color"].map(aboveHalf)}); });
	};
	function withLongSigns(text, run) {
		let done = "", rest = text;
		for (let i = 0; i < run.GetElementsCount(); ++i) {
			const item = run.GetElement(i), code = item.IsText() ? item.GetCodePoint() : 0, at = 0xFFFF < code ? rest.indexOf(String.fromCharCode(code)) : -1;
			if (-1 === at)
				continue;
			done += rest.slice(0, at) + String.fromCodePoint(code);
			rest = rest.slice(at + 1);
		}
		return done + rest;
	}
	const aboveHalf = (part) => Math.min(1, part + 0.001); // x2t cuts off what is behind the point, and 29.999 is no 30 then

	const look = TextBox.CheckInnerShapesProps;
	TextBox.CheckInnerShapesProps = function () { // without a colour of its own a box is not white: what is below it shows
		look.call(this);
		const color = this.GetFillColor();
		if (color && color.length)
			return;
		AscCommon.ExecuteNoHistory(function () { this.GetTextBoxShape().setFill(AscFormat.CreateNoFillUniFill()); }, undefined, this);
	};

	// ---- what a text is like ----

	const find = (api, id) => api.DocumentRenderer.getPDFDoc().annots.find(function (mark) { return id === mark.GetId(); });
	const inHex = (color) => (color || [0, 0, 0]).map(function (part) { return Math.round(255 * part).toString(16).padStart(2, "0"); }).join("").toUpperCase();
	const inParts = (color) => [0, 2, 4].map(function (from) { return parseInt(color.substr(from, 2), 16) / 255; });

	/** @returns {{text: string, size: number, color: string, isPlain: boolean}} isPlain: all of it looks the same, so it can be written anew */
	Daftar["textOfPdfMark"] = function (mark) {
		const parts = mark.GetRichContents() || [], first = parts[0] || {}, color = first["color"] && 3 === first["color"].length ? first["color"] : null;
		const text = parts.length ? parts.map(function (part) { return part["text"]; }).join("") : mark.GetContents() || "";
		const isPlain = parts.every(function (part) {
			return part["size"] === first["size"] && inHex(part["color"]) === inHex(first["color"]) && !PLAIN.some(function (key) { return part[key]; });
		});
		return {
			"text": text.replace(/\r\n?/g, "\n").replace(/\n$/, ""), "size": first["size"] || 12, "color": inHex(color),
			"isPlain": 0 < parts.length && isPlain && !(mark.GetCallout() || []).length
		};
	};

	// ---- writing ----

	/** Where a text begins, from its box. A page can be turned, and then the text is, too. */
	function cornerOf(box, turn) {
		return [90 === turn || 0 === turn ? box[0] : box[2], 90 === turn || 180 === turn ? box[3] : box[1]];
	}
	/** The box of a text that begins at this corner. wide: along its lines */
	function boxAt(corner, turn, wide, high) {
		const across = 0 === turn ? wide : 90 === turn ? high : 180 === turn ? -wide : -high;
		const down = 0 === turn ? high : 90 === turn ? -wide : 180 === turn ? -high : wide;
		return [Math.min(corner[0], corner[0] + across), Math.min(corner[1], corner[1] + down), Math.max(corner[0], corner[0] + across), Math.max(corner[1], corner[1] + down)];
	}
	/** Moved so that it is within the page, as far as it fits. */
	function within(size, box) {
		const shift = function (from, to, end) { return Math.max(-from, Math.min(0, end - to)); };
		const across = shift(box[0], box[2], size.W), down = shift(box[1], box[3], size.H);
		return [box[0] + across, box[1] + down, box[2] + across, box[3] + down];
	}

	/** Puts a text into a box that is as large as it needs. Lines break where the page ends. */
	function lay(api, mark, corner, turn, text, size, color) {
		const page = api.DocumentRenderer.file.pages[mark.GetPage()], content = mark.GetDocContent(), font = AscPDF.DEFAULT_FIELD_FONT;
		const words = text.replace(/\r\n?|\n/g, "\r");
		mark.SetRichContents([{
			"alignment": AscPDF.ALIGN_TYPE.left, "bold": false, "italic": false, "strikethrough": false, "underlined": false,
			"size": size, "color": inParts(color), "text": words, "name": font, "actual": font
		}]);
		mark.SetContents(words);
		const room = 0 === turn ? page.W - corner[0] : 90 === turn ? corner[1] : 180 === turn ? corner[0] : page.H - corner[1];
		const wide = Math.min(Math.max(room, LEAST), (content.RecalculateMinMaxContentWidth(false).Max + 2 * INSET + SPARE) * MM);
		mark.SetRect(boxAt(corner, turn, wide, 2 * size));
		mark.Recalculate();
		const seen = content.GetContentBounds(mark.GetPage());
		mark.SetRect(within(page, boxAt(corner, turn, wide, (seen.Bottom - seen.Top + 2 * INSET + SPARE) * MM)));
	}

	/**
	 * Writes on a page. The fonts have to be there, see readyForPdfText().
	 * @param {number} x  in points, as y: here the text begins, and its first line is as far above this place as below it
	 * @param {number} size  of the letters, in points
	 * @returns {string} the id
	 */
	Daftar["writeOnPdf"] = function (api, page, x, y, text, size, color, by) {
		const turn = api.DocumentRenderer.getPageRotate(page), half = 0.6 * size + INSET * MM; // of a line
		const corner = 0 === turn ? [x, y - half] : 90 === turn ? [x - half, y] : 180 === turn ? [x, y + half] : [x + half, y];
		return Daftar["actInPdf"](api, function (doc) {
			const mark = Daftar["addToPdf"](doc, AscPDF.ANNOTATIONS_TYPES.FreeText, page, boxAt(corner, turn, LEAST, 2 * size), by);
			mark.SetRotate(turn);
			mark.SetBorderWidth(0);
			mark.SetAlign(AscPDF.ALIGN_TYPE.left);
			mark.SetIntent(AscPDF.FREE_TEXT_INTENT_TYPE.freeText);
			lay(api, mark, corner, turn, text, size, color);
			return mark.GetId();
		});
	};

	/** @param {{text?: string, size?: number, color?: string}} changes  what is not named stays */
	Daftar["rewriteOnPdf"] = function (api, id, changes) {
		const mark = find(api, id), now = Object.assign(Daftar["textOfPdfMark"](mark), changes), turn = mark.GetRotate() || 0;
		Daftar["actInPdf"](api, function () {
			lay(api, mark, cornerOf(mark.GetRect(), turn), turn, now["text"], now["size"], now["color"]);
			mark.SetModDate(Date.now());
		});
	};

	// ---- moving ----

	/**
	 * Moves a text or something drawn, and makes what is drawn larger or smaller. It stays within its page.
	 * @param {number} x  px on the screen, as y: by so much
	 * @param {number} scale  what was at its upper left corner stays there
	 */
	Daftar["movePdfMark"] = function (api, id, x, y, scale) {
		const mark = find(api, id), viewer = api.DocumentRenderer, page = mark.GetPage(), size = viewer.file.pages[page];
		const matrix = viewer.getPDFDoc().pagesTransform[page].normal, seen = Daftar["markSeenInPdf"](api, id), old = mark.GetRect();
		const inPage = (across, down) => [matrix.TransformPointX(across, down), matrix.TransformPointY(across, down)];
		const fixed = inPage(seen["left"], seen["top"]), goal = inPage(seen["left"] + x, seen["top"] + y);
		const placed = [0, 1, 2, 3].map(function (i) { return goal[i % 2] + (old[i] - fixed[i % 2]) * scale; }), box = within(size, placed);
		const shift = [goal[0] + box[0] - placed[0], goal[1] + box[1] - placed[1]];
		Daftar["actInPdf"](api, function () {
			if (mark.IsInk()) {
				mark.SetBorderWidth((mark.GetBorderWidth() || 1) * scale);
				mark.SetInkPoints(mark.GetInkPoints().map(function (path) { return path.map(function (part, i) { return shift[i % 2] + (part - fixed[i % 2]) * scale; }); }));
			}
			mark.SetRect(box);
			mark.SetModDate(Date.now());
		});
	};
})(window);
