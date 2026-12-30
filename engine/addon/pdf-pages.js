// The pages of a PDF: turning, moving and taking them out, blank ones, those of another PDF, and some of them as a PDF of their own.
// The engine has buttons of its own for this, but no way for a finger to move several pages, and it moves them one by one to other places than meant.
// Pages count from 0, as they lie in the file now. What was in the file when it was opened has besides its number from then.
// Compiled together with the editor for documents, which the viewer is a part of.
(function (window) {
	const Daftar = window["Daftar"];
	const viewerOf = (api) => api.DocumentRenderer;
	const pagesOf = (api) => viewerOf(api).file.pages;

	/** @returns {{id: string, turn: number}[]} id: stays when the page moves. turn: 0, 90, 180 or 270 degrees to the right */
	Daftar["pdfPages"] = function (api) {
		const viewer = viewerOf(api);
		return viewer.pagesInfo.pages.map(function (page, i) { return {"id": page.GetId(), "turn": (viewer.getPageRotate(i) % 360 + 360) % 360}; });
	};

	/**
	 * A small picture of a page, upright as one reads it.
	 * @param {number} side  its longer side, in dots
	 * @returns {HTMLCanvasElement|null} null: its fonts are still on their way
	 */
	Daftar["pdfPagePicture"] = function (api, index, side) {
		const viewer = viewerOf(api), page = viewer.file.pages[index], scale = side / Math.max(page.W, page.H);
		const wide = Math.max(1, Math.round(page.W * scale)), high = Math.max(1, Math.round(page.H * scale)), turn = viewer.getPageRotate(index);
		if (!viewer._checkFontsOnPages(index, index))
			return null;
		const flat = viewer.GetPageForThumbnails(index, wide, high);
		if (page.fonts.length) // these are fetched only now, and the picture is white
			return null;
		if (!turn)
			return flat;
		const picture = document.createElement("canvas"), context = picture.getContext("2d");
		picture.width = turn % 180 ? high : wide;
		picture.height = turn % 180 ? wide : high;
		context.translate(picture.width / 2, picture.height / 2);
		context.rotate(turn * Math.PI / 180);
		context.drawImage(flat, -wide / 2, -high / 2);
		return picture;
	};

	/** @param {90|-90} angle  to the right or to the left */
	Daftar["turnPdfPages"] = function (api, indexes, angle) {
		Daftar["actInPdf"](api, function (doc) { doc.RotatePages(indexes, angle); });
	};

	/** At least one page has to stay. */
	Daftar["removePdfPages"] = function (api, indexes) {
		const pages = pagesOf(api), gone = indexes.map(function (i) { return pages[i]; });
		Daftar["actInPdf"](api, function (doc) { gone.forEach(function (page) { doc.RemovePage(pages.indexOf(page)); }); });
	};

	/**
	 * Moves pages, which come to lie one behind the other.
	 * @param {number} before  in front of the page that is here now, or the number of pages for the end
	 * @returns {boolean} whether anything has moved
	 */
	Daftar["movePdfPages"] = function (api, indexes, before) {
		const pages = pagesOf(api), moved = indexes.map(function (i) { return pages[i]; });
		const isLeft = (page) => -1 === moved.indexOf(page);
		const next = pages.slice(before).find(isLeft), left = pages.filter(isLeft), at = next ? left.indexOf(next) : left.length;
		if (left.slice(0, at).concat(moved, left.slice(at)).every(function (page, i) { return page === pages[i]; }))
			return false;
		Daftar["actInPdf"](api, function (doc) {
			moved.forEach(function (page) {
				doc.RemovePage(pages.indexOf(page));
				doc.AddPage(next ? pages.indexOf(next) : pages.length, page);
			});
		});
		return true;
	};

	/** A page without anything, as large as the one in front of it. @param {number} before  see movePdfPages() */
	Daftar["addPdfPage"] = function (api, before) {
		const page = pagesOf(api)[Math.max(0, before - 1)], inPoints = 72 / page.Dpi;
		Daftar["actInPdf"](api, function (doc) { doc.AddPage(before, {Dpi: 72, W: page.W * inPoints, H: page.H * inPoints, Rotate: page.Rotate, fonts: []}); });
	};

	/**
	 * Puts all pages of another PDF into this one. It must not have a password, see pagesOutOfPdf().
	 * @returns {number} how many. 0: they cannot be read
	 */
	Daftar["addPdfPages"] = function (api, before, bytes) {
		const viewer = viewerOf(api), numbers = Daftar["numbersInPdf"](viewer), count = viewer.file.pages.length;
		Daftar["actInPdf"](api, function (doc) { doc.MergePagesBinary(before, bytes); });
		Daftar["learnOfPdf"](viewer, numbers);
		return viewer.file.pages.length - count;
	};

	/**
	 * Pages of a finished file as a new one, without a password. It has nothing of the other pages.
	 * @param {number[]|null} indexes  null: all of them
	 * @returns {{bytes: Uint8Array|null, isLocked: boolean, hasContents: boolean}} bytes: null when it cannot be read. isLocked: this is not its password. hasContents: the contents of the file stayed behind
	 */
	Daftar["pagesOutOfPdf"] = function (bytes, password, indexes) {
		return Daftar["withPdf"](bytes, password, function (file) {
			if (!file.isValid())
				return {"bytes": null, "isLocked": file.isNeedPassword(), "hasContents": false};
			const made = file.nativeFile["SplitPages"](indexes || file.pages.map(function (_, i) { return i; }), null);
			return {"bytes": made && made.length ? made : null, "isLocked": false, "hasContents": 0 < (file.nativeFile["getStructure"]() || []).length};
		}) || {"bytes": null, "isLocked": false, "hasContents": false};
	};

	// ---- the contents of the file, which tell the number that a page had at first ----

	/** @returns {number} where a page lies now. -1: it was taken out */
	Daftar["pdfPageOf"] = pageOf;
	function pageOf(api, first) {
		return pagesOf(api).findIndex(function (page) { return first === page.originIndex; });
	}
	/** Goes to the place that an entry of the contents is about. */
	Daftar["goToContentOfPdf"] = function (api, index) {
		const viewer = viewerOf(api), entry = viewer.structure[index], page = pageOf(api, entry["page"]);
		if (0 <= page)
			viewer.navigateToPage(page, (entry["y"] || 0) * viewer.drawingPages[page].H / viewer.file.pages[page].H);
	};
})(window);
