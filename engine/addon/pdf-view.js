// What web/js/pdf/engine.js needs from inside the engine's viewer of PDFs. That was made for filling in, marking and
// changing files as well, and for a mouse. Here it shows the pages, and nothing in the file changes.
// Compiled together with the editor for documents, which the viewer is a part of.
(function (window) {
	const Daftar = window["Daftar"];
	const BETWEEN = 8, NEAR = 24; // px
	const mouse = AscCommon.global_mouseEvent;
	const Api = AscCommon.PDFEditorApi.prototype;
	let tell = function () {}; // that the pages have moved, or that something else is chosen

	const make = Api.initDocumentRenderer;
	Api.initDocumentRenderer = function () {
		const isNew = !this.DocumentRenderer;
		make.call(this);
		if (isNew)
			onlyShow(this.DocumentRenderer);
	};

	function onlyShow(viewer) {
		viewer.betweenPages = BETWEEN;
		viewer.getPageFieldByMouse = function () { return null; };
		const findAnnotation = viewer.getPageAnnotByMouse;
		viewer.getPageAnnotByMouse = function () {
			const found = findAnnotation.apply(this, arguments);
			return found && found.IsLink() ? found : null;
		};
		// Two taps show the place larger (web/js/pdf/fingers.js). For the engine they would choose a word.
		const press = viewer.onMouseDown;
		viewer.onMouseDown = function (e) {
			mouse.ClickCount = 0;
			mouse.LastClickTime = -1;
			return press.call(this, e);
		};
		const paint = viewer.onUpdateOverlay;
		viewer.onUpdateOverlay = function () {
			paint.apply(this, arguments);
			tell();
		};
	}

	// ---- marks of other programs ----

	/**
	 * The engine stops opening a file when an answer to a mark has no dates, or when the mark itself has no text. Both are allowed.
	 */
	const readAnswer = AscPDF.ReadAnnotReplyJSON;
	AscPDF.ReadAnnotReplyJSON = function (mark, info) {
		const isDate = (text) => !!text && !!AscPDF.ParsePDFDate(text);
		const hasMade = isDate(info["CreationDate"]), hasChanged = isDate(info["LastModified"]), any = "D:19700101000000Z";
		const isSilent = !mark.GetAscCommentData();
		if (isSilent)
			mark.GetAscCommentData = function () { return new Asc["asc_CCommentDataWord"](null); };
		readAnswer(mark, Object.assign({}, info, {"CreationDate": hasMade ? info["CreationDate"] : any, "LastModified": hasChanged ? info["LastModified"] : any}));
		if (isSilent)
			delete mark.GetAscCommentData;
		const answers = mark.GetReplies(), answer = answers[answers.length - 1];
		if (!hasMade)
			answer.SetCreationDate(undefined);
		if (!hasChanged)
			answer.SetModDate(undefined);
	};

	/** @param {() => void} fn  is called often: whenever the pages have moved or something else is chosen */
	Daftar["onPdfPainted"] = function (fn) { tell = fn; };

	/** Of a file that has asked for its password. A wrong one lets it ask again. */
	Daftar["openPdfWith"] = function (api, password) { api.DocumentRenderer.open(null, password); };

	Daftar["resizePdf"] = function (api) { api.DocumentRenderer.resize(); };

	// ---- how large ----

	/** @param {"width"|"page"} what  is to be seen as a whole */
	Daftar["fitPdf"] = function (api, what) {
		const modes = AscCommon.ViewerZoomMode;
		api.DocumentRenderer.setZoomMode("page" === what ? modes.Page : modes.Width);
	};

	/** Twice as large, or back to the width of the screen. The place under the finger stays there. x, y: px in the window */
	Daftar["zoomPdfAt"] = function (api, x, y) {
		const viewer = api.DocumentRenderer, wide = viewer.calculateZoomToWidth();
		viewer.fixZoomCoord(x, y);
		if (viewer.zoom > wide * 1.1)
			viewer.setZoomMode(AscCommon.ViewerZoomMode.Width);
		else
			viewer.setZoom(wide * 2);
	};

	/** 1: the file is as wide as the screen. */
	Daftar["pdfZoom"] = function (api) {
		const viewer = api.DocumentRenderer;
		return viewer.zoom / viewer.calculateZoomToWidth();
	};

	/**
	 * Two fingers move the pages as well as making them larger: what was between them stays between them. As long as they are as far
	 * from each other as at the beginning, nothing gets larger. The engine never moved the pages, kept the middle of the screen where it
	 * was, and counted in whole percents.
	 */
	const Touches = AscCommon.CMobileTouchManager.prototype;
	const SLIP = 16; // px between the fingers
	let pinch = null; // {x, y, room, zoom, next, frame}: the middle between two fingers, how far they were from each other at first, how large the pages were when that changed, and {x, y, room} as it is now

	/** @returns {{x: number, y: number, room: number}|null} null: these are not two fingers on a PDF */
	function betweenFingers(touches) {
		const [one, other] = Object.values(touches.pointerTouchesCoords);
		return other && touches.Api.isPdfEditor() ? {x: (one.X + other.X) / 2, y: (one.Y + other.Y) / 2, room: Math.hypot(one.X - other.X, one.Y - other.Y) || 1} : null;
	}
	function follow(touches) {
		const viewer = touches.Api.DocumentRenderer, {x, y, room} = pinch.next;
		pinch.frame = 0;
		if (!pinch.zoom && Math.abs(room - pinch.room) > SLIP) {
			pinch.zoom = viewer.zoom;
			pinch.room = room;
			viewer.fixZoomCoord(pinch.x, pinch.y);
			viewer.skipClearZoomCoord = true;
		}
		if (pinch.zoom && viewer.zoomCoordinate) {
			viewer.zoomCoordinate.xShift += x - pinch.x;
			viewer.zoomCoordinate.yShift += y - pinch.y;
			viewer.setZoom(Math.max(touches.ZoomValueMin, Math.min(touches.ZoomValueMax, 100 * pinch.zoom * room / pinch.room)) / 100);
		} else {
			viewer.scrollToXY(viewer.scrollY + pinch.y - y, viewer.scrollX + pinch.x - x);
		}
		pinch.x = x;
		pinch.y = y;
	}

	const comeDown = Touches.onTouchStart;
	Touches.onTouchStart = function () {
		const answer = comeDown.apply(this, arguments), at = AscCommon.MobileTouchMode.Zoom === this.Mode ? betweenFingers(this) : null;
		pinch = at && {x: at.x, y: at.y, room: at.room, zoom: 0, next: null, frame: 0};
		return answer;
	};
	const move = Touches.onTouchMove;
	Touches.onTouchMove = function (e) {
		if (!pinch)
			return move.apply(this, arguments);
		this.checkPointerMultiTouchAdd(e);
		pinch.next = betweenFingers(this) || pinch.next;
		// Each finger tells for itself where it is. Between the two they would seem to be further from each other.
		pinch.frame = pinch.frame || window.requestAnimationFrame(() => { if (pinch && pinch.frame) follow(this); });
		AscCommon.stopEvent(e);
		return false;
	};
	const leave = Touches.onTouchEnd;
	Touches.onTouchEnd = function () {
		if (pinch) {
			const viewer = this.Api.DocumentRenderer;
			if (pinch.frame)
				follow(this);
			pinch = null;
			viewer.skipClearZoomCoord = false;
			viewer.clearZoomCoord();
		}
		return leave.apply(this, arguments);
	};

	// ---- choosing text ----

	/** A corner of a letter, as px from the upper left corner of the viewer. */
	function onScreen(viewer, page, x, y) {
		const matrix = viewer.getPDFDoc().pagesTransform[page].invert;
		return {"x": matrix.TransformPointX(x, y), "y": matrix.TransformPointY(x, y)};
	}

	/** @returns {{start: {top, bottom}, end: {top, bottom}}|null} the first edge of the first letter and the last one of the last, each a {x, y} */
	function chosen(api) {
		const viewer = api.DocumentRenderer;
		if (!viewer || !viewer.file || !viewer.file.Selection.IsSelection)
			return null;
		const pages = viewer.file.getSelectionQuads().filter(function (page) { return 0 < page.quads.length; });
		if (!pages.length)
			return null;
		const first = pages[0], last = pages[pages.length - 1];
		const start = first.quads[0], end = last.quads[last.quads.length - 1];
		return {
			"start": {"top": onScreen(viewer, first.page, start[0], start[1]), "bottom": onScreen(viewer, first.page, start[4], start[5])},
			"end": {"top": onScreen(viewer, last.page, end[2], end[3]), "bottom": onScreen(viewer, last.page, end[6], end[7])}
		};
	}
	Daftar["chosenInPdf"] = chosen;

	function isNear(now, x, y) {
		const corners = [now["start"]["top"], now["start"]["bottom"], now["end"]["top"], now["end"]["bottom"]];
		const xs = corners.map(function (corner) { return corner["x"]; }), ys = corners.map(function (corner) { return corner["y"]; });
		return x >= Math.min.apply(null, xs) - NEAR && x <= Math.max.apply(null, xs) + NEAR &&
			y >= Math.min.apply(null, ys) - NEAR && y <= Math.max.apply(null, ys) + NEAR;
	}

	const hasLetters = (text) => Array.from(text || "").some((letter) => letter.trim() && undefined === AscCommon.g_aPunctuation[letter.charCodeAt(0)]);

	/**
	 * A finger rests on the page: the word there is chosen, and the engine does nothing more with this finger. The engine
	 * finds none before the first letter of a line and behind the last one, and between two words it takes the space. So the
	 * finger counts as a little further to the side then. x, y: px in the window
	 */
	Daftar["choosePdfWord"] = function (api, x, y) {
		const viewer = api.DocumentRenderer, file = viewer.file;
		api.WordControl.MobileTouchManager.rest(false);
		file.removeSelection();
		for (const aside of [0, NEAR / 3, -NEAR / 3, NEAR * 2 / 3, -NEAR * 2 / 3, NEAR, -NEAR]) {
			const at = viewer.getPageByCoords2(x + aside, y);
			if (at)
				file.selectWholeWord(at.index, at.x, at.y);
			const now = chosen(api);
			if (now && isNear(now, x - viewer.x, y - viewer.y) && hasLetters(api.asc_GetSelectedText()))
				break;
			file.removeSelection();
		}
		file.onUpdateOverlay();
	};

	/** A finger has taken one end of what is chosen. The other one stays where it is. */
	Daftar["holdPdfEnd"] = function (api, isLast) {
		const file = api.DocumentRenderer.file, now = file.sortSelection(), kept = file.Selection;
		const first = {page: now.Page1, line: now.Line1, glyph: now.Glyph1}, last = {page: now.Page2, line: now.Line2, glyph: now.Glyph2};
		const stays = isLast ? first : last, moves = isLast ? last : first;
		kept.Page1 = stays.page;
		kept.Line1 = stays.line;
		kept.Glyph1 = stays.glyph;
		kept.Page2 = moves.page;
		kept.Line2 = moves.line;
		kept.Glyph2 = moves.glyph;
	};

	/** That end goes to the letter at this place of the window. */
	Daftar["movePdfEnd"] = function (api, x, y) {
		const viewer = api.DocumentRenderer, file = viewer.file, at = viewer.getPageByCoords2(x, y);
		const place = at && file.getNearestPos(at.index, at.x, at.y);
		if (!place || place.Line < 0)
			return;
		const kept = file.Selection;
		kept.Page2 = at.index;
		kept.Line2 = place.Line;
		kept.Glyph2 = place.Glyph;
		kept.quads = [];
		file.onUpdateOverlay();
	};

	Daftar["choosePdfNothing"] = function (api) {
		const file = api.DocumentRenderer.file;
		file.removeSelection();
		file.onUpdateOverlay();
	};

	// ---- the text of all pages ----

	const READING = 15, PATIENCE = 5000; // ms: so long it reads without a break, and so long it waits for a font that is being fetched
	let afterwards = [];

	/**
	 * Runs fn when the text of all pages has been read, which takes a while in a long file. The engine itself would do
	 * without the pages whose fonts are still on their way.
	 */
	function withText(viewer, fn) {
		afterwards.push(fn);
		if (1 === afterwards.length)
			readText(viewer, Date.now() + PATIENCE);
	}
	function readText(viewer, until) {
		const file = viewer.file, end = Date.now() + READING;
		const left = file.pages.filter(function (page) { return null === page.text && undefined !== page.originIndex; });
		if (left.length && Daftar["readPdfBeside"](viewer)) { // pdf-paint.js puts it into the pages
			setTimeout(function () { readText(viewer, until); }, 30);
			return;
		}
		let read = 0;
		for (let i = 0; i < left.length && Date.now() < end; ++i) {
			left[i].text = file.getText(left[i].originIndex);
			if (null !== left[i].text)
				++read;
		}
		if (read < left.length && (read || Date.now() < until)) {
			setTimeout(function () { readText(viewer, read ? Date.now() + PATIENCE : until); }, 30);
			return;
		}
		file.destroyText();
		viewer.isFullText = true;
		const all = afterwards;
		afterwards = [];
		all.forEach(function (fn) { fn(); });
	}

	/** The engine's own way chooses nothing in a file whose last page has no text. */
	Daftar["chooseAllInPdf"] = function (api) {
		const viewer = api.DocumentRenderer, file = viewer.file;
		withText(viewer, function () {
			let last = file.pages.length - 1, lines = 0;
			while (0 < last && !file.getPageTextStream(last))
				--last;
			const stream = file.getPageTextStream(last);
			if (!stream)
				return;
			for (; stream.pos < stream.size; ++lines) {
				stream.Skip(8);
				if (stream.GetChar()) // the line is not level
					stream.Skip(8);
				stream.Skip(12);
				const letters = stream.GetLong();
				stream.Skip(12 * letters - 4);
			}
			file.removeSelection();
			const chosen = file.Selection;
			chosen.Glyph1 = -2; // before the first one
			chosen.Page2 = last;
			chosen.Line2 = lines - 1;
			chosen.Glyph2 = -1; // behind the last one
			chosen.IsSelection = true;
			file.onUpdateSelection();
			file.onUpdateOverlay();
		});
	};

	// ---- searching ----

	let searches = 0;

	/**
	 * Goes to the next or the last place with this text, at first to one on the page that is seen.
	 * @param {{matchCase: boolean, whole: boolean}} options
	 * @param {() => void} done  At first the text of all pages has to be read, and then this is called only later, or never when something else is looked for meanwhile.
	 */
	Daftar["findInPdf"] = function (api, text, options, isNext, done) {
		const viewer = api.DocumentRenderer, props = new AscCommon.CSearchSettings();
		props.SetText(text);
		props.SetMatchCase(!!options["matchCase"]);
		props.SetWholeWords(!!options["whole"]);
		viewer.IsSearch = true;
		const turn = ++searches;
		withText(viewer, function () {
			if (!viewer.IsSearch || turn !== searches)
				return;
			viewer.findText(props, isNext);
			done();
		});
	};

	/** @returns {[number, number]} which of how many places, from 1 */
	Daftar["placeInPdf"] = function (api) {
		const search = api.DocumentRenderer.getPDFDoc().SearchEngine;
		return [search.CurId + 1, search.Count];
	};

	Daftar["endFindInPdf"] = function (api) {
		const viewer = api.DocumentRenderer;
		viewer.IsSearch = false;
		viewer.onUpdateOverlay();
	};
})(window);
