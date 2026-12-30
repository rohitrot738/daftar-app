// Marks in a PDF: what web/js/pdf/engine.js needs from inside the engine's viewer.
// Our page opens a PDF for reading only, so that no finger changes anything by itself. The functions here lift that for as long
// as they run. Places in a page are in points from its upper left corner, places on the screen in px.
// Compiled together with the editor for documents, which the viewer is a part of.
(function (window) {
	const Daftar = window["Daftar"];
	const TYPES = AscPDF.ANNOTATIONS_TYPES;
	const KINDS = [
		["highlight", TYPES.Highlight], ["underline", TYPES.Underline], ["strikeout", TYPES.Strikeout], ["squiggly", TYPES.Squiggly],
		["ink", TYPES.Ink], ["note", TYPES.Text], ["text", TYPES.FreeText]
	];
	const NOTE = 21, NEAR = 16; // px: so large is the sign of a note at any zoom, and so far from a mark a finger still means it
	const LEAST = 0.01; // points: the engine cannot place a stroke without any width or height
	const Api = AscCommon.PDFEditorApi.prototype;

	// ---- what the file has ----

	let strange = new Set(); // the numbers of the marks and fields in the file that the engine did not take over

	const make = Api.initDocumentRenderer;
	Api.initDocumentRenderer = function () {
		const isNew = !this.DocumentRenderer;
		make.call(this);
		if (!isNew)
			return;
		const viewer = this.DocumentRenderer, open = viewer.openAnnots;
		viewer.openAnnots = function () {
			open.apply(this, arguments);
			strange = new Set();
			learn(this, new Set());
		};
	};

	/** After opening, or when another file was added to it. before: the numbers that it had until then */
	Daftar["learnOfPdf"] = learn;
	function learn(viewer, before) {
		const doc = viewer.getPDFDoc(), taken = numbersIn(doc);
		numbersInFile(viewer).forEach(function (number) {
			if (before.has(number))
				return;
			strange.delete(number); // that was another one, of a file that is no longer in it
			if (!taken.has(number))
				strange.add(number);
		});
		doc.widgets.forEach(function (field) { // the engine takes some for changed that nobody has touched
			if (!before.has(field.GetApIdx()))
				field._wasChanged = false;
		});
	}

	const numberOf = (info) => info["AP"]["i"];
	Daftar["numbersInPdf"] = numbersInFile;
	/** The numbers of all marks, answers and fields that the file has by itself. */
	function numbersInFile(viewer) {
		const native = viewer.file.nativeFile;
		return new Set(native["getAnnotationsInfo"]().concat(native["getInteractiveFormsInfo"]()["Fields"] || []).map(numberOf));
	}
	function numbersIn(doc) {
		const numbers = new Set();
		doc.annots.forEach(function (mark) {
			numbers.add(mark.GetApIdx());
			mark.GetReplies().forEach(function (answer) { numbers.add(answer.GetApIdx()); });
		});
		doc.widgets.forEach(function (field) { numbers.add(field.GetApIdx()); });
		return numbers;
	}

	// ---- the way into the file ----

	/** Does something that can be undone at once. */
	Daftar["actInPdf"] = act;
	function act(api, fn) {
		const doc = api.DocumentRenderer.getPDFDoc();
		return unlocked(function () { return doc.DoAction(function () { return fn(doc); }, AscDFH.historydescription_Pdf_AddHighlightAnnot, doc); });
	}
	function unlocked(fn) {
		const lock = AscCommon.CollaborativeEditing;
		let times = 0;
		for (; lock.Get_GlobalLock(); ++times)
			lock.Set_GlobalLock(false);
		try {
			return fn();
		} finally {
			for (; times; --times)
				lock.Set_GlobalLock(true);
		}
	}

	/** @returns {{undo: boolean, redo: boolean}} whether there is something to undo, and to do again. The engine allows the second only to those who change text. */
	Daftar["canUndoInPdf"] = function (api) {
		const {History: all, LocalHistory: own} = api.DocumentRenderer.getPDFDoc();
		return {"undo": !!(all.Can_Undo() || own.Can_Undo()), "redo": !!(all.Can_Redo() || own.Can_Redo())};
	};

	/** @param {boolean} isForward  does again what was undone */
	Daftar["undoInPdf"] = function (api, isForward) {
		const doc = api.DocumentRenderer.getPDFDoc();
		unlocked(function () {
			if (isForward)
				doc.DoRedo();
			else
				doc.DoUndo();
		});
	};

	/** Whether pages were turned, moved, taken out or added. */
	function hasOtherPages(viewer) {
		const pages = viewer.file.pages;
		return pages.length !== viewer.file.originalPagesCount || pages.some(function (page, i) { return i !== page.originIndex || page.Rotate !== page.originRotate; });
	}
	/** Of the marks and fields that the file has by itself, those that somebody took out. */
	function goneFrom(viewer, inFile) {
		const now = numbersIn(viewer.getPDFDoc());
		return Array.from(inFile).filter(function (number) { return !now.has(number) && !strange.has(number); });
	}

	/**
	 * What has changed since the file was opened, for the converter to put into it. The engine would write marks anew that nobody
	 * has touched, in its own way, and take out those that it does not know. Here every other mark stays as the file has it.
	 * @returns {Uint8Array|null} null: nothing
	 */
	Daftar["pdfChanges"] = function (api) {
		const viewer = api.DocumentRenderer, doc = viewer.getPDFDoc(), native = viewer.file.nativeFile, inFile = numbersInFile(viewer);
		const things = doc.annots.concat(doc.widgets);
		const isChanged = (thing) => thing.IsChanged() || !inFile.has(thing.GetApIdx());
		if (!hasOtherPages(viewer) && !goneFrom(viewer, inFile).length && !things.some(isChanged) && !doc.annots.some(function (mark) { return mark.GetReplies().some(isChanged); }))
			return null;
		const isKnown = (info) => !strange.has(numberOf(info));
		const marks = native["getAnnotationsInfo"], fields = native["getInteractiveFormsInfo"];
		native["getAnnotationsInfo"] = function () { return marks.call(native).filter(isKnown); };
		native["getInteractiveFormsInfo"] = function () {
			const found = fields.call(native);
			return found["Fields"] ? Object.assign({}, found, {"Fields": found["Fields"].filter(isKnown)}) : found;
		};
		things.forEach(function (thing) { thing.IsNeedWriteOnSave = function () { return isChanged(thing); }; });
		try {
			return viewer.Save().slice();
		} finally {
			things.forEach(function (thing) { delete thing.IsNeedWriteOnSave; });
			delete native["getAnnotationsInfo"];
			delete native["getInteractiveFormsInfo"];
		}
	};

	/** [width, height, how far it is turned]: points and degrees */
	function sizeOf(page) {
		const inPoints = (size) => Math.round(size * 72 / page.Dpi);
		return [inPoints(page.W), inPoints(page.H), (page.Rotate % 360 + 360) % 360];
	}

	/**
	 * What the file has with these changes, for lookIntoPdf() to find it there.
	 * @returns {{pages: number, marks: number, sizes: number[][], texts: Object<string, string>, isLess: boolean}} how many pages and marks, and each page as sizeOf() tells it.
	 *   texts: what was written into the fields of a form, by their names. isLess: something was taken out of the file
	 */
	Daftar["pdfCounts"] = function (api) {
		const viewer = api.DocumentRenderer, doc = viewer.getPDFDoc(), pages = viewer.file.pages, inFile = numbersInFile(viewer), gone = new Set(goneFrom(viewer, inFile));
		const isThere = (function (left) { return function (info) { return left.has(info["page"]) && !gone.has(numberOf(info)); }; })(new Set(pages.map(function (page) { return page.originIndex; })));
		const added = doc.annots.filter(function (mark) { return 0 <= mark.GetPage(); }).flatMap(function (mark) { return [mark].concat(mark.GetReplies()); });
		return {
			"pages": pages.length, "sizes": pages.map(sizeOf), "texts": Daftar["textsWritten"](api),
			"marks": viewer.file.nativeFile["getAnnotationsInfo"]().filter(isThere).length + added.filter(function (mark) { return !inFile.has(mark.GetApIdx()); }).length,
			"isLess": 0 < gone.size || pages.filter(function (page) { return undefined !== page.originIndex; }).length < viewer.file.originalPagesCount
		};
	};

	/** What is in a finished file. @returns {{pages: number, marks: number, sizes: number[][], texts: Object<string, string>}|null} null: it does not open */
	Daftar["lookIntoPdf"] = function (bytes, password) {
		return withPdf(bytes, password, function (file) {
			return file.isValid() ? {
				"pages": file.pages.length, "marks": file.nativeFile["getAnnotationsInfo"]().length, "sizes": file.pages.map(sizeOf),
				"texts": Daftar["textsInPdf"](file.nativeFile["getInteractiveFormsInfo"]())
			} : null;
		});
	};
	/** Opens another file for a moment. fn gets it, also when it is still locked. @returns {*} what fn has made of it. null: it does not open */
	Daftar["withPdf"] = withPdf;
	function withPdf(bytes, password, fn) {
		const viewer = window["AscViewer"], shown = window["drawingFile"];
		let file;
		try {
			file = viewer.createFile(bytes);
			if (file && file.isNeedPassword())
				viewer.setFilePassword(file, password);
			return file ? fn(file) : null;
		} finally {
			if (file)
				file.close();
			window["drawingFile"] = shown;
		}
	}

	// ---- when ----

	// The engine writes 5½ hours east of Greenwich, as in India, as "+06'0-30'": an hour too late, and nobody can read it.
	[
		AscPDF.CAnnotationBase, AscPDF.CAnnotationCircle, AscPDF.CAnnotationFreeText, AscPDF.CAnnotationInk, AscPDF.CAnnotationLine, AscPDF.CAnnotationLink,
		AscPDF.CAnnotationPolyLine, AscPDF.CAnnotationPolygon, AscPDF.CAnnotationSquare, AscPDF.CAnnotationStamp // these took over the functions of the first
	].forEach(function (Mark) {
		const its = Mark.prototype, changed = its.GetModDate, made = its.GetCreationDate;
		its.GetModDate = function (isForFile) { return isForFile ? inFile(changed.call(this)) : changed.call(this); };
		its.GetCreationDate = function (isForFile) { return isForFile ? inFile(made.call(this)) : made.call(this); };
	});

	/** D:20260105103000Z */
	function inFile(time) {
		const at = new Date(Number(time));
		return undefined === time || null === time || isNaN(at.getTime()) ? undefined : "D:" + at.toISOString().slice(0, 19).replace(/\D/g, "") + "Z";
	}

	// ---- which marks there are ----

	const kindOf = (mark) => (KINDS.find(function (kind) { return kind[1] === mark.GetType(); }) || ["other"])[0];
	const isMark = (mark) => !mark.IsLink() && !mark.IsHidden();
	const isNote = (mark) => TYPES.Text === mark.GetType();
	const isWritten = (mark) => TYPES.FreeText === mark.GetType();
	const find = (api, id) => api.DocumentRenderer.getPDFDoc().annots.find(function (mark) { return id === mark.GetId(); });

	const inHex = (part) => Math.round(part).toString(16).padStart(2, "0").toUpperCase();
	const inParts = (color) => [0, 2, 4].map(function (from) { return parseInt(color.substr(from, 2), 16) / 255; });
	function colorOf(mark) {
		const color = isNote(mark) ? mark.GetFillColor() : mark.GetBorderColor();
		if (!color || !color.length)
			return "";
		const parts = mark.GetRGBColor(color);
		return inHex(parts.r) + inHex(parts.g) + inHex(parts.b);
	}

	const textOf = (mark) => { const text = mark.GetContents(); return "string" === typeof text ? text : ""; };
	const saidIn = (mark) => ({"by": mark.GetAuthor() || "", "time": Number(mark.GetModDate()) || 0, "text": textOf(mark)});
	const wholeOf = (mark) => (textOf(mark) && !isWritten(mark) ? [mark] : []).concat(mark.GetReplies()); // the comment and its answers. What is written on the page is none

	/**
	 * In the order of the pages, without links.
	 * @returns {{id: string, page: number, kind: string, color: string, opacity: number, width: number, by: string, time: number, said: {by: string, time: number, text: string}[]}[]}
	 *   page counts from 0. kind: "highlight", "underline", "strikeout", "squiggly", "ink", "note", "text" or "other". said: the comment on it and the answers.
	 *   What is written on a page has also {text: string, size: number, isPlain: boolean}, see textOfPdfMark()
	 */
	Daftar["marksInPdf"] = function (api) {
		const places = new Map();
		const marks = api.DocumentRenderer.getPDFDoc().annots.filter(function (mark) { return isMark(mark) && 0 <= mark.GetPage(); }); // the marks of a page that was taken out are still there
		marks.forEach(function (mark) { places.set(mark, boxOf(mark)); });
		marks.sort(function (one, other) { return one.GetPage() - other.GetPage() || places.get(one)[1] - places.get(other)[1]; });
		return marks.map(function (mark) {
			return Object.assign({
				"id": mark.GetId(), "page": mark.GetPage(), "kind": kindOf(mark), "color": colorOf(mark), "opacity": mark.GetOpacity(), "width": undefined === mark.GetBorderWidth() ? 1 : mark.GetBorderWidth(),
				"by": mark.GetAuthor() || "", "time": Number(mark.GetModDate()) || 0, "said": wholeOf(mark).map(saidIn)
			}, isWritten(mark) ? Daftar["textOfPdfMark"](mark) : null);
		});
	};

	// ---- where they are ----

	const matrixOf = (viewer, page) => viewer.getPDFDoc().pagesTransform[page].invert; // from the page to the screen
	/** px for one point. */
	function scaleOf(viewer, page) {
		const matrix = matrixOf(viewer, page);
		return Math.hypot(matrix.TransformPointX(1, 0) - matrix.TransformPointX(0, 0), matrix.TransformPointY(1, 0) - matrix.TransformPointY(0, 0));
	}

	const boxAround = (xs, ys) => [Math.min.apply(null, xs), Math.min.apply(null, ys), Math.max.apply(null, xs), Math.max.apply(null, ys)];
	const boxOfQuad = (quad) => boxAround([quad[0], quad[2], quad[4], quad[6]], [quad[1], quad[3], quad[5], quad[7]]);

	/** [left, top, right, bottom] in points. scale: a note is as large on the screen at any zoom, so it needs this */
	function boxOf(mark, scale) {
		const box = mark.GetRect();
		return isNote(mark) ? [box[0], box[1], box[0] + NOTE / (scale || 1), box[1] + NOTE / (scale || 1)] : box;
	}

	const fromBox = (box, x, y) => Math.hypot(Math.max(box[0] - x, 0, x - box[2]), Math.max(box[1] - y, 0, y - box[3]));
	function fromStroke(path, x, y) {
		let least = Math.hypot(path[0] - x, path[1] - y);
		for (let i = 2; i + 1 < path.length; i += 2) {
			const left = path[i - 2], top = path[i - 1], across = path[i] - left, down = path[i + 1] - top;
			const along = Math.min(1, Math.max(0, ((x - left) * across + (y - top) * down) / (across * across + down * down || 1)));
			least = Math.min(least, Math.hypot(left + along * across - x, top + along * down - y));
		}
		return least;
	}
	/** How far a place in the page is from a mark, in points. 0: on it */
	function distance(mark, x, y, scale) {
		if (TYPES.Ink === mark.GetType() && mark.GetInkPoints().length)
			return Math.max(0, Math.min.apply(null, mark.GetInkPoints().map(function (path) { return fromStroke(path, x, y); })) - (mark.GetBorderWidth() || 0) / 2);
		if (mark.GetQuads && mark.GetQuads() && mark.GetQuads().length)
			return Math.min.apply(null, mark.GetQuads().map(function (quad) { return fromBox(boxOfQuad(quad), x, y); }));
		return fromBox(boxOf(mark, scale), x, y);
	}

	/**
	 * The mark that a finger means, the upper one of two. x, y: px in the window.
	 * @param {boolean} onlyInk  what is drawn, for the eraser
	 * @returns {string|null} its id
	 */
	Daftar["markInPdfAt"] = function (api, x, y, onlyInk) {
		const viewer = api.DocumentRenderer, at = viewer.getPageByCoords(x, y);
		if (!at)
			return null;
		const scale = scaleOf(viewer, at.index);
		let found = null, least = NEAR / scale;
		viewer.getPDFDoc().annots.forEach(function (mark) {
			if (mark.GetPage() !== at.index || !isMark(mark) || (onlyInk && TYPES.Ink !== mark.GetType()))
				return;
			const far = distance(mark, at.x, at.y, scale);
			if (far <= least) {
				least = far;
				found = mark.GetId();
			}
		});
		return found;
	};

	/**
	 * A place of the window in its page.
	 * @param {number} [page]  in this one, or at its edge when the place is beside it
	 * @returns {{page: number, x: number, y: number, scale: number}|null} scale: px for one point. null: there is no page
	 */
	Daftar["placeOnPdfPage"] = function (api, x, y, page) {
		const viewer = api.DocumentRenderer, at = undefined === page ? viewer.getPageByCoords(x, y) : {index: page};
		if (!at)
			return null;
		const matrix = viewer.getPDFDoc().pagesTransform[at.index].normal, size = viewer.file.pages[at.index];
		const across = matrix.TransformPointX(x - viewer.x, y - viewer.y), down = matrix.TransformPointY(x - viewer.x, y - viewer.y);
		const left = Math.max(0, Math.min(size.W, across)), top = Math.max(0, Math.min(size.H, down));
		return undefined === page && (left !== across || top !== down) ? null : {"page": at.index, "x": left, "y": top, "scale": scaleOf(viewer, at.index)};
	};

	/**
	 * Where a part of a page is seen.
	 * @param {number[]} box  [left, top, right, bottom] in points
	 * @returns {{left: number, top: number, right: number, bottom: number}} px from the upper left corner of the viewer
	 */
	function seenBox(api, page, box) {
		const matrix = matrixOf(api.DocumentRenderer, page), corners = [[box[0], box[1]], [box[2], box[1]], [box[0], box[3]], [box[2], box[3]]];
		const seen = boxAround(
			corners.map(function (corner) { return matrix.TransformPointX(corner[0], corner[1]); }),
			corners.map(function (corner) { return matrix.TransformPointY(corner[0], corner[1]); })
		);
		return {"left": seen[0], "top": seen[1], "right": seen[2], "bottom": seen[3]};
	}
	Daftar["boxSeenInPdf"] = seenBox;
	Daftar["pageSeenInPdf"] = function (api, page) {
		const size = api.DocumentRenderer.file.pages[page];
		return seenBox(api, page, [0, 0, size.W, size.H]);
	};

	/** Scrolls until it is in the upper part of the screen. find: tells where it is seen, or null */
	Daftar["goToInPdf"] = goTo;
	function goTo(api, find) {
		const viewer = api.DocumentRenderer;
		viewer.paint(function () {
			const seen = find();
			if (!seen)
				return;
			const aside = seen["left"] < 0 || seen["left"] > viewer.width - NOTE ? seen["left"] - viewer.width / 4 : 0;
			viewer.scrollToXY(Math.max(0, viewer.scrollY + seen["top"] - viewer.height / 4), Math.max(0, viewer.scrollX + aside));
		});
	}

	/** Where a mark is seen, as seenBox() tells it. null: there is none */
	function seenAt(api, id) {
		const mark = find(api, id);
		return mark ? seenBox(api, mark.GetPage(), boxOf(mark, scaleOf(api.DocumentRenderer, mark.GetPage()))) : null;
	}
	Daftar["markSeenInPdf"] = seenAt;
	Daftar["goToPdfMark"] = function (api, id) { goTo(api, function () { return seenAt(api, id); }); };

	// ---- making and changing them ----

	Daftar["addToPdf"] = add;
	function add(doc, type, page, box, by) {
		const now = Date.now();
		const mark = doc.AddAnnotByProps({rect: box, page: page, name: AscCommon.CreateGUID(), type: type, creationDate: now, modDate: now, hidden: false});
		mark.SetAuthor(by);
		return mark;
	}
	function paint(mark, color) {
		if (isNote(mark))
			mark.SetFillColor(inParts(color));
		else
			mark.SetBorderColor(inParts(color));
	}
	const isSame = (quads, others) => quads.length === others.length &&
		quads.every(function (quad, i) { return quad.every(function (part, k) { return Math.abs(part - others[i][k]) < 1; }); });

	/**
	 * Marks the chosen text. What has such a mark already gets the new colour.
	 * @param {string} kind  "highlight", "underline", "strikeout" or "squiggly"
	 * @param {string} color  "RRGGBB"
	 * @param {number} opacity  0…1
	 * @param {string} [text]  a comment on it
	 * @returns {string[]} the ids, one for each page
	 */
	Daftar["markChosenInPdf"] = function (api, kind, color, opacity, by, text) {
		const type = KINDS.find(function (one) { return kind === one[0]; })[1];
		const chosen = api.DocumentRenderer.file.getSelectionQuads().filter(function (page) { return 0 < page.quads.length; });
		if (!chosen.length)
			return [];
		return act(api, function (doc) {
			return chosen.map(function (part, i) {
				const quads = part.quads.map(function (quad) { return quad.slice(); });
				let mark = doc.annots.find(function (one) { return part.page === one.GetPage() && type === one.GetType() && isMark(one) && isSame(quads, one.GetQuads()); });
				if (!mark) {
					const box = boxAround(quads.flatMap(function (quad) { return [quad[0], quad[2], quad[4], quad[6]]; }), quads.flatMap(function (quad) { return [quad[1], quad[3], quad[5], quad[7]]; }));
					mark = add(doc, type, part.page, [box[0] - 1, box[1] - 1, box[2] + 1, box[3] + 1], by);
					mark.SetQuads(quads);
				}
				paint(mark, color);
				mark.SetOpacity(opacity);
				if (text && !i)
					say(doc, mark, text, by);
				return mark.GetId();
			});
		}) || [];
	};

	/** The engine draws lines without round ends: one that goes nowhere cannot be seen. So a dot is a very small circle. */
	function dotAt(x, y, width) {
		const path = [];
		for (let i = 0; i < 10; i++) // the corners of an octagon, and past the first one again
			path.push(x + width / 8 * Math.cos(i * Math.PI / 4), y + width / 8 * Math.sin(i * Math.PI / 4));
		return path;
	}

	/**
	 * @param {number[][]} strokes  each [x, y, x, y, …] in points
	 * @param {number} width  in points
	 * @returns {string} the id
	 */
	Daftar["drawInPdf"] = function (api, page, strokes, color, width, opacity, by) {
		const paths = strokes.map(function (stroke) { return 2 < stroke.length ? stroke.slice() : dotAt(stroke[0], stroke[1], width); });
		const all = (from) => paths.flatMap(function (path) { return path.filter(function (_, i) { return from === i % 2; }); });
		const box = boxAround(all(0), all(1)), last = paths[paths.length - 1];
		if (box[2] - box[0] < LEAST)
			last[last.length - 2] += LEAST;
		if (box[3] - box[1] < LEAST)
			last[last.length - 1] += LEAST;
		return act(api, function (doc) {
			const mark = add(doc, TYPES.Ink, page, [box[0] - width, box[1] - width, box[2] + width, box[3] + width], by);
			mark.SetBorderWidth(width);
			mark.SetInkPoints(paths);
			paint(mark, color);
			mark.SetOpacity(opacity);
			return mark.GetId();
		});
	};

	/** A sign with a text behind it. x, y: its middle, in points @returns {string} the id */
	Daftar["noteInPdf"] = function (api, page, x, y, text, by) {
		const viewer = api.DocumentRenderer, size = viewer.file.pages[page], side = NOTE / scaleOf(viewer, page);
		const left = Math.max(0, Math.min(size.W - side, x - side / 2)), top = Math.max(0, Math.min(size.H - side, y - side / 2));
		return act(api, function (doc) {
			const mark = add(doc, TYPES.Text, page, [left, top, left + 20, top + 20], by);
			mark.SetContents(text);
			return mark.GetId();
		});
	};

	/** @param {{color?: string, opacity?: number, width?: number}} changes  what is not named stays */
	Daftar["changePdfMark"] = function (api, id, changes) {
		const mark = find(api, id);
		act(api, function () {
			if (changes["color"])
				paint(mark, changes["color"]);
			if (undefined !== changes["opacity"])
				mark.SetOpacity(changes["opacity"]);
			if (undefined !== changes["width"])
				mark.SetBorderWidth(changes["width"]);
			mark.SetModDate(Date.now());
		});
	};

	/**
	 * What is said about a mark.
	 * @param {object} change  add: a text, which is the comment, or an answer when there is one. Or said: its number in "said" and text: its new words, or null to take that answer away
	 */
	Daftar["talkOnPdfMark"] = function (api, id, change, by) {
		const mark = find(api, id), { "add": added, "said": number, "text": text } = change;
		act(api, function (doc) {
			const one = wholeOf(mark)[number];
			if (added !== undefined)
				say(doc, mark, added, by);
			else if (text !== null)
				one.SetContents(text);
			else
				removeAnswer(mark, one);
		});
	};
	function say(doc, mark, text, by) {
		const isOfOthers = textOf(mark) || isWritten(mark) || (mark.GetAuthor() && mark.GetAuthor() !== by); // a mark keeps its author, so what somebody else says is an answer
		const one = isOfOthers ? answerTo(doc, mark) : mark;
		one.SetAuthor(by);
		one.SetModDate(Date.now());
		one.SetContents(text);
	}
	function answerTo(doc, mark) {
		const answer = new AscPDF.CAnnotationText(AscCommon.CreateGUID(), mark.GetRect().slice(), doc);
		answer.SetCreationDate(Date.now());
		answer.SetDisplay(window["AscPDF"].Api.Types.display["visible"]);
		answer.SetInReplyTo(mark);
		AscCommon.History.Add(changeOf(mark, mark.GetReplies().length, answer, true)); // AddReply() of the engine needs a mark that has a text
		mark.GetReplies().push(answer);
		return answer;
	}
	const changeOf = (mark, place, answer, isAdded) => new AscDFH.changesFactory[AscDFH.historyitem_type_Pdf_Annot_Reply](mark, place, [answer], isAdded);
	function removeAnswer(mark, answer) {
		const place = mark.GetReplies().indexOf(answer);
		AscCommon.History.Add(changeOf(mark, place, answer, false));
		mark.GetReplies().splice(place, 1);
	}

	/** The mark stays, and what was said about it goes. */
	Daftar["silencePdfMark"] = function (api, id) {
		const mark = find(api, id);
		act(api, function () { // RemoveComment() of the engine makes new answers when it is undone, and what was done to the old ones before stays
			mark.GetReplies().slice().reverse().forEach(function (answer) { removeAnswer(mark, answer); });
			if (!isWritten(mark))
				mark.SetContents(undefined);
		});
	};

	Daftar["removePdfMarks"] = function (api, ids) {
		act(api, function (doc) { ids.forEach(function (id) { doc.RemoveAnnot(id); }); });
	};
})(window);
