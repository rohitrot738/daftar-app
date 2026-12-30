// Recorded changes, as the menu "review" needs them: a list in the order of the text, one change after the other, and
// the file as it will be or as it was. The engine tells of the changes at the caret only in events that a finger does
// not cause. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;
	const TYPES = Asc.c_oAscRevisionsChangeType, MODES = Asc.c_oAscDisplayModeInReview;

	const KINDS = new Map([
		[TYPES.TextAdd, "added"], [TYPES.TextRem, "removed"], [TYPES.ParaAdd, "added"], [TYPES.ParaRem, "removed"], [TYPES.TextPr, "textLook"],
		[TYPES.ParaPr, "paragraphLook"], [TYPES.TablePr, "tableLook"], [TYPES.TableRowPr, "rowLook"], [TYPES.RowsAdd, "rowsAdded"], [TYPES.RowsRem, "rowsRemoved"]
	]);
	const isMark = (change) => change.GetType() === TYPES.ParaAdd || change.GetType() === TYPES.ParaRem;
	const OBJECTS = ["picture", "shape", "chart", "equation"]; // by c_oAscRevisionsObjectType

	// Word keeps the time by the clock of the writer, and a change has no other. The engine takes it for UTC.
	const review = AscWord.ReviewInfo.prototype, update = review.Update;
	review.Update = function () {
		const before = this.DateTime;
		update.call(this);
		if (this.DateTime !== before)
			this.DateTime -= new Date(this.DateTime).getTimezoneOffset() * 60000;
	};
	const timeOf = function (change) {
		const clock = Number(change.GetDateTime());
		return clock ? clock + new Date(clock).getTimezoneOffset() * 60000 : null;
	};

	// ---- the look of text: what is another way than before ----

	const TEXT = {
		"bold": ["Bold", "BoldCS"], "italic": ["Italic", "ItalicCS"], "underline": ["Underline"], "strike": ["Strikeout", "DStrikeout"], "font": ["RFonts"],
		"size": ["FontSize", "FontSizeCS"], "colour": ["Color", "Unifill", "TextFill"], "marker": ["HighLight", "Shd"], "raised": ["VertAlign", "Position"],
		"spacing": ["Spacing"], "caps": ["Caps", "SmallCaps"], "style": ["RStyle"], "language": ["Lang"]
	};
	const PARAGRAPH = {
		"style": ["PStyle"], "align": ["Jc"], "indent": ["Ind"], "lines": ["Spacing"], "list": ["NumPr"], "tabs": ["Tabs"], "border": ["Brd"], "back": ["Shd"],
		"breaks": ["KeepLines", "KeepNext", "PageBreakBefore", "WidowControl"]
	};
	const isSame = (one, other) => one === other || JSON.stringify(one ?? null) === JSON.stringify(other ?? null);

	/** The names in `parts` that differ. A name with a minus: that is switched off. */
	function differences(now, parts, values) {
		const before = now.PrChange, found = [];
		if (!before)
			return found;
		const was = values(before), is = values(now);
		for (const name in parts) {
			const other = parts[name].filter((key) => !isSame(was[key], is[key]));
			if (other.length)
				found.push((other.some((key) => is[key] === false || (is[key] === undefined && was[key] === true)) ? "-" : "") + name);
		}
		return found;
	}
	// The compiler gives the properties of the engine other names, so they get names of ours here.
	const ofText = (pr) => ({
		"Bold": pr.Bold, "BoldCS": pr.BoldCS, "Italic": pr.Italic, "ItalicCS": pr.ItalicCS, "Underline": pr.Underline, "Strikeout": pr.Strikeout, "DStrikeout": pr.DStrikeout,
		"RFonts": pr.RFonts, "FontSize": pr.FontSize, "FontSizeCS": pr.FontSizeCS, "Color": pr.Color, "Unifill": pr.Unifill, "TextFill": pr.TextFill, "HighLight": pr.HighLight,
		"Shd": pr.Shd, "VertAlign": pr.VertAlign, "Position": pr.Position, "Spacing": pr.Spacing, "Caps": pr.Caps, "SmallCaps": pr.SmallCaps, "RStyle": pr.RStyle, "Lang": pr.Lang
	});
	const ofParagraph = (pr) => ({
		"PStyle": pr.PStyle, "Jc": pr.Jc, "Ind": pr.Ind, "Spacing": pr.Spacing, "NumPr": pr.NumPr, "Tabs": pr.Tabs, "Brd": pr.Brd, "Shd": pr.Shd, "KeepLines": pr.KeepLines,
		"KeepNext": pr.KeepNext, "PageBreakBefore": pr.PageBreakBefore, "WidowControl": pr.WidowControl
	});

	function lookOf(change) {
		const paragraph = change.GetElement();
		if (change.GetType() === TYPES.ParaPr)
			return differences(paragraph.Pr, PARAGRAPH, ofParagraph);
		const run = paragraph.GetClassesByPos(change.GetStartPos()).at(-1);
		return run && run.Pr ? differences(run.Pr, TEXT, ofText) : [];
	}

	// ---- the list ----

	const isAtEnd = function (change) { // is there nothing between this text and the mark of its paragraph?
		const { Content: content } = change.GetElement();
		for (let i = change.GetEndPos().Get(0) + 1; i < content.length - 1; ++i) {
			if (!content[i].Is_Empty())
				return false;
		}
		return true;
	};

	/**
	 * What a person takes for one change: a text and the end of its paragraph, or all that has moved.
	 * @returns {{kind: string, change: AscWord.CRevisionsChange, mark?: AscWord.CRevisionsChange}[]}
	 */
	function all(document) {
		const manager = document.TrackRevisionsManager, found = [], moved = new Set();
		manager.ContinueTrackRevisions(true);
		for (const element of manager.ChangesOutline) {
			if (!element.IsUseInDocument())
				continue; // it has left the text since then, with "undo" for example
			for (const change of manager.Changes[element.GetId()] ?? []) {
				if (moved.has(change))
					continue;
				if (change.GetType() === TYPES.MoveMark) {
					const mark = change.GetValue(), whole = mark.IsStart() ? manager.CollectMoveChange(change) : change;
					if (!whole.IsComplexChange())
						continue; // the other end is missing: its texts are changes like others
					whole.GetSimpleChanges().forEach((one) => moved.add(one));
					found.push({kind: mark.IsFrom() ? "movedFrom" : "movedTo", change: whole});
					continue;
				}
				const last = found.at(-1), kind = KINDS.get(change.GetType());
				if (isMark(change) && last && last.kind === kind && last.change.GetElement() === element && last.change.GetUserId() === change.GetUserId() && isAtEnd(last.change))
					last.mark = change;
				else if (kind)
					found.push({kind: kind, change: change});
			}
		}
		return found;
	}

	/** @returns {(string|{object: string})[]} */
	function pieces(change) {
		if (change.IsComplexChange())
			return change.GetSimpleChanges().flatMap((one) => (one.GetType() === TYPES.MoveMark ? [] : pieces(one)));
		if (isMark(change))
			return ["\n"];
		const value = change.GetValue();
		return Array.isArray(value) ? value.map((one) => (typeof one === "string" ? one : {"object": OBJECTS[one]})) : [];
	}

	/**
	 * kind: see KINDS, movedFrom, movedTo, paragraphAdded and paragraphRemoved. pieces: the texts and pictures that have come or gone.
	 * look: what is another way, see TEXT and PARAGRAPH
	 */
	Daftar["changes"] = (api) => all(documentOf(api)).map(({ kind, change }) => ({
		"kind": change.GetType() === TYPES.ParaAdd ? "paragraphAdded" : change.GetType() === TYPES.ParaRem ? "paragraphRemoved" : kind,
		"by": change.GetUserName(), "time": timeOf(change), "pieces": pieces(change),
		"look": kind === "textLook" || kind === "paragraphLook" ? lookOf(change) : []
	}));

	// ---- where they are ----

	const first = (change) => (change.IsComplexChange() ? change.GetSimpleChanges()[0] : change);

	/** In the form in which the engine keeps places in a document. */
	function placeOf(change) {
		const one = first(change), element = one.GetElement(), place = element.GetDocumentPositionFromObject(), start = one.GetStartPos();
		if (element instanceof AscWord.CTable)
			return place.concat({Class: element, Position: start});
		return place.concat({Class: element, Position: start.Get(0)}, {Class: element.Content[start.Get(0)], Position: start.Get(1)});
	}

	/** How many changes begin before the caret, or before the end of what is chosen, or with `isStart` before its start. */
	Daftar["changesBefore"] = function (api, isStart) {
		const document = documentOf(api), caret = document.GetContentPosition(document.IsSelectionUse(), isStart);
		return all(document).filter(({ change }) => AscWord.CompareDocumentPositions(placeOf(change), caret) < 0).length;
	};

	/** The number of the one at the caret, or -1. */
	Daftar["changeHere"] = function (api) {
		const paragraph = documentOf(api).GetCurrentParagraph();
		if (!paragraph)
			return -1;
		const place = paragraph.Get_ParaContentPos(false, false);
		return all(documentOf(api)).findIndex(({ change }) => !(change.GetElement() instanceof AscWord.CTable) && change.GetType() !== TYPES.ParaPr && change.CheckHitByParagraphContentPos(paragraph, place));
	};

	/** From a header the engine does not find the way to what has moved. */
	function enter(change) {
		if (change.IsComplexChange())
			first(change).GetElement().Document_SetThisElementCurrent(false);
	}

	/** @param {function()} showPage  see findText() in search.js */
	Daftar["goToChange"] = function (api, number, showPage) {
		const document = documentOf(api);
		let { change } = all(document)[number];
		if (Daftar["isPhoneView"]() && first(change).GetElement().Parent.IsHdrFtr(false)) {
			showPage();
			({ change } = all(document)[number]);
		}
		enter(change);
		document.private_SelectRevisionChange(change);
		document.UpdateSelection(false);
		document.UpdateInterface(true);
	};

	// ---- to accept or to reject ----

	Daftar["decideChange"] = function (api, number, isAccepted) {
		const document = documentOf(api), manager = document.TrackRevisionsManager;
		const decide = (one) => (isAccepted ? document.AcceptRevisionChange(one) : document.RejectRevisionChange(one));
		const { change, mark } = all(document)[number], element = change.GetElement();
		enter(change);
		Daftar["inOneStep"](document, function () {
			decide(change);
			const left = mark && manager.GetElementChanges(element.GetId()).find(isMark); // it has a new place
			if (left)
				decide(left);
		});
	};

	/** All that are in the chosen text. */
	Daftar["decideChosen"] = function (api, isAccepted) {
		const document = documentOf(api);
		all(document);
		document.TrackRevisionsManager.ClearCurrentChange();
		isAccepted ? document.AcceptRevisionChangesBySelection() : document.RejectRevisionChangesBySelection();
	};

	Daftar["decideAll"] = function (api, isAccepted) {
		all(documentOf(api));
		isAccepted ? api.asc_AcceptAllChanges() : api.asc_RejectAllChanges();
	};

	// ---- the file as it will be, or as it was ----

	// The engine accepts or rejects everything for that, lets nobody write, and takes it back at the end. What is saved
	// meanwhile is the file from before.
	let kept = null;
	const { "getDocument": getDocument, "isModified": isModified, "markSaved": markSaved, "markUnsaved": markUnsaved } = Daftar;

	/** @param {"all"|"final"|"original"} how */
	Daftar["showChanges"] = function (api, how) {
		const document = documentOf(api), isShown = document.IsViewModeInReview();
		if (how === "all" ? !isShown : false)
			return;
		if (isShown)
			document.SetDisplayModeInReview(MODES.Edit);
		kept = null;
		if (how === "all")
			return;
		all(document); // the engine knows only those that it has seen
		kept = getDocument(api);
		document.SetDisplayModeInReview(how === "final" ? MODES.Final : MODES.Original);
	};
	Daftar["changesShown"] = function (api) {
		const mode = documentOf(api).GetDisplayModeInReview();
		return mode === MODES.Final ? "final" : mode === MODES.Original ? "original" : "all";
	};

	/** The history has one step more now, and says that nothing is to be saved. */
	function asBefore(action) {
		const history = AscCommon.History, document = history.Document, shown = document.ViewModeInReview.mode;
		--history.Index;
		document.ViewModeInReview.mode = MODES.Edit;
		try {
			return action();
		} finally {
			document.ViewModeInReview.mode = shown;
			++history.Index;
		}
	}
	Daftar["getDocument"] = (api) => (kept ? kept.slice() : getDocument(api));
	Daftar["isModified"] = () => (kept ? asBefore(isModified) : isModified());
	Daftar["markSaved"] = (api) => (kept ? asBefore(() => markSaved(api)) : markSaved(api));
	Daftar["markUnsaved"] = (api) => (kept ? asBefore(() => markUnsaved(api)) : markUnsaved(api));
})();
