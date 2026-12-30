// What the menu "references" needs and the engine keeps to itself: the table of contents, notes, captions, and references
// to other places. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;
	const inOneStep = (document, action) => Daftar["inOneStep"](document, action);
	/** Runs an action as soon as there are letters for a text that it writes. */
	const withLetters = (api, text, action) => AscFonts.FontPickerByCharacter.checkText(text, api, action);

	/** In which part of the file the caret stands. */
	Daftar["storyHere"] = function (api) {
		switch (documentOf(api).GetDocPosType()) {
			case docpostype_HdrFtr: return "header";
			case docpostype_Footnotes: return "footnote";
			case docpostype_Endnotes: return "endnote";
			case docpostype_DrawingObjects: return "drawing";
			default: return "text";
		}
	};

	function goTo(document, paragraph) {
		document.RemoveSelection();
		paragraph.MoveCursorToStartPos();
		paragraph.Document_SetThisElementCurrent(true);
	}

	/** Where something new gets a line of its own: before the paragraph at the caret. Nothing is written over. */
	function goToOwnLine(document) {
		const drawing = document.GetDocPosType() === docpostype_DrawingObjects && document.DrawingObjects.getMajorParaDrawing();
		if (drawing)
			drawing.GoTo_Text(true, false);
		goTo(document, document.GetCurrentParagraph());
	}

	// ---- tables of contents, and tables of figures: all captions with the same label ----

	const LEADERS = {"none": Asc.c_oAscTabLeader.None, "dots": Asc.c_oAscTabLeader.Dot, "dashes": Asc.c_oAscTabLeader.Hyphen, "line": Asc.c_oAscTabLeader.Underscore};
	const labelIn = (instruction) => instruction.GetCaption() || instruction.GetCaptionOnlyText();
	const withoutBlanks = (label) => label.replace(/ /g, "_"); // in a field

	/** All fields of a kind that the file has. */
	const fieldsOf = (document, type) => document.GetAllFields(false).filter((field) => field instanceof AscWord.CComplexField
		&& field.IsValid() && field.GetInstruction().GetType() === type);

	/** The field of the table, or null. Without a label it is the table of contents. */
	function tableOf(document, label) {
		if (label)
			return fieldsOf(document, AscWord.fieldtype_TOC).find((field) => labelIn(field.GetInstruction()) === withoutBlanks(label)) || null;
		const table = document.GetTableOfContents();
		return table instanceof AscWord.CBlockLevelSdt ? table.GetInnerTableOfContents() : table;
	}

	function settingsOf(document, field) {
		const settings = new Asc.CTableOfContentsPr();
		if (field) {
			settings.InitFromTOCInstruction(field);
			settings.put_IncludeLabelAndNumber(field.GetInstruction().GetCaptionOnlyText() === undefined);
			settings.CheckStylesType(document.GetStyles());
		}
		return settings;
	}

	function lookOf(settings) {
		const leader = settings.get_TabLeader();
		return {
			"from": settings.get_OutlineStart(), "to": settings.get_OutlineEnd(),
			"styles": settings.get_Styles().map(({Name: name, Lvl: level}) => ({"name": name, "level": Number(level)})),
			"hasNumbers": settings.get_ShowPageNumbers(), "isRight": settings.get_RightAlignTab(),
			"leader": Object.keys(LEADERS).find((name) => LEADERS[name] === leader) || "dots",
			"isLinked": Boolean(settings.get_Hyperlink()), "look": settings.get_StylesType(), "hasLabel": settings.get_IncludeLabelAndNumber(),
		};
	}

	function change(settings, look) {
		look = Object.assign(lookOf(settings), look);
		settings.put_OutlineRange(Math.min(look["from"], look["to"]), look["to"]);
		settings.clear_Styles();
		look["styles"].forEach((style) => settings.add_Style(style["name"], style["level"]));
		settings.put_ShowPageNumbers(look["hasNumbers"]);
		settings.put_RightAlignTab(look["isRight"]);
		settings.put_TabLeader(LEADERS[look["leader"]]);
		settings.put_Hyperlink(look["isLinked"]);
		settings.put_StylesType(look["look"]);
		settings.put_IncludeLabelAndNumber(look["hasLabel"]);
	}

	/**
	 * How the table looks, or null if there is none: {from, to, styles, hasNumbers, isRight, leader, isLinked, look, hasLabel}.
	 * from, to: the levels of the headings. styles: [{name, level}], other styles in it. look: the engine's number of a set
	 * of styles, 0 for one of the file's own. hasLabel: "Figure 1" is a part of each line
	 * @param {string} [label]  of the captions. Without it: the table of contents
	 */
	Daftar["contents"] = function (api, label) {
		const document = documentOf(api), field = tableOf(document, label);
		return field && lookOf(settingsOf(document, field));
	};

	const isEmpty = (document, settings, label) => label
		? !document.GetAllCaptionParagraphs(withoutBlanks(label)).length
		: !document.GetOutlineParagraphs(null, {OutlineStart: settings.get_OutlineStart(), OutlineEnd: settings.get_OutlineEnd(), Styles: settings.get_Styles()}).length;

	/**
	 * Adds the table above the line of the caret.
	 * @param {string} title  a line above it, '' for none
	 * @returns {boolean} false: it would have nothing in it
	 */
	Daftar["addContents"] = function (api, title, look, label) {
		const document = documentOf(api), settings = settingsOf(document, null);
		if (label)
			settings.put_Caption(label);
		change(settings, look);
		if (isEmpty(document, settings, label))
			return false;
		withLetters(api, title, () => Daftar["inPageView"](api, () => inOneStep(document, function () {
			goToOwnLine(document);
			if (label) {
				document.AddNewParagraph();
				document.MoveCursorLeft();
				document.AddTableOfFigures(settings);
				fillAgain(tableOf(document, label), settings);
				document.Recalculate();
				return;
			}
			document.AddTableOfContents(null, settings);
			const table = document.GetTableOfContents();
			fillAgain(table.GetInnerTableOfContents(), settings);
			if (title)
				table.Content.AddToContent(0, lineOf(title, document.GetStyles().GetDefaultTOCHeading()));
			document.Recalculate();
		})));
		return true;
	};

	/** What stands between a name and its number is not a part of the instruction. A new table always begins with dots. */
	function fillAgain(field, settings) {
		if (settings.get_TabLeader() === LEADERS["dots"])
			return;
		const document = field.LogicDocument, place = document.SaveDocumentState();
		field.SelectField();
		field.SetPr(settings);
		field.Update();
		document.LoadDocumentState(place);
	}

	function lineOf(text, style) {
		const paragraph = new AscWord.Paragraph(), run = new AscWord.Run(paragraph);
		run.AddText(text);
		paragraph.AddToContent(0, run);
		paragraph.SetParagraphStyleById(style);
		return paragraph;
	}

	/** @param {object} look  what is to be another way, with the names of contents() */
	Daftar["changeContents"] = function (api, look, label) {
		const document = documentOf(api), settings = settingsOf(document, tableOf(document, label));
		change(settings, look);
		Daftar["inPageView"](api, () => inOneStep(document, function () {
			const place = document.SaveDocumentState();
			api.asc_SetTableOfContentsPr(settings);
			document.LoadDocumentState(place);
			document.UpdateSelection();
		}));
	};
	/** @param {boolean} hasOnlyNumbers  the lines stay as they are */
	Daftar["updateContents"] = (api, hasOnlyNumbers, label) => Daftar["inPageView"](api, () => api.asc_UpdateTableOfContents(hasOnlyNumbers, tableOf(documentOf(api), label)));
	Daftar["removeContents"] = (api, label) => api.asc_RemoveTableOfContents(label ? tableOf(documentOf(api), label) : undefined);
	Daftar["goToContents"] = function (api, label) {
		const document = documentOf(api), table = !label && document.GetTableOfContents();
		goTo(document, table instanceof AscWord.CBlockLevelSdt ? table.GetAllParagraphs({All: true})[0] : tableOf(document, label).GetBeginChar().GetRun().GetParagraph());
	};
	/** The names of the styles that could be in the table of contents beside the headings: those that have some text. */
	Daftar["contentsStyles"] = function (api) {
		const document = documentOf(api), styles = document.GetStyles();
		const others = [styles.GetDefaultParagraph(), styles.GetDefaultTOCHeading(), styles.GetDefaultTOF(), styles.Default.ParaList];
		for (let level = 0; level < 9; ++level)
			others.push(styles.GetDefaultHeading(level), styles.GetDefaultTOC(level));
		return document.GetAllUsedParagraphStyles().filter((style) => !others.includes(style.GetId())).map((style) => style.GetName());
	};

	// ---- notes ----

	const isReference = (item) => item && (item.Type === para_FootnoteReference || item.Type === para_EndnoteReference);

	/** The number in the text of the note in which the caret is, or that is beside the caret. */
	function referenceHere(document) {
		const story = document.GetDocPosType();
		if (story === docpostype_Footnotes || story === docpostype_Endnotes)
			return (story === docpostype_Footnotes ? document.Footnotes.GetCurFootnote() : document.Endnotes.GetCurEndnote()).GetRef();
		const paragraph = story === docpostype_Content && !document.IsSelectionUse() && document.GetCurrentParagraph();
		return paragraph && [paragraph.GetPrevRunElement(), paragraph.GetNextRunElement()].find(isReference) || null;
	}

	/** Is there a note at the caret? */
	Daftar["hasNote"] = (api) => Boolean(referenceHere(documentOf(api)));
	/** How many there are: [footnotes, endnotes]. */
	Daftar["countNotes"] = function (api) {
		const document = documentOf(api);
		return [document.GetFootnotesList(null, null).length, document.GetEndnotesList(null, null).length];
	};

	/** Puts the caret into the text, behind the number of the note or before it. */
	function goToReference(document, reference, isBefore) {
		const run = reference.GetRun();
		if (document.GetDocPosType() !== docpostype_Content)
			document.SetDocPosType(docpostype_Content);
		document.RemoveSelection();
		run.Make_ThisElementCurrent(false);
		run.SetCursorPosition(run.GetElementPosition(reference) + (isBefore ? 0 : 1));
		document.RecalculateCurPos();
		document.UpdateSelection();
		document.UpdateInterface();
	}
	/**
	 * Goes to the next or the previous note: in the text to its number, in a note to the text of the other one.
	 * @param {"footnote"|"endnote"} kind
	 */
	Daftar["goToNote"] = function (api, kind, isNext) {
		const document = documentOf(api);
		if (kind === "footnote")
			api.asc_GotoFootnote(isNext);
		else
			api.asc_GotoEndnote(isNext);
		if (document.GetDocPosType() === docpostype_Content)
			return;
		const paragraph = document.GetCurrentParagraph(), isBefore = (item) => item && (item.Type === para_FootnoteRef || item.Type === para_EndnoteRef || item.Type === para_Space);
		while (isBefore(paragraph.GetNextRunElement()))
			document.MoveCursorRight(false, false);
	};
	Daftar["leaveNote"] = (api) => goToReference(documentOf(api), referenceHere(documentOf(api)));
	Daftar["removeNote"] = function (api) {
		const document = documentOf(api);
		goToReference(document, referenceHere(document), true);
		document.MoveCursorRight(true, false);
		document.StartAction(AscDFH.historydescription_Document_RemoveAllFootnotes);
		document.Remove(1, true, false, false);
		document.Recalculate();
		document.FinalizeAction();
	};

	// ---- captions ----

	/** What a caption belongs to: the chosen drawing, the table or the paragraph at the caret. */
	Daftar["captionPlace"] = function (api) {
		const document = documentOf(api);
		return document.GetDocPosType() === docpostype_DrawingObjects ? "picture" : document.GetCurrentTable() ? "table" : "text";
	};

	/** The fields that count the captions with a label. */
	const countersOf = (document, label) => fieldsOf(document, AscWord.fieldtype_SEQ).filter((field) => !label || field.GetInstruction().Id === withoutBlanks(label));
	/** The labels of all captions in the file, with the kind of their numbers: [{label, format}]. */
	Daftar["captionLabels"] = (api) => [...new Map(countersOf(documentOf(api)).map((field) => [field.GetInstruction().Id, field.GetInstruction().NumFormat]))]
		.map(([label, format]) => ({"label": label.replace(/_/g, " "), "format": format}));

	/** The number that a caption with this label would get here. */
	Daftar["captionNumber"] = function (api, label) {
		const document = documentOf(api), drawing = document.GetDocPosType() === docpostype_DrawingObjects && document.DrawingObjects.getMajorParaDrawing();
		const here = drawing ? drawing.GetParagraph().GetDocumentPositionFromObject() : document.GetContentPosition(false);
		const isBefore = (field) => AscWord.CompareDocumentPositions(field.GetBeginChar().GetRun().GetDocumentPositionFromObject(), here) < 0;
		return 1 + countersOf(document, label).filter(isBefore).length;
	};

	/**
	 * Adds a caption to what is at the caret, and counts all captions anew.
	 * @param {object} caption {label, isBare: without the label, isAbove, format: the engine's number, level: of the heading
	 *     that gives the number of the chapter, or 0, separator: between both numbers, text: behind the number}
	 */
	Daftar["addCaption"] = function (api, caption) {
		const document = documentOf(api), {"label": label, "level": level, "text": text} = caption, settings = new Asc.CAscCaptionProperties();
		settings.put_Label(label);
		settings.put_ExcludeLabel(caption["isBare"]);
		settings.put_Before(caption["isAbove"]);
		settings.put_Format(caption["format"]);
		settings.put_IncludeChapterNumber(level > 0);
		settings.put_HeadingLvl(level || null);
		settings.put_Separator(caption["separator"]);
		withLetters(api, label + text, () => Daftar["inPageView"](api, () => inOneStep(document, function () {
			document.AddCaption(settings);
			const paragraph = document.GetCurrentParagraph(), run = new AscWord.Run(paragraph);
			if (text) {
				run.AddText((/^[:.,;)]/.test(text) ? "" : " ") + text);
				paragraph.AddToContent(paragraph.Content.length - 1, run);
				paragraph.MoveCursorToEndPos();
			}
			updateFields(document, countersOf(document, label));
		})));
	};

	function updateFields(document, fields) {
		const place = document.SaveDocumentState();
		fields.forEach((field) => field.Update(false, false));
		document.LoadDocumentState(place);
		document.Recalculate();
	}

	// ---- references to other places ----

	const KINDS = {
		"number": (document) => document.GetAllNumberedParagraphs(),
		"heading": (document) => document.GetOutlineParagraphs(null, {SkipEmptyParagraphs: true, OutlineStart: 1, OutlineEnd: 9}).map(({Paragraph: paragraph}) => paragraph),
		"footnote": (document) => document.GetFootNotesFirstParagraphs(),
		"endnote": (document) => document.GetEndNotesFirstParagraphs(),
	};
	const bookmarksOf = (api) => {
		const manager = api.asc_GetBookmarksManager(), names = [];
		for (let i = 0; i < manager.GetCount(); ++i) {
			const name = manager.GetName(i);
			if (!manager.IsInternalUseBookmark(name))
				names.push(name);
		}
		return names;
	};
	const placesOf = (api, kind) => kind === "bookmark" ? bookmarksOf(api) : KINDS[kind] ? KINDS[kind](documentOf(api)) : documentOf(api).GetAllCaptionParagraphs(withoutBlanks(kind));

	/**
	 * The places to which a reference can lead: [{name, hasText}]. hasText: a caption has some text behind its number
	 * @param {string} kind  "number", "heading", "bookmark", "footnote", "endnote" or the label of a caption
	 */
	Daftar["referencePlaces"] = (api, kind) => placesOf(api, kind).map((place, i) => (typeof place === "string" ? {"name": place, "hasText": true} : {
		"name": (kind === "footnote" || kind === "endnote" ? place.GetParent().GetNumber() + " " : "") + place.asc_getText().trim(),
		"hasText": !KINDS[kind] && place.CanAddRefAfterSEQ(withoutBlanks(kind)),
	}));

	/**
	 * Adds a reference at the caret.
	 * @param {number} place  the place of it in referencePlaces()
	 * @param {number} what  of Asc.c_oAscDocumentRefenceToType
	 * @param {boolean} hasDirection  it says "above" or "below", too
	 */
	Daftar["addReference"] = function (api, kind, place, what, isLinked, hasDirection) {
		const document = documentOf(api), target = placesOf(api, kind)[place];
		withLetters(api, AscCommon.translateManager.getValue("above") + AscCommon.translateManager.getValue("below") + AscCommon.translateManager.getValue("on page "), () => Daftar["inPageView"](api, () => inOneStep(document, function () {
			if (kind === "bookmark")
				document.AddRefToBookmark(target, what, isLinked, hasDirection);
			else if (kind === "footnote" || kind === "endnote")
				document.AddNoteRefToParagraph(target, what, isLinked, hasDirection);
			else if (KINDS[kind])
				document.AddRefToParagraph(target, what, isLinked, hasDirection);
			else
				document.AddRefToCaption(withoutBlanks(kind), target, what, isLinked, hasDirection);
		})));
	};

	/** Brings the numbers, the tables of contents and the references of the whole file up to date. */
	Daftar["updateFields"] = (api) => Daftar["inPageView"](api, () => api.asc_UpdateFields(false));
})();
