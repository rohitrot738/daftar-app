// The fields of a letter that goes to many people. Their results come from the app, which has the list: here they are only
// put into the letter, found again, and shown for one person. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;
	const OURS = /^\s*(MERGEFIELD|MERGEREC|MERGESEQ|NEXT|NEXTIF|SKIPIF|IF)\b/i;

	const INDIA = AscCommon.g_aCultureInfos[16393]; // the day first in a date, as in the sheets of this app

	/** A number of a sheet as the sheet shows it. code: like "0.00", or the number of one that Excel knows without it */
	Daftar["formatNumber"] = function (value, code) {
		const format = typeof code === "number" ? (code === 14 ? AscCommon.getShortDateFormat(INDIA) : AscCommon.getFormatByStandardId(code, INDIA)) : code;
		return AscCommon.oNumFormatCache.get(format || "General").formatToChart(value, undefined, INDIA);
	};

	/** While the letter of one person is on the screen: {codes, state, runs, looks}, what the document has in truth. */
	let shown = null;

	// ---- putting fields into the text ----

	/** The runs of a field. code: texts, and other codes between them. Without a result it has none to show, as within a code. */
	function runsOf(document, code, shown) {
		const runs = [], fill = (action) => {
			const run = new AscWord.Run();
			action(run);
			runs.push(run);
		};
		const sign = (type) => {
			const char = new ParaFieldChar(type, document);
			fill((run) => run.AddToContent(-1, char));
			char.SetRun(runs[runs.length - 1]);
			return char;
		};
		const begin = sign(fldchartype_Begin), field = begin.GetComplexField(); // the engine asks its signs for it before the next layout
		field.SetBeginChar(begin);
		field.SetInstructionLine(code.filter((piece) => !Array.isArray(piece)).join(""));
		for (const piece of code) {
			if (Array.isArray(piece))
				runs.push(...runsOf(document, piece));
			else
				fill((run) => run.AddInstrText(piece));
		}
		if (shown) {
			field.SetSeparateChar(sign(fldchartype_Separate));
			fill((run) => run.AddText(shown));
		}
		field.SetEndChar(sign(fldchartype_End));
		return runs;
	}

	/**
	 * Writes at the caret, in the place of what is chosen.
	 * @param {(string|{code: Array, shown: string})[]} pieces  "\n" begins a new paragraph. shown: what stands there until there is a person
	 */
	Daftar["addMailFields"] = function (api, pieces) {
		const document = documentOf(api), all = pieces.map((piece) => (typeof piece === "string" ? piece : piece["shown"])).join("");
		AscFonts.FontPickerByCharacter.checkText(all, api, function () {
			if (document.IsSelectionLocked(AscCommon.changestype_Paragraph_Content))
				return;
			Daftar["inOneStep"](document, function () {
				if (document.IsSelectionUse())
					document.Remove(1, true, false, true);
				const look = document.GetDirectTextPr(), spacing = document.GetCurrentParagraph().Pr.Spacing.Copy();
				const add = (run) => {
					run.SetPr(look.Copy());
					document.GetCurrentParagraph(false, false, {ReplacePlaceHolder: true}).Add(run);
				};
				for (const piece of pieces) {
					if (typeof piece !== "string") {
						runsOf(document, piece["code"], piece["shown"]).forEach(add);
						continue;
					}
					piece.split("\n").forEach(function (text, i) {
						if (i) {
							document.GetCurrentParagraph().Set_Spacing({After: 0, AfterAutoSpacing: false}, false); // the lines of an address
							document.AddNewParagraph(false, true);
							document.GetCurrentParagraph().Set_Spacing(spacing, true);
						}
						if (!text)
							return;
						const run = new AscWord.Run();
						run.AddText(text);
						add(run);
					});
				}
				document.Recalculate();
			});
			document.UpdateInterface();
			document.UpdateSelection();
		});
	};

	/** New paragraphs with such pieces, for a place of their own. */
	Daftar["mailParagraphs"] = function (document, pieces) {
		const made = [new AscWord.Paragraph()];
		const add = function (run) {
			const paragraph = made[made.length - 1];
			paragraph.AddToContent(paragraph.Content.length - 1, run);
		};
		for (const piece of pieces) {
			if (typeof piece !== "string") {
				runsOf(document, piece["code"], piece["shown"]).forEach(add);
				continue;
			}
			piece.split("\n").forEach(function (text, i) {
				if (i)
					made.push(new AscWord.Paragraph());
				const run = new AscWord.Run();
				run.AddText(text);
				add(run);
			});
		}
		return made;
	};

	// ---- finding them ----

	/** The parts of a file that have a text of their own: the text itself with the boxes in it, each header and each note. */
	function storiesOf(document) {
		const all = document.GetAllParagraphs({All: true}), inText = new Set(document.GetAllParagraphs({OnlyMainDocument: true, All: true}));
		document.Footnotes.GetAllParagraphs({All: true}, all);
		document.Endnotes.GetAllParagraphs({All: true}, all);
		const stories = new Map([[document, []]]);
		for (const paragraph of new Set(all)) {
			const story = inText.has(paragraph) ? document : paragraph.GetTopDocumentContent();
			if (!stories.has(story))
				stories.set(story, []);
			stories.get(story).push(paragraph);
		}
		return [...stories.values()];
	}

	/**
	 * The fields of one story, in their order. A field inside of another belongs to that one.
	 * @returns {{code: Array, items: Set, place: object, isInCode: boolean}[]}  items: what it is made of. place: where its result comes
	 */
	function fieldsOf(paragraphs) {
		const found = [], open = [];
		const last = () => open[open.length - 1];
		function take(item) {
			for (const field of open)
				field.items.add(item);
			const field = last();
			if (item.Type === para_FieldChar && item.IsBegin()) {
				open.push({code: [], inner: [], items: new Set([item]), first: item, isInCode: open.some((outer) => outer.isCode), isCode: true, place: null});
			} else if (!field) {
				return;
			} else if (item.Type === para_FieldChar && item.IsSeparate()) {
				field.isCode = false;
			} else if (item.Type === para_FieldChar) {
				open.pop();
				field.end = item;
				const outer = last();
				(outer ? outer.inner : found).push(field);
				if (outer && outer.isCode)
					outer.code.push(field.code);
			} else if (field.isCode && item.Type === para_InstrText) {
				const {code} = field, letter = String.fromCodePoint(item.Value);
				if (typeof code[code.length - 1] === "string")
					code[code.length - 1] += letter;
				else
					code.push(letter);
			} else if (!field.isCode && !field.place) {
				field.place = item;
			}
		}
		for (const paragraph of paragraphs)
			paragraph.CheckRunContent((run) => { run.Content.forEach(take); });
		const choose = ({inner, ...field}) => (typeof field.code[0] === "string" && OURS.test(field.code[0])
			? [Object.assign(field, {place: field.isInCode ? null : field.place || field.end})] : inner.flatMap(choose));
		return found.flatMap(choose);
	}

	/** @returns {Array[][]} for each part of the file: the codes of its fields, texts with the codes of inner fields between them */
	Daftar["mailFields"] = (api) => (shown ? shown.codes : storiesOf(documentOf(api)).map((paragraphs) => fieldsOf(paragraphs).map(({code}) => code)));

	/** What Word shades with "highlight merge fields". The engine does that only with those in its own way of writing. */
	const isShaded = AscWord.ParagraphHighlightDrawState.prototype.isComplexFieldHighlight;
	AscWord.ParagraphHighlightDrawState.prototype.isComplexFieldHighlight = function () {
		const {complexFields: fields} = this;
		return isShaded.apply(this, arguments) || Boolean(this.DrawMMFields && fields.isComplexField() && !fields.isHiddenComplexFieldPart()
			&& fields.CF.some(({ComplexField: field}) => OURS.test(field.GetInstructionLine())));
	};
	Daftar["areMailFieldsShaded"] = (api) => documentOf(api).isHighlightMailMergeFields();
	Daftar["shadeMailFields"] = (api, on) => documentOf(api).Set_HighlightMailMergeFields(on);

	// ---- the letter to one person ----

	Daftar["isMailShown"] = () => shown !== null;

	/** Changes that are only on the screen: they are in no history and are taken back before anything is saved. */
	function onlyOnScreen(document, action) {
		AscCommon.History.TurnOff();
		AscCommon.g_oTableId.TurnOff();
		try {
			action();
		} finally {
			AscCommon.g_oTableId.TurnOn();
			AscCommon.History.TurnOn();
		}
		document.RecalculateFromStart(true);
	}

	function setContent(run, content) {
		run.Content = content;
		run.State.ContentPos = 0;
		run.RecalcInfo.Measure = true;
		run.OnContentChange();
	}

	function setLook(paragraph, look) {
		paragraph.Pr = look;
		paragraph.Recalc_CompiledPr();
	}

	/** Whether nothing is left to read in a paragraph, so that it is left out of the letter (web/js/converter/letter-template.js). */
	const isGone = (paragraph) => paragraph.Next && paragraph.Next.IsParagraph() && !paragraph.Get_SectionPr()
		&& !paragraph.Content.some((part) => part instanceof CParagraphBookmark);

	const NO_HEIGHT = 0.001; // in mm

	function putInto(story, results) {
		const taken = new Set(), texts = new Map(), blanks = new Set();
		fieldsOf(story).forEach(function (field, i) {
			if (results[i] === null)
				return;
			field.items.forEach((item) => taken.add(item));
			if (field.place)
				texts.set(field.place, results[i]);
		});
		for (const paragraph of story) {
			let isTouched = false, isEmpty = true;
			paragraph.CheckRunContent(function (run) {
				const {Content: before} = run;
				if (!before.some((item) => taken.has(item))) {
					isEmpty = isEmpty && before.every((item) => item.Type === para_Space || item.Type === para_End);
					return;
				}
				isTouched = true;
				const after = [];
				for (const item of before) {
					if (texts.get(item)) {
						const run = new AscWord.Run();
						run.AddText(texts.get(item));
						after.push(...run.Content);
						isEmpty = false;
					}
					if (taken.has(item))
						continue;
					after.push(item);
					isEmpty = isEmpty && (item.Type === para_Space || item.Type === para_End);
				}
				shown.runs.push([run, before, after]);
				after.forEach((item) => item.SetParent && item.SetParent(run));
				setContent(run, after);
			});
			if (isTouched && isEmpty && isGone(paragraph))
				blanks.add(paragraph);
		}
		for (const paragraph of blanks) {
			const look = paragraph.Pr.Copy();
			shown.looks.push([paragraph, paragraph.Pr, look]);
			Object.assign(look.Spacing, {Line: NO_HEIGHT, LineRule: linerule_Exact, Before: 0, After: 0, BeforeAutoSpacing: false, AfterAutoSpacing: false});
			look.NumPr = new AscWord.CNumPr("0", 0);
			setLook(paragraph, look);
		}
	}

	function takeBack() {
		for (const [run, content] of shown.runs)
			setContent(run, content);
		for (const [paragraph, look] of shown.looks)
			setLook(paragraph, look);
		shown.runs = [];
		shown.looks = [];
	}

	/** What is written, at any time, is the document as it is in truth. */
	const write = Daftar["getDocument"];
	Daftar["getDocument"] = function (api) {
		if (!shown)
			return write(api);
		const {runs, looks} = shown;
		for (const [run, content] of runs)
			run.Content = content;
		for (const [paragraph, look] of looks)
			paragraph.Pr = look;
		try {
			return write(api);
		} finally {
			for (const [run, , content] of runs)
				run.Content = content;
			for (const [paragraph, , look] of looks)
				paragraph.Pr = look;
		}
	};

	/**
	 * Shows the letter with these results in the places of the fields, or as it is.
	 * @param {(string|null)[][]|null} results  in the order of mailFields(). null for one that stays
	 * @returns {Promise<void>}
	 */
	Daftar["showMail"] = (api, results) => new Promise(function (resolve) {
		const document = documentOf(api);
		if (!results) {
			if (!shown)
				return resolve();
			onlyOnScreen(document, takeBack);
			document.LoadDocumentState(shown.state);
			shown = null;
			Daftar["obeyProtection"](api);
			document.UpdateSelection();
			document.UpdateInterface();
			return resolve();
		}
		AscFonts.FontPickerByCharacter.checkText(results.flat().join(""), api, function () {
			if (!shown) {
				shown = {codes: Daftar["mailFields"](api), state: document.SaveDocumentState(), runs: [], looks: []};
				Daftar["obeyProtection"](api);
				document.RemoveSelection();
				document.GetCurrentParagraph().MoveCursorToStartPos();
			}
			onlyOnScreen(document, function () {
				takeBack();
				storiesOf(document).forEach((story, i) => putInto(story, results[i]));
			});
			document.UpdateSelection();
			document.UpdateInterface();
			resolve();
		});
		return undefined;
	});
})();
