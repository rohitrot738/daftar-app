// How much text there is, and the language that its spelling belongs to. For the menu "review", compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;

	// ---- how much text ----

	/** Its letters, with a blank for whatever parts two words. What is recorded as deleted does not count. */
	function textOf(paragraph, isChosen) {
		let text = "";
		paragraph.CheckRunContent(function (run) {
			if (run.GetReviewType() === reviewtype_Remove || (isChosen && !run.IsSelectionUse()))
				return;
			const { StartPos: one, EndPos: other } = run.Selection;
			for (const item of isChosen ? run.Content.slice(Math.min(one, other), Math.max(one, other)) : run.Content) {
				if (item.Type === para_Text)
					text += String.fromCodePoint(item.Value);
				else if (item.Type === para_Space || item.Type === para_Tab || item.Type === para_NewLine)
					text += " ";
			}
		});
		return text;
	}

	function count(texts) {
		const found = {"paragraphs": 0, "words": 0, "signs": 0, "signsAll": 0};
		for (const text of texts) {
			const words = text.split(/\s+/).filter(Boolean);
			found["paragraphs"] += words.length ? 1 : 0;
			found["words"] += words.length;
			found["signs"] += words.reduce((sum, word) => sum + [...word].length, 0);
			found["signsAll"] += [...text].length;
		}
		return found;
	}

	/** The paragraphs of the text, and those of the boxes beside it and of the notes. No headers. */
	function paragraphsOf(document, isAll) {
		const inText = document.GetAllParagraphs({OnlyMainDocument: true, All: true});
		if (!isAll)
			return inText.filter((paragraph) => paragraph.GetTopDocumentContent() === document && !paragraph.GetParentShape());
		const all = inText.slice();
		document.Footnotes.GetAllParagraphs({All: true}, all);
		document.Endnotes.GetAllParagraphs({All: true}, all);
		return all;
	}

	/** @param {boolean} isAll  with the boxes beside the text and the notes  @returns {{paragraphs: number, words: number, signs: number, signsAll: number}} signs: letters without blanks */
	Daftar["count"] = (api, isAll) => count(paragraphsOf(documentOf(api), isAll).map((paragraph) => textOf(paragraph, false)));

	/** The same for what is chosen, or null. */
	Daftar["countChosen"] = function (api) {
		const document = documentOf(api);
		if (!document.IsSelectionUse() || document.IsSelectionEmpty())
			return null;
		// The engine does not mark the text of chosen cells.
		return count(document.GetSelectedParagraphs().map((paragraph) => textOf(paragraph, paragraph.IsSelectionUse())));
	};

	/** On the pages as they are printed. That can take a while. linesAll: with the boxes beside the text and the notes */
	Daftar["countPages"] = (api) => Daftar["inPageView"](api, function () {
		const document = documentOf(api);
		const lines = (isAll) => paragraphsOf(document, isAll).reduce((sum, paragraph) => sum + (paragraph.IsEmpty() ? 0 : paragraph.Lines.length), 0);
		return {"pages": document.Pages.length, "lines": lines(false), "linesAll": lines(true)};
	});

	// ---- the language ----

	// A text has one for the letters of Hindi and of other scripts with such rules, and one for those like abc.
	const COMPLEX = /[\u0590-\u08ff\u0900-\u109f\u1780-\u17ff]/;

	// The engine gives only the second one to a text, whatever it is asked for.
	const apply = ParaRun.prototype.Apply_Pr;
	ParaRun.prototype.Apply_Pr = function (look) {
		apply.call(this, look);
		if (look.Lang && look.Lang.Bidi)
			this.Set_Lang_Bidi(look.Lang.Bidi);
	};

	function sample(document) {
		const chosen = document.IsSelectionUse() && document.GetSelectedText(true);
		const paragraph = document.GetCurrentParagraph();
		return (chosen || (paragraph ? textOf(paragraph, false) : "")).trim();
	}

	/** The language at the caret: {number, code}, the number as Windows counts them. Both undefined when there are several. */
	Daftar["language"] = function (api) {
		const { Lang: lang } = documentOf(api).GetCalculatedTextPr() || {};
		const number = lang && (COMPLEX.test(sample(documentOf(api))) ? lang.Bidi : lang.Val);
		return {"number": number, "code": Asc.g_oLcidIdToNameMap[number]};
	};

	/** @param {boolean} isComplex  is it one with letters of the first kind? */
	Daftar["setLanguage"] = function (api, language, isComplex) {
		const document = documentOf(api), text = sample(document), hasComplex = COMPLEX.test(text), hasOther = /[^\s\d]/.test(text.replace(new RegExp(COMPLEX, "g"), ""));
		const lang = {};
		if (isComplex || !hasOther)
			lang.Bidi = language;
		if (!isComplex || !hasComplex)
			lang.Val = language;
		if (document.IsSelectionLocked(AscCommon.changestype_Paragraph_TextProperties))
			return;
		document.StartAction(AscDFH.historydescription_Document_SetTextLang);
		document.AddToParagraph(new AscCommonWord.ParaTextPr({Lang: lang}));
		document.Recalculate();
		document.UpdateInterface();
		document.FinalizeAction();
	};
})();
