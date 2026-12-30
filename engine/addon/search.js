// Finding and replacing. Compiled together with each editor.
(function (window) {
	// These letters are written as one sign or as two, the second being the dot, and nobody sees which. Both are found.
	const DOT = 0x93C;
	const LETTERS = {0x929: 0x928, 0x931: 0x930, 0x934: 0x933, 0x958: 0x915, 0x959: 0x916, 0x95A: 0x917, 0x95B: 0x91C, 0x95C: 0x921, 0x95D: 0x922, 0x95E: 0x92B, 0x95F: 0x92F};
	const ONE_SIGN = /[\u0929\u0931\u0934\u0958-\u095F]/g;

	function inTwoSigns(text) {
		return text.replace(ONE_SIGN, function (sign) { return String.fromCharCode(LETTERS[sign.charCodeAt(0)], DOT); });
	}

	// ---- documents and slides ----

	if (AscCommonWord.CParagraphSearch) {
		const search = AscCommonWord.CParagraphSearch.prototype;
		const check = search.Check, checkEnd = search.CheckSearchEnd;
		// What is looked for has two signs. One in the text can stand for both.
		search.Check = function (index, item) {
			const letter = item.IsText() ? LETTERS[item.GetCodePoint()] : undefined;
			this.isBoth = false;
			if (undefined === letter)
				return check.call(this, index, item);
			const pattern = this.SearchEngine.Pattern;
			const is = function (place, sign) { return pattern.Get(place).IsChar() && sign === pattern.Get(place).GetValue(); };
			this.isBoth = index + 1 < pattern.GetLength() && is(index, letter) && is(index + 1, DOT);
			return this.isBoth;
		};
		// The engine calls it when a sign has fitted and it has gone one further.
		search.CheckSearchEnd = function () {
			if (this.isBoth)
				this.SearchIndex++;
			this.isBoth = false;
			return checkEnd.call(this);
		};
	}

	// The Hindi full stop ends a word like any other. The engine takes it for a letter.
	const isLetter = AscWord.CRunText.prototype.IsLetter;
	AscWord.CRunText.prototype.IsLetter = function () {
		return 0x964 !== this.Value && 0x965 !== this.Value && isLetter.call(this);
	};

	/** The caret goes to the start of what is selected, so that the search finds that again. */
	function goToStart(document) {
		const content = document.GetCurrentController ? document.GetCurrentController() && document.GetCurrentController().getTargetDocContent() : document;
		if (content && (content === document ? document.IsTextSelectionUse() : content.IsSelectionUse()))
			document.MoveCursorLeft(false, false);
	}

	// ^ starts a code in what the engine looks for, like ^t for a tab. Here it means itself.
	function inCodes(text) {
		return text.replace(/\^/g, "^^");
	}

	function propsOf(text, options) {
		const props = new AscCommon.CSearchSettings();
		props.SetText(inCodes(inTwoSigns(text)));
		props.SetMatchCase(options["matchCase"]);
		props.SetWholeWords(options["whole"]);
		return props;
	}

	/** @param {function()} showPage  headers are not in the phone view. It is called before a place in one is chosen, and leaves that view */
	function findText(api, text, options, isNext, showPage) {
		const document = api.WordControl.m_oLogicDocument, props = propsOf(text, options);
		const isPhoneView = window["Daftar"]["isPhoneView"];
		let found = document.Search(props), id = document.GetSearchElementId(isNext);
		if (null !== id && isPhoneView && isPhoneView() && found.Elements[id].Parent.IsHdrFtr(false)) {
			showPage();
			found = document.Search(props); // the new layout has forgotten it
			id = document.GetSearchElementId(isNext);
		}
		if (null !== id) {
			document.SelectSearchElement(id);
			// Else it stays where it is as long as a bit of it can be seen, or when the caret has been there before.
			document.ForceScrollToSelectionEnd = true;
			api.WordControl.m_oDrawingDocument.isScrollToTargetAttack = true;
		}
		return found.Count;
	}

	// ---- sheets ----

	/** @param {string} text  what is in a cell */
	function fits(text, options) {
		const cell = inTwoSigns(options.isMatchCase ? text : text.toLowerCase()), wanted = inTwoSigns(options.findWhat);
		return options.isWholeCell ? cell === wanted : cell.includes(wanted);
	}

	if (AscCommonExcel.WorksheetView) {
		const textOf = function (cell, options) {
			return options.lookIn === Asc.c_oAscFindLookIn.Formulas ? cell.getValueForEdit() : cell.getValue();
		};
		const isEqual = AscCommonExcel.Cell.prototype.isEqual, getFindRegExp = AscCommonExcel.getFindRegExp;
		AscCommonExcel.Cell.prototype.isEqual = function (options) {
			return "string" === typeof options.findWhat ? fits(textOf(this, options), options) : isEqual.call(this, options);
		};
		AscCommonExcel.WorksheetView.prototype._isCellEqual = function (c, r, options) {
			const merged = this.model.getMergedByCell(r, c);
			const col = merged ? merged.c1 : c, row = merged ? merged.r1 : r;
			return fits(textOf(this._getVisibleCell(col, row), options), options) ? new Asc.Range(col, row, col, row) : null;
		};
		// The engine finds * and ? as they are, but replaces as if they stood for any signs.
		AscCommonExcel.getFindRegExp = function (text, options, checkEmpty) {
			if ("" === text || options.isWholeWord)
				return getFindRegExp(text, options, checkEmpty);
			let pattern = inTwoSigns(text).replace(/[\\^$.*+?()[\]{}|]/g, "\\$&");
			for (const sign in LETTERS)
				pattern = pattern.replaceAll(String.fromCharCode(LETTERS[sign], DOT), "(?:$&|" + String.fromCharCode(sign) + ")");
			return new RegExp(pattern, options.isMatchCase ? "g" : "gi");
		};
	}

	function cellPropsOf(text, options) {
		const props = new Asc.asc_CFindOptions();
		props.asc_setFindWhat(text);
		props.asc_setScanByRows(true);
		props.asc_setIsMatchCase(options["matchCase"]);
		props.asc_setIsWholeCell(options["whole"]);
		props.asc_setScanOnOnlySheet(Asc.c_oAscSearchBy.Workbook);
		// A sum can be found by its result, but only its formula can be changed.
		props.asc_setLookIn(options["replace"] ? Asc.c_oAscFindLookIn.Formulas : Asc.c_oAscFindLookIn.Value);
		return props;
	}

	let lastChange = null; // when the cells were looked through
	function findCell(api, text, options, where) {
		const props = cellPropsOf(text, options), change = AscCommon.History.Points[AscCommon.History.Index];
		props.asc_setScanForward(0 <= where);
		props.asc_setNeedRecalc(change !== lastChange);
		lastChange = change;
		const found = api.wb.Search(props);
		if (0 === where) {
			found.CurId = -1;
			found.changedSelection = null;
		} else if (-1 === found.CurId)
			found.changedSelection = true; // else the place that is chosen now would be the next one
		const id = api.wb.GetSearchElementId(0 <= where);
		if (null != id)
			api.wb.SelectSearchElement(id);
		return found.Count;
	}

	// ---- for the page ----

	function isSheet(api) {
		return AscCommon.c_oEditorId.Spreadsheet === api.editorId;
	}

	/**
	 * Chooses a place with this text: the next one (1), the one before (-1), or the one that is chosen now if it still fits, else the next (0).
	 * → how many there are
	 */
	window["Daftar"]["find"] = function (api, text, options, where, showPage) {
		if (isSheet(api))
			return findCell(api, text, options, where);
		if (0 === where)
			goToStart(api.WordControl.m_oLogicDocument);
		return findText(api, text, options, 0 <= where, showPage);
	};

	/** Puts another text into the chosen place, or into all. */
	window["Daftar"]["replace"] = function (api, text, options, by, isAll) {
		if (!isSheet(api))
			return api.asc_replaceText(propsOf(text, options), inCodes(by), isAll);
		const props = cellPropsOf(text, options);
		props.asc_setReplaceWith(by);
		props.asc_setIsReplaceAll(isAll);
		api.asc_replaceText(props);
	};

	/** → [which of the places is chosen, 0 for none, how many there are], or null when nothing is looked for */
	window["Daftar"]["place"] = function (api) {
		const found = isSheet(api) ? api.wb.SearchEngine : api.WordControl.m_oLogicDocument.SearchEngine;
		if (!(isSheet(api) ? found.props : found.Text))
			return null;
		return [-1 === found.CurId ? 0 : found.GetElementIndexById(found.CurId) + 1, found.Count];
	};
})(window);
