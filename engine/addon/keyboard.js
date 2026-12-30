// What a keyboard of a phone does to the hidden text field is done to the document. The engine's own way is made for
// keyboards that add letters. Those of phones also take words back to correct them, remove letters and move the
// caret without a key, and some send Enter as text. Compiled together with each editor.
(function (window) {
	const BACKSPACE = 8, ENTER = 13, LEFT = 37, RIGHT = 39, DELETE = 46;
	const KEYS = [BACKSPACE, ENTER, 33, 34, 35, 36, LEFT, 38, RIGHT, 40, DELETE]; // also page up and down, end, home, up, down
	const LINE = 10;

	// A keyboard can only do what the field allows. So there are always some empty lines on both sides of the text in
	// it. Each that goes is a backspace, and each that the caret passes is an arrow key.
	const SIDE = "\n".repeat(8);
	const AROUND = 100; // so many signs of the document are in the field on each side of the caret
	const REST = 300; // ms

	const input = AscCommon.CTextInput.prototype;
	const init = input.init, clear = input.clear, move = input.move, onKeyDown = input.onKeyDown, compositeStart = input.compositeStart;
	const preventVirtualKeyboard = input.preventVirtualKeyboard;

	function toText(codes) {
		return String.fromCodePoint.apply(null, codes);
	}

	// ---- the field ----

	/** Text is what the document knows of the field, and place is where the caret of the document is in that. */
	function fill(field, before, after) {
		field.Text = SIDE + before + after + SIDE;
		field.place = SIDE.length + before.length;
		field.setAreaValue(field.Text);
		field.HtmlArea.setSelectionRange(field.place, field.place);
	}

	input.clear = function (isFromFocus) {
		this.isWordOpen = false; // does the keyboard still underline a word?
		clear.call(this, isFromFocus);
		fill(this, "", "");
		show(this);
	};

	// The keyboard gets to know the text around the caret, for its suggestions and corrections. But only when nothing has
	// happened for a moment: it counts from where the caret was, and may be in the middle of something.
	function show(field) {
		clearTimeout(field.rest);
		field.rest = setTimeout(function () {
			const area = field.HtmlArea;
			if (!field.isWordOpen && area.selectionStart === area.selectionEnd && !field.Api.isLongAction())
				showNow(field);
		}, REST);
	}

	function showNow(field) {
		const text = textAround(field.Api, AROUND), place = field.place, near = AROUND / 2;
		const isInStep = field.Text.slice(0, place).endsWith(("\n" + text.before).slice(-near)) &&
			field.Text.slice(place).startsWith((text.after + "\n").slice(0, near));
		if (!isInStep || field.Text.length > 10 * AROUND)
			fill(field, text.before, text.after);
	}

	input.init = function () {
		init.apply(this, arguments);
		// The engine wants neither, for the keyboard would not see where a sentence begins.
		this.HtmlArea.setAttribute("autocapitalize", "sentences");
		if (AscCommon.c_oEditorId.Spreadsheet !== this.Api.getEditorId()) // names, codes and formulas are no words
			this.HtmlArea.setAttribute("autocorrect", "on");
		this.clear(true);
		this.HtmlArea.addEventListener("beforeinput", keepApart.bind(null, this));
		window.document.addEventListener("selectionchange", onSelection.bind(null, this));
		this.HtmlArea.addEventListener("focus", putCaretBack.bind(null, this));
	};

	// A keyboard may begin a word with a vowel sign that belongs to the letter in front of it. Browsers, which count by
	// whole letters, then lose their place in the field and write parts of the word twice. A line feed instead of that
	// letter keeps them apart. The document does not hear of it, and the letter is back when the keyboard rests.
	const VOWEL_SIGN = new RegExp("^\\p{M}", "u");

	function keepApart(field, event) {
		const area = field.HtmlArea, caret = area.selectionStart, before = area.value.slice(0, caret);
		if ("insertCompositionText" !== event["inputType"] || caret !== area.selectionEnd || !VOWEL_SIGN.test(event["data"]) ||
			before.endsWith("\n") || area.value !== field.Text)
			return;
		field.Text = before.slice(0, -1) + "\n" + field.Text.slice(caret);
		field.setAreaValue(field.Text);
		area.setSelectionRange(caret, caret);
	}

	// The engine calls this after every touch. The caret may be elsewhere now.
	input.apiCompositeEnd = function () {
		this.clear(true);
	};

	// After a finger that did more than put the caret somewhere the engine makes the field read-only for a moment, so
	// that no keyboard comes. A keyboard that is there already goes away then, if the phone is slow enough to notice.
	input.preventVirtualKeyboard = function (event) {
		event.preventDefault(); // the browser shows none either
		const now = window["Daftar"]["selection"](this.Api);
		if (!now || ("text" !== now["kind"] && "caret" !== now["kind"]))
			preventVirtualKeyboard.call(this, event);
	};

	// The caret of the document is at another place on the screen.
	input.move = function () {
		move.apply(this, arguments);
		show(this);
	};

	input.onKeyDown = function (event) {
		const key = event.keyCode, area = this.HtmlArea, place = area.selectionStart;
		const isInField = this.isWordOpen || place !== area.selectionEnd || (BACKSPACE === key && LINE !== area.value.charCodeAt(place - 1));
		if (isInField && (BACKSPACE === key || DELETE === key))
			return; // the browser does it to the field, and the document follows
		const result = onKeyDown.call(this, event);
		if (-1 !== KEYS.indexOf(key))
			event.preventDefault(); // the document has it already, and the browser would also do it to the field
		return result;
	};

	// ---- the document ----

	function openCell(api) {
		return api.wb && api.wb.isCellEditMode && !api.wb.getWorksheet().isSelectOnShape ? api.wb.cellEditor : null;
	}

	/** The text that is open in a shape on a slide or a sheet. */
	function openShape(api) {
		const document = !api.wb && api.WordControl.m_oLogicDocument;
		if (document && (document.IsDocumentEditor() || api.isPdfEditor())) // nobody writes in a PDF
			return null;
		const controller = document ? document.GetCurrentController() : api.wb.getWorksheet().objectRender.controller;
		return controller ? controller.getTargetDocContent() : null;
	}

	function openText(api) {
		const document = !api.wb && api.WordControl.m_oLogicDocument;
		return document && document.IsDocumentEditor() ? document : openShape(api);
	}

	/** Up to the ends of the paragraph, or to what is not text. Nothing when something is chosen: then there is no caret. */
	function textAround(api, count) {
		const cell = openCell(api);
		if (cell) {
			if (cell.selectionBegin !== cell.selectionEnd)
				return {before: "", after: ""};
			const from = Math.max(cell.cursorPos - count, 0);
			return {before: cell.getText(from, cell.cursorPos - from), after: cell.getText(cell.cursorPos, count)};
		}

		const text = openText(api);
		const paragraph = text && !text.IsSelectionUse() && text.GetCurrentParagraph();
		if (!paragraph)
			return {before: "", after: ""};
		const read = function (isBefore) {
			const signs = new CParagraphRunElements(paragraph.getCurrentPos(), count, [para_Text, para_Space], isBefore);
			signs.SetBreakOnBadType(true);
			signs.SetBreakOnMath(true);
			isBefore ? paragraph.GetPrevRunElements(signs) : paragraph.GetNextRunElements(signs);
			return toText(signs.GetElements().map(function (sign) { return sign.GetCodePoint(); }));
		};
		return {before: read(true), after: read(false)};
	}

	// ---- the caret ----

	// A finger that slides over the space bar moves the caret of the field, and some keyboards can choose everything.
	function onSelection(field) {
		const area = field.HtmlArea, from = area.selectionStart, to = area.selectionEnd;
		if (window.document.activeElement !== area || field.isWordOpen || field.Api.isLongAction() || area.value !== field.Text)
			return;
		if (from === to) {
			moveCaret(field, to);
			afterChange(field);
		} else if (0 === from && area.value.length === to) {
			field.Api.asc_EditSelectAll();
			field.clear(true);
		}
	}

	// Chrome 103 forgets where the caret was while a button of the menu has the focus. That is no arrow key.
	function putCaretBack(field) {
		const area = field.HtmlArea;
		if (area.value === field.Text && area.selectionStart === area.selectionEnd)
			area.setSelectionRange(field.place, field.place);
	}

	function moveCaret(field, place) {
		const passed = field.Text.slice(Math.min(place, field.place), Math.max(place, field.place));
		const letters = Array.from(new window["Intl"]["Segmenter"]("hi")["segment"](passed)).length;
		const cell = letters && openCell(field.Api);
		if (cell)
			cell.setFocus(true); // else an arrow key leaves a cell whose text was begun without opening it first
		for (let i = 0; i < letters; ++i)
			field.emulateKeyDownApi(place < field.place ? LEFT : RIGHT);
		field.place = place;
	}

	function afterChange(field) {
		const isAtEnd = 0 === field.place || field.Text.length === field.place;
		isAtEnd ? showNow(field) : show(field);
	}

	// ---- the text ----

	input.onInput = function (event) {
		const type = event.type.toLowerCase();
		if (event.target && 0 === type.indexOf("composition")) // the event of the engine, when a font has been loaded, has no target
			this.isWordOpen = "compositionend" !== type;
		if (this.Api.isLongAction())
			return AscCommon.stopEvent(event);
		this.onFocusInputTextEnd();

		const value = this.getAreaValue(), end = findEnd(this, value), place = this.Text.length - (value.length - end);
		const old = this.Text.slice(0, place).codePointsArray(), now = value.slice(0, end).codePointsArray();
		let same = 0;
		while (same < old.length && old[same] === now[same])
			++same;
		const gone = old.slice(same), added = now.slice(same);

		// In the document the word is open as long as nothing else changes. It begins at start.
		if (!this.isWordOpen || "compositionstart" === type || place !== this.place || same < this.start || -1 !== added.indexOf(LINE))
			this.compositeEnd();
		if (!this.IsComposition) {
			moveCaret(this, place);
			this.start = same;
		}

		// The browser tells of each letter more than once. This is called again when a sign needs a font that is not loaded yet.
		if (value !== this.Text && this.checkTextInput(this.IsComposition ? now.slice(this.start) : added, gone))
			return;
		if (value !== this.getAreaValue())
			return; // the change of the document has cleared the field
		this.Text = value;
		this.place = end;
		if (!this.isWordOpen) {
			moveCaret(this, this.HtmlArea.selectionEnd);
			afterChange(this);
		}
	};

	// The end of what is new in the field. What is behind the caret stays as it was, except when a keyboard writes "()"
	// and puts the caret between them.
	function findEnd(field, value) {
		const caret = field.HtmlArea.selectionEnd;
		if (!field.IsComposition && field.Text.endsWith(value.slice(caret)))
			return caret;
		let place = field.place;
		while (!value.endsWith(field.Text.slice(place)))
			++place;
		return value.length - (field.Text.length - place);
	}

	/** Called by the engine, when it has the fonts, for text that does not belong to a word that is open in the document. */
	input.addTextCodes = function (codes, gone) {
		const isOneLine = -1 === codes.indexOf(LINE);
		if (this.isWordOpen && isOneLine) {
			remove(this, gone, !codes.length);
			this.compositeStart();
			this.compositeReplace(codes);
			return;
		}

		// A word that a keyboard corrects is one step for undo.
		if (gone.length && codes.length && isOneLine && -1 === gone.indexOf(LINE) && replace(this, gone, codes))
			return;
		remove(this, gone, !codes.length);
		for (let from = 0; from < codes.length;) {
			const line = codes.indexOf(LINE, from), to = -1 === line ? codes.length : line;
			if (from < to)
				this.Api.asc_enterText(codes.slice(from, to));
			if (to === line)
				this.emulateKeyDownApi(ENTER);
			from = to + 1;
		}
	};

	// For a new word in a shape the engine looks up the paragraph first and then removes what was chosen. When that went
	// over several paragraphs, it writes the word into one that is not there any more.
	input.compositeStart = function () {
		const text = this.IsComposition ? null : openShape(this.Api);
		if (text && text.IsSelectionUse() && text.Selection.StartPos !== text.Selection.EndPos)
			this.emulateKeyDownApi(BACKSPACE);
		compositeStart.call(this);
	};

	/** What is not in front of the caret of the document any more stays, but a backspace always does something. */
	function remove(field, gone, isBackspace) {
		for (let end = gone.length; end > 0;) {
			const line = gone.lastIndexOf(LINE, end - 1);
			if (line + 1 < end && !replace(field, gone.slice(line + 1, end), [])) {
				if (isBackspace)
					field.emulateKeyDownApi(BACKSPACE);
				return;
			}
			if (-1 !== line)
				field.emulateKeyDownApi(BACKSPACE);
			end = line;
		}
	}

	// The engine only replaces what was typed last, and nothing after a first time.
	let isTakenBack = false;
	const isTypedLast = AscWord.checkAsYouTypeEnterText;
	AscWord.checkAsYouTypeEnterText = function () {
		return isTakenBack || isTypedLast.apply(this, arguments);
	};

	/** Replaces signs in front of the caret of the document. The answer is whether they were there. */
	function replace(field, old, codes) {
		const api = field.Api, cell = openCell(api);
		if (cell && cell.selectionBegin !== cell.selectionEnd)
			return false;
		isTakenBack = true;
		const isDone = true === api.asc_correctEnterText(old, codes);
		isTakenBack = false;
		if (isDone)
			return true;
		// It only takes whole syllables.
		if (cell || textAround(api, old.length).before !== toText(old))
			return false;
		field.removeText(old.length);
		if (codes.length)
			api.asc_enterText(codes);
		return true;
	}
})(window);
