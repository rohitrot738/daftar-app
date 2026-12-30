// Documents: what the engine does differently with a finger than a person expects.
// Compiled together with the engine.
(function () {
	// Two taps on the empty part of a page would fill it with empty paragraphs and tabs up to the finger.
	CDocument.prototype.Extend_ToPos = function () {};
	Paragraph.prototype.extendLastLineToXY = function () { return false; };

	// The engine looks whether the chosen text is in sight, and fails when that is not laid out: a header, for example.
	const isSelectionVisible = CDocument.prototype._isSelectionVisible;
	CDocument.prototype._isSelectionVisible = function () {
		return null !== this.GetSelectionBounds() && isSelectionVisible.call(this);
	};

	// A style goes to the whole paragraph. The engine gives it only to the chosen words, which then
	// look like a heading but are none: they are missing in a table of contents.
	const setStyle = CDocument.prototype.SetParagraphStyle;
	CDocument.prototype.SetParagraphStyle = function (name) {
		return setStyle.call(this, name, false);
	};

	// Lists of the places where words may be divided at the end of a line: those that come with the app
	// (web/dictionaries). The engine would ask for many others.
	const LISTS = {1033: 'en_US', 2057: 'en_US', 3081: 'en_US', 4105: 'en_US', 16393: 'en_US', 1081: 'hi_IN'};
	AscCommon.spellcheckGetLanguages = function () {
		const languages = {};
		for (const code in LISTS) languages[code] = {'hyphen': true, 'name': LISTS[code]};
		return languages;
	};

	// A list button changes the chosen paragraphs, without a selection the one with the caret. The
	// engine changes the whole list then, so nobody could end a list with it. When a number itself
	// is chosen, it still stands for its list.
	AscWord.CNumberingApplicator.prototype.GetCurrentNumPr = function () {
		return this.Document.GetSelectedNum();
	};

	// "Not automatic" about the space around all paragraphs says nothing to Word, and to LibreOffice that there is
	// none under the last line of a list.
	const defaults = CStyles.prototype.GetDefaultParaPrForWrite;
	CStyles.prototype.GetDefaultParaPrForWrite = function () {
		const props = defaults.call(this);
		props.Spacing.BeforeAutoSpacing = props.Spacing.BeforeAutoSpacing || undefined;
		props.Spacing.AfterAutoSpacing = props.Spacing.AfterAutoSpacing || undefined;
		return props;
	};

	// A field can be tied to data inside the file, like the title on a cover page. Word shows that data, whatever
	// stands in the field. The engine changes only the field, so a field with a new text is no longer tied.
	function textOf(field) {
		return field.IsPlaceHolder() ? "" : field.GetInnerText();
	}
	// Only text of one look, in one paragraph. A computer writes Hindi in the middle of it as a piece of its own.
	function isPlain(field) {
		const inside = field instanceof CBlockLevelSdt ? field.Content.Content : [field];
		if (1 !== inside.length || !Array.isArray(inside[0].Content))
			return false;
		const looks = [];
		for (const run of inside[0].Content) {
			if (!(run instanceof ParaRun) || run.Content.some(function (part) {
				return !part.IsText() && !part.IsSpace() && !part.IsTab() && !part.IsParaEnd() && !(part.IsBreak() && part.IsLineBreak());
			}))
				return false;
			if (run.IsEmpty() || run.Content[0].IsParaEnd())
				continue;
			const look = run.Pr.Copy();
			look.CS = look.RFonts.Hint = undefined;
			look.Lang = new CLang();
			looks.push(look);
		}
		return looks.every(function (look) { return look.IsEqual(looks[0]); });
	}
	[CBlockLevelSdt.prototype, CInlineLevelSdt.prototype].forEach(function (Field) {
		// The engine calls this when it has read a field, ...
		Field.checkDataBinding = function () {
			this.tie = {data: this.Pr.DataBinding, text: textOf(this)};
		};
		// ... and this before it writes one.
		Field.updateDataBinding = function () {
			this.Pr.DataBinding = this.tie && this.tie.text === textOf(this) ? this.tie.data : undefined;
		};
		// Word ties only fields for plain text. The engine writes none, because anything can be put into them here.
		Field.IsContentControlText = function () {
			return true === this.Pr.Text && isPlain(this);
		};
	});
})();
