// The text of a document without anything else, for the menu "file". Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;

	const LINE = "\r\n", SIGN = /[\uf000-\uf0ff]/g; // the signs of fonts like Symbol, which are something else in every other font
	const LETTERS = [para_Text, para_Space, para_Math_Text, para_Math_BreakOperator];

	function lettersOf(run) {
		if (run.GetReviewType() === reviewtype_Remove)
			return "";
		return run.Content.map(function (item) {
			if (LETTERS.includes(item.Type))
				return String.fromCodePoint(item.GetCodePoint());
			return item.Type === para_Tab ? "\t" : item.Type === para_NewLine ? LINE : "";
		}).join("");
	}

	/** Of a paragraph, a line, a link, a field or a formula. Without what is recorded as deleted. */
	function textOf(element) {
		if (element instanceof ParaRun)
			return lettersOf(element);
		if (element instanceof ParaMath)
			return element.GetText(false);
		return element.Content ? element.Content.map(textOf).join("") : "";
	}

	Daftar["textOfParagraph"] = textOf;

	function endOf(paragraph) {
		if (!paragraph.IsTableCellContent() || paragraph.Get_DocumentNext())
			return LINE;
		return paragraph.Parent.IsLastTableCellInRow(false) ? LINE : "\t";
	}

	/** As other programs write it, too: a tab between two cells, and lists with their numbers. */
	Daftar["plainText"] = (api) => documentOf(api).GetAllParagraphs({OnlyMainDocument: true, All: true})
		.filter((paragraph) => !paragraph.GetParentShape())
		.map((paragraph) => paragraph.GetNumberingTextWithSuffix({TabSymbol: "\t"}).replace(SIGN, "\u2022") + textOf(paragraph) + endOf(paragraph)).join("");
})();
