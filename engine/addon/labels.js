// Envelopes, and sheets of labels that stick. Both are tables without lines, whose cells stand where the addresses belong.
// Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;
	const A4 = [210, 297]; // all lengths are in mm
	const EDGE = 10; // of an envelope
	const REST = 1; // so much room the line below a table needs
	const near = (a, b) => Math.abs(a - b) < 0.5;

	/** Nothing is written in the file yet. */
	const isBlank = ({Content: content}) => content.length === 1 && content[0].IsParagraph() && content[0].IsEmpty() && !content[0].GetAllDrawingObjects().length;
	Daftar["isBlank"] = (api) => isBlank(documentOf(api));

	/** The chosen text, for the address that stands in the letter. */
	Daftar["chosenLines"] = function (api) {
		const document = documentOf(api);
		return document.IsSelectionUse() ? (document.GetSelectedText(false, {NewLineParagraph: true, ParaSeparator: "\n", NewLineSeparator: "\n"}) || "").replace(/\r\n?/g, "\n").trim() : "";
	};

	const setPages = function (section, [width, height], [left, top]) {
		section.SetPageSize(width, height);
		section.SetOrientation(width > height ? Asc.c_oAscPageOrientation.PageLandscape : Asc.c_oAscPageOrientation.PagePortrait, false);
		section.SetPageMargins(left, top, left, 0);
	};

	/** @param {number[]} columns  @param {number[]} rows */
	function gridOf(document, columns, rows) {
		const table = new CTable(document.DrawingDocument, document, true, rows.length, columns.length, columns, false);
		table.Set_TableStyle(document.Styles.Get_Default_Table());
		table.SetTableLayout(tbllayout_Fixed);
		table.Set_TableW(tblwidth_Mm, columns.reduce((sum, width) => sum + width, 0));
		table.Set_TableCellMar(0, 0, 0, 0);
		table.Set_TableInd(0);
		rows.forEach(function (height, i) {
			table.Content[i].SetHeight(height, Asc.linerule_Exact);
			table.Content[i].Content.forEach((cell, j) => cell.SetW(new CTableMeasurement(tblwidth_Mm, columns[j])));
		});
		return table;
	}

	/** @param {number} size  of the letters, in points */
	function fill(document, cell, pieces, size) {
		const content = cell.GetContent(), paragraphs = Daftar["mailParagraphs"](document, pieces);
		paragraphs.forEach(function (paragraph, i) {
			paragraph.Set_Spacing({Before: 0, After: 0, Line: 1, LineRule: linerule_Auto}, false);
			paragraph.ApplyTextPr(new CTextPr({FontSize: size, FontSizeCS: size}));
			content.AddToContent(i, paragraph);
		});
		content.RemoveFromContent(paragraphs.length, content.Content.length - paragraphs.length);
	}

	/** A file cannot end with a table, nor can a section: the line below it is as good as not there. */
	const shrink = (paragraph) => paragraph.Set_Spacing({Before: 0, After: 0, Line: 0.3528, LineRule: linerule_Exact}, false);

	/** Runs an action with the fonts for some pieces, as one step to undo. */
	function change(api, pieces, action) {
		const document = documentOf(api), text = pieces.map((piece) => (typeof piece === "string" ? piece : piece["shown"])).join("");
		AscFonts.FontPickerByCharacter.checkText(text, api, function () {
			Daftar["inOneStep"](document, function () {
				document.RemoveSelection();
				action(document);
				document.Recalculate();
			});
			document.UpdateInterface();
			document.UpdateSelection();
		});
	}

	/** Puts a table before everything else, on pages of its own unless the file is empty. */
	function addAtStart(document, table, size, margins) {
		const isAlone = isBlank(document), section = isAlone ? document.SectionsInfo.GetSectPrByIndex(0) : new AscWord.SectPr(document);
		const below = isAlone ? document.Content[0] : new AscWord.Paragraph();
		if (!isAlone) {
			const next = document.SectionsInfo.GetSectPrByIndex(0);
			next.Set_Type(Asc.c_oAscSectionBreakType.NextPage);
			section.SetPageNumStart(0); // the letter still begins with page 1
			document.AddToContent(0, below);
		}
		setPages(section, size, margins);
		shrink(below);
		if (!isAlone)
			below.Set_SectionPr(section);
		document.AddToContent(0, table);
		table.MoveCursorToStartPos(false);
		document.CurPos.ContentPos = 0;
	}

	/**
	 * @param {{width: number, height: number, from: Array, to: Array}} envelope  from, to: the addresses, see mail.js
	 */
	Daftar["addEnvelope"] = function (api, envelope) {
		const {"width": width, "height": height, "from": from, "to": to} = envelope;
		change(api, [...from, ...to], function (document) {
			const inner = [width - 2 * EDGE, height - 2 * EDGE], top = inner[1] * 0.4;
			const table = gridOf(document, [inner[0] * 0.45, inner[0] * 0.55], [top, inner[1] - top]);
			fill(document, table.GetRow(0).GetCell(0), from, 10);
			fill(document, table.GetRow(1).GetCell(1), to, 14);
			addAtStart(document, table, [width, height], [EDGE, EDGE]);
		});
	};

	const NEXT = {code: [" NEXT "]};
	/** Lengths with gaps between them. */
	const withGaps = (count, length, gap) => Array.from({length: gap ? 2 * count - 1 : count}, (_, i) => (gap && i % 2 ? gap : length));

	/**
	 * Fills an empty file with a sheet of labels, in the middle of the paper.
	 * @param {{columns: number, rows: number, width: number, height: number, gap: number, rowGap: number, pieces: Array, next: string|null}} labels
	 *   gap: beside each other. next: each one is for the next person, and this is what stands there. null: they are all the same
	 */
	Daftar["addLabels"] = function (api, labels) {
		const {"pieces": pieces, "next": next} = labels;
		const columns = withGaps(labels["columns"], labels["width"], labels["gap"]), rows = withGaps(labels["rows"], labels["height"], labels["rowGap"]);
		const [left, top] = [columns, rows].map((lengths, i) => Math.max(0, (A4[i] - lengths.reduce((sum, length) => sum + length, 0)) / 2));
		if (top < REST)
			rows[rows.length - 1] -= REST - top;
		change(api, pieces, function (document) {
			const table = gridOf(document, columns, rows);
			table.Set_TableCellMar(3, 0, 3, 0);
			labelsOf(table).forEach(function (cell, i) {
				fill(document, cell, i && next !== null ? [{"code": NEXT.code, "shown": next}, ...pieces] : pieces, 11);
				cell.Set_VAlign(vertalignjc_Center);
			});
			addAtStart(document, table, A4, [left, top]);
		});
	};

	/** The cells that are as large as the first one: the others are gaps. */
	function labelsOf(table) {
		const [first] = table.Content, height = first.GetHeight().Value, width = first.GetCell(0).GetW().W;
		return table.Content.filter((row) => Math.abs(row.GetHeight().Value - height) <= REST)
			.flatMap((row) => row.Content.filter((cell) => near(cell.GetW().W, width)));
	}

	const sheetHere = function (document) {
		const table = document.GetCurrentTablesStack()[0];
		return table && labelsOf(table).length > 1 ? table : null;
	};
	Daftar["hasLabels"] = (api) => Boolean(sheetHere(documentOf(api)));

	/** What is in the first label of the sheet at the caret comes into all others, each for the next person. */
	Daftar["spreadLabel"] = function (api, next) {
		change(api, [next], function (document) {
			const [first, ...others] = labelsOf(sheetHere(document));
			for (const cell of others) {
				const content = cell.GetContent();
				content.Copy2(first.GetContent());
				const paragraph = content.GetFirstParagraph(), [{Content: runs}] = Daftar["mailParagraphs"](document, [{"code": NEXT.code, "shown": next}]);
				runs.slice(0, -1).forEach((run, i) => paragraph.AddToContent(i, run));
			}
		});
	};
})();
