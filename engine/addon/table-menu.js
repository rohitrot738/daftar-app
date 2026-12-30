// What the menu "table" of a document needs: how the table and its chosen cells look, in one piece, and what the engine
// does not do with tables: splitting one into two, and putting its rows in order. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const POINT = 25.4 / 72; // mm
	const EVERYWHERE = 100; // percent
	const {none} = AscWord.BorderType;
	const documentOf = (api) => api.WordControl.m_oLogicDocument;

	/** The table whose cells are chosen, or the innermost one around the caret. */
	function tableOf(api) {
		const tables = documentOf(api).GetCurrentTablesStack();
		return tables.find((table) => table.IsCellSelection()) || tables[tables.length - 1] || null;
	}

	/** Runs an action that works on chosen cells. If there are none, for the one at the caret. */
	function withCells(table, action) {
		const {Selection: selection, CurCell: cell} = table;
		if (table.IsCellSelection())
			return action();
		const {Use, Type, Data} = selection;
		selection.Use = true;
		selection.Type = table_Selection_Cell;
		selection.Data = [{Row: cell.Row.Index, Cell: cell.Index}];
		try {
			return action();
		} finally {
			selection.Use = Use;
			selection.Type = Type;
			selection.Data = Data;
		}
	}

	const chosenCells = (table) => withCells(table, () => table.GetSelectionArray(true).map((place) => table.GetRow(place.Row).GetCell(place.Cell)));
	function chosenRows(table) {
		const {Start, End} = withCells(table, () => table.GetSelectedRowsRange());
		return table.Content.slice(Start, End + 1);
	}
	const allCells = (table) => table.Content.flatMap((row) => row.Content);
	const isContinued = (cell) => vmerge_Continue === cell.GetVMerge();

	const hex = (colour) => "#" + [colour.r, colour.g, colour.b].map((part) => part.toString(16).padStart(2, "0")).join("");
	const colourOf = (hex) => { const [r, g, b] = hex.match(/[0-9a-f]{2}/gi).map((part) => parseInt(part, 16)); return new AscWord.CDocumentColor(r, g, b, false); };

	// ---- how it is ----

	/** null: there is none, undefined: not all of them are the same */
	function lineOf(border) {
		if (!border || undefined === border.Value)
			return border ? undefined : null;
		return border.IsNone() ? null : {"kind": border.getValue(), "size": border.Size / POINT, "colour": border.Color && !border.Color.Auto ? hex(border.Color) : "#000000"};
	}
	/** The other way round than linesOf() and sidesOf(). */
	function withSides(sides, valueOf) {
		const its = {};
		if ("top" in sides) its.Top = valueOf(sides["top"]);
		if ("bottom" in sides) its.Bottom = valueOf(sides["bottom"]);
		if ("left" in sides) its.Left = valueOf(sides["left"]);
		if ("right" in sides) its.Right = valueOf(sides["right"]);
		return its;
	}
	const linesOf = (borders) => ({
		"top": lineOf(borders.Top), "bottom": lineOf(borders.Bottom), "left": lineOf(borders.Left), "right": lineOf(borders.Right), "rows": lineOf(borders.InsideH), "columns": lineOf(borders.InsideV)
	});
	const placeOf = (place) => ({"from": place.RelativeFrom, "align": place.UseAlign ? place.Align : null, "value": place.UseAlign ? null : place.Value});
	const sidesOf = (room) => ({"top": room.Top, "bottom": room.Bottom, "left": room.Left, "right": room.Right});

	/**
	 * All about the table at the caret. What stands here for cells is about the chosen ones, or the one at the caret.
	 * Lengths are in mm, lines in points. null: there is no table
	 */
	Daftar["table"] = function (api) {
		const table = tableOf(api);
		return table && Daftar["withPageWidths"](table, () => withCells(table, function () {
			const pr = table.Get_Props(), {TableW: wide} = table.Get_CompiledPr(false).TablePr;
			const rows = chosenRows(table), cells = chosenCells(table), height = rows[0].GetHeight(), look = table.TableLook;
			const isOwn = 0 !== pr.CellMargins.Flag, isWide = tblwidth_Pct === wide.Type && Math.abs(wide.W - EVERYWHERE) < 0.1;
			const isFixed = tbllayout_Fixed === table.Get_CompiledPr(false).TablePr.TableLayout;
			const shade = pr.CellsBackground;
			return {
				"style": table.TableStyle,
				"look": {"header": look.FirstRow, "total": look.LastRow, "first": look.FirstCol, "last": look.LastCol, "rows": look.BandHor, "columns": look.BandVer},
				"shade": shade ? Asc.c_oAscShdNil === shade.Value || !shade.Color || shade.Fill && shade.Fill.Auto ? null : hex(shade.Fill || shade.Color) : undefined,
				"borders": linesOf(pr.CellBorders),
				"hasRows": rows.length > 1, "hasColumns": cells.some((cell) => cell.Row === cells[0].Row && cell !== cells[0]),
				"columnWidth": pr.ColumnWidth, "rowHeight": height.IsAuto() ? 0 : height.GetValue(), "rowExact": Asc.linerule_Exact === height.GetRule(),
				"fit": isFixed ? "fixed" : isWide ? "page" : tblwidth_Auto === wide.Type && allCells(table).every((cell) => tblwidth_Auto === cell.Get_W().Type) ? "text" : null,
				"vertical": pr.CellsVAlign, "direction": pr.CellsTextDirection, "wraps": !pr.CellsNoWrap,
				"margins": sidesOf(isOwn ? pr.CellMargins : pr.TableDefaultMargins), "ownMargins": isOwn, "spacing": pr.TableSpacing || 0,
				"align": pr.TableAlignment, "indent": pr.TableIndent, "floats": !table.IsInline(), "canFloat": Boolean(pr.CanBeFlow),
				"placeX": table.IsInline() ? null : placeOf(pr.PositionH), "placeY": table.IsInline() ? null : placeOf(pr.PositionV), "gaps": sidesOf(pr.TablePaddings),
				"header": pr.RowsInHeader, "whole": rows.every((row) => row.Get_CompiledPr(false).CantSplit),
				"title": pr.TableCaption || "", "words": pr.TableDescription || "",
				"canMerge": documentOf(api).CanMergeTableCells(), "canSplit": documentOf(api).CanSplitTableCells(), "canSort": canSort(table), "row": rows[0].Index
			};
		}));
	};

	// ---- other looks ----

	/** @param {{kind: number, size: number, colour: string}|null} line */
	function borderOf(line) {
		const border = new AscWord.CBorder();
		border.setValue(line ? line["kind"] : none);
		border.Size = line ? line["size"] * POINT : 0;
		border.Color = colourOf(line ? line["colour"] : "#000000");
		return border;
	}

	const FIT = {
		"text": function (table) {
			table.SetTableLayout(tbllayout_AutoFit);
			table.Set_TableW(tblwidth_Auto, 0);
			allCells(table).forEach((cell) => cell.Set_W(new CTableMeasurement(tblwidth_Auto, 0)));
		},
		"page": function (table) {
			table.SetTableLayout(tbllayout_AutoFit);
			table.Set_TableW(tblwidth_Pct, EVERYWHERE);
		},
		"fixed": function (table) {
			const widths = allCells(table).map((cell) => cell.GetCalculatedW());
			table.SetTableGrid(table.TableGridCalc.slice());
			table.SetTableLayout(tbllayout_Fixed);
			table.Set_TableW(tblwidth_Auto, 0);
			allCells(table).forEach((cell, i) => cell.Set_W(new CTableMeasurement(tblwidth_Mm, widths[i])));
		}
	};

	// One function for each name that Daftar.table() has. They get the table and the new value.
	const PUT = {
		"style": (table, id) => table.Set_Props({TableStyle: id}),
		"look": (table, look) => table.Set_Props({TableLook: {FirstRow: look["header"], LastRow: look["total"], FirstCol: look["first"], LastCol: look["last"], BandHor: look["rows"], BandVer: look["columns"]}}),
		"shade": function (table, shade) {
			const auto = new AscWord.CDocumentColor(255, 255, 255, true);
			chosenCells(table).forEach((cell) => cell.Set_Shd({Value: Asc.c_oAscShdClear, Color: auto, Fill: shade ? colourOf(shade) : auto}));
		},
		"borders": function (table, lines) {
			const borders = withSides(lines, borderOf);
			if ("rows" in lines) borders.InsideH = borderOf(lines["rows"]);
			if ("columns" in lines) borders.InsideV = borderOf(lines["columns"]);
			table.Set_Props({CellSelect: true, CellBorders: borders});
		},
		"columnWidth": function (table, width) {
			table.SetColumnWidth(width);
			if (tblwidth_Pct === table.Get_CompiledPr(false).TablePr.TableW.Type)
				table.Set_TableW(tblwidth_Auto, 0); // else the others would get the rest, and this one another width
		},
		"rowHeight": (table, height) => chosenRows(table).forEach(function (row) {
			const now = row.GetHeight();
			row.SetHeight(height, height ? now.IsAuto() ? Asc.linerule_AtLeast : now.GetRule() : Asc.linerule_Auto);
		}),
		"rowExact": (table, isExact) => chosenRows(table).forEach((row) => row.SetHeight(row.GetHeight().GetValue(), isExact ? Asc.linerule_Exact : Asc.linerule_AtLeast)),
		"fit": (table, to) => FIT[to](table),
		"vertical": (table, place) => table.Set_Props({CellsVAlign: place}),
		"direction": (table, direction) => table.Set_Props({CellsTextDirection: direction}),
		"wraps": (table, wraps) => table.Set_Props({CellsNoWrap: !wraps}),
		"margins": function (table, margins) {
			const change = withSides(margins, (mm) => mm);
			if (0 === table.Get_Props().CellMargins.Flag)
				return table.Set_Props({TableDefaultMargins: change});
			change.Flag = 2;
			table.Set_Props({CellMargins: change});
		},
		"ownMargins": (table, isOwn) => table.Set_Props({CellMargins: isOwn ? Object.assign({Flag: 2}, table.Get_Props().TableDefaultMargins) : {Flag: 0}}),
		"spacing": (table, spacing) => table.Set_Props({TableSpacing: spacing || null}),
		"align": (table, align) => table.Set_Props({TableAlignment: align}),
		"indent": (table, indent) => table.Set_Props({TableIndent: indent}),
		"floats": (table, floats) => table.Set_Props(floats ? {
			TableWrappingStyle: 1, PositionH: {RelativeFrom: Asc.c_oAscHAnchor.Text, UseAlign: false, Value: 0}, PositionV: {RelativeFrom: Asc.c_oAscVAnchor.Text, UseAlign: false, Value: 0},
			TablePaddings: {Left: 3.2, Right: 3.2, Top: 0, Bottom: 0}
		} : {TableWrappingStyle: 0}),
		"placeX": (table, place) => table.Set_PositionH(place["from"], null !== place["align"], null !== place["align"] ? place["align"] : place["value"]),
		"placeY": (table, place) => table.Set_PositionV(place["from"], null !== place["align"], null !== place["align"] ? place["align"] : place["value"]),
		"gaps": (table, gaps) => table.Set_Distance(gaps["left"], gaps["top"], gaps["right"], gaps["bottom"]),
		"header": (table, isHeader) => table.Set_Props({RowsInHeader: isHeader}),
		"whole": (table, isWhole) => chosenRows(table).forEach(function (row) {
			const pr = row.Pr.Copy();
			pr.CantSplit = isWhole;
			row.Set_Pr(pr);
		}),
		"title": (table, title) => table.Set_TableCaption(title),
		"words": (table, words) => table.Set_TableDescription(words)
	};

	/** Runs an action with the table at the caret, as one step to undo. */
	function change(api, action) {
		const document = documentOf(api), table = tableOf(api);
		if (!table)
			return;
		document.StartAction(AscDFH.historydescription_Document_ApplyTablePr);
		Daftar["withPageWidths"](table, () => action(table));
		document.Recalculate();
		document.UpdateInterface();
		document.UpdateSelection();
		document.FinalizeAction();
	}

	/** @param {object} values  names and values like those that Daftar.table() has */
	Daftar["changeTable"] = (api, values) => change(api, (table) => withCells(table, () => Object.keys(values).forEach((name) => PUT[name](table, values[name]))));

	/** The styles for tables that the file has. @returns {{id: string, name: string}[]} */
	Daftar["tableStyles"] = (api) => documentOf(api).GetAllTableStyles().map((style) => ({"id": style.GetId(), "name": style.GetName()}));

	// The engine makes styles for tables like those of Word in every document. Where Word leaves the letters as they are,
	// it makes them grey Arial of 11 points, but only in some of the rows.
	const PARTS = (style) => [style, style.TableWholeTable, style.TableFirstRow, style.TableLastRow, style.TableFirstCol, style.TableLastCol,
		style.TableBand1Horz, style.TableBand2Horz, style.TableBand1Vert, style.TableBand2Vert, style.TableTLCell, style.TableTRCell, style.TableBLCell, style.TableBRCell];
	const initEditor = Asc.asc_docs_api.prototype.InitEditor;
	Asc.asc_docs_api.prototype.InitEditor = function () {
		initEditor.apply(this, arguments);
		documentOf(this).GetAllTableStyles().flatMap(PARTS).forEach(function ({TextPr: letters}) {
			const {Color: colour} = letters;
			letters.RFonts = new CRFonts();
			letters.FontSize = letters.FontSizeCS = undefined;
			if (colour && 0x40 === colour.r && 0x40 === colour.g && 0x40 === colour.b)
				letters.Color = undefined;
		});
	};

	/** A little picture of a style, with the parts of it that the table at the caret shows. @returns {string} its address */
	Daftar["tableStylePicture"] = function (api, id) {
		const table = tableOf(api), painter = new AscCommon.CTableStylesPreviewGenerator(documentOf(api));
		painter.TableLook = table ? table.TableLook : painter.DrawingDocument.GetTableLook(true);
		return Daftar["asPrinted"](documentOf(api), () => painter.GetPreview(documentOf(api).GetStyles().Get(id)).image);
	};

	// ---- rows ----

	// The engine's own way to take a row out tells its content that it is gone for good.
	function takeRow(table, index) {
		const row = table.Content[index];
		AscCommon.History.Add(new CChangesTableRemoveRow(table, index, [row]));
		--table.Rows;
		[table.Content, table.TableRowsBottom, table.RowsInfo].forEach((list) => list.splice(index, 1));
		table.Internal_ReIndexing(index);
		return row;
	}

	/** Makes two tables of the one at the caret. The second one begins with the row at the caret. */
	Daftar["splitTable"] = (api) => change(api, function (table) {
		const [{Index: first}] = chosenRows(table), count = table.Content.length, parent = table.GetParent(), {Distance: gaps, PositionH, PositionV} = table;
		if (!first)
			return;
		table.RemoveSelection();
		const next = new CTable(table.DrawingDocument, parent, table.Inline, 0, 0, table.TableGrid.slice(), false);
		next.Set_Distance(gaps.L, gaps.T, gaps.R, gaps.B);
		next.Set_PositionH(PositionH.RelativeFrom, PositionH.Align, PositionH.Value);
		next.Set_PositionV(PositionV.RelativeFrom, PositionV.Align, PositionV.Value);
		next.Set_TableStyle(table.TableStyle);
		next.Set_TableLook(table.TableLook.Copy());
		next.SetPr(table.Pr.Copy());
		table.CurCell = table.Content[0].GetCell(0);
		for (let i = first; i < count; ++i)
			next.private_AddRow(next.Content.length, 0, true, takeRow(table, first));
		next.Content[0].Content.filter(isContinued).forEach((cell) => cell.SetVMerge(vmerge_Restart));
		next.CurCell = next.Content[0].GetCell(0);
		[table, next].forEach((one) => { one.private_UpdateTableGrid(); one.Recalc_CompiledPr2(); });
		const index = table.GetIndex();
		parent.AddToContent(index + 1, new AscWord.Paragraph());
		parent.AddToContent(index + 2, next);
		next.CurCell.Content.MoveCursorToStartPos();
		next.Document_SetThisElementCurrent(false);
	});

	/** The rows that would be put in order: the chosen ones if there are several, else all. [the first one, how many] */
	function rowsToSort(table) {
		const rows = table.IsCellSelection() ? chosenRows(table) : [];
		return rows.length > 1 ? [rows[0].Index, rows.length] : [0, table.Content.length];
	}
	/** Not if some of the cells are joined ones. */
	const canSort = (table) => table.Content.length > 1 && !allCells(table).some(isContinued) && table.Content.every((row) => row.Content.length === table.Content[0].Content.length);
	/** The texts of those rows. @returns {string[][]} */
	Daftar["rowTexts"] = function (api) {
		const table = tableOf(api), [first, count] = rowsToSort(table);
		return table.Content.slice(first, first + count).map((row) => row.Content.map((cell) => cell.Content.GetText({ParaSeparator: " "}).trim()));
	};
	/** Gives those rows another order. @param {number[]} order  the places that they have now */
	Daftar["orderRows"] = (api, order) => change(api, function (table) {
		const [first] = rowsToSort(table), rows = order.map((index) => table.Content[first + index]);
		rows.forEach(function (row, i) {
			if (row.Index === first + i)
				return;
			const info = table.RowsInfo[row.Index];
			table.private_AddRow(first + i, 0, true, takeRow(table, row.Index));
			table.RowsInfo[first + i] = info;
		});
	});

	// ---- formulas ----

	// A comma in the picture of a number says that its digits stand in groups of three, wherever it is. The engine writes
	// it also when there are no thousands, or when the picture begins with it.
	const Formula = CFieldInstructionFORMULA.prototype, setFormat = Formula.SetFormat;
	Formula.SetFormat = function (format) {
		if (!format || !/,/.test(format.sFormat))
			return setFormat.call(this, format);
		const plain = AscCommon.oNumFormatCache.get(format.sFormat.replace(/,/g, ""), AscCommon.NumFormatType.WordFieldNumeric);
		const grouped = Object.create(format);
		grouped.formatToWord = (...values) => plain.formatToWord(...values).replace(/\d+/, (digits) => digits.replace(/\B(?=(\d{3})+$)/g, ","));
		return setFormat.call(this, grouped);
	};

	// ---- rows and pages ----

	// The engine keeps a row on one page only if it has a height of its own. "The row stays whole" was a note in the file.
	const Cell = CTableCell.prototype;
	const hasBegun = Cell.Content_Is_ContentOnFirstPage;
	Cell.Content_Is_ContentOnFirstPage = function () {
		const {Row: row, Content: content} = this, table = row.Table, page = content.GetRelativeStartPage();
		const isFirst = row.Index === table.Pages[page].FirstRow && (0 < page || !table.Get_DocumentPrev() || table.Parent.IsFirstElementOnPage(table.GetRelativePage(page), table.GetIndex()));
		if (!row.Get_CompiledPr(false).CantSplit || 1 !== content.Pages.length || isFirst)
			return hasBegun.call(this);
		content.StartFromNewPage(); // it goes on there as a whole
		this.PagesCount = 2;
		return false;
	};
})();
