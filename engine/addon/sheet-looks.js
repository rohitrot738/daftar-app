// The styles of cells, and tables with a design. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const translated = (word) => AscCommon.translateManager.getValue(word);

	// The engine always writes "Summary" into the row with the totals.
	AscCommonExcel.TableColumn.prototype.generateTotalsRowLabel = function () {
		if (null === this.TotalsRowLabel)
			this.TotalsRowLabel = translated("Total");
	};

	// ---- styles of cells ----

	/** What a style looks like: {name, id, back, colour, bold, italic, underline, lines}. id: Excel's number for its own ones, null for those of the file. */
	function lookOf(style, id) {
		const font = style.getFont(), back = style.getFill().getSolidFill(), border = style.getBorder();
		const line = (one) => one && !one.isEmpty() ? {"width": one.w, "isDouble": Asc.c_oAscBorderStyles.Double === one.s, "colour": Daftar["hexOf"](one.c)} : null;
		return {
			"name": style.Name, "id": id, "back": back ? Daftar["hexOf"](back) : null, "colour": Daftar["hexOf"](style.getFontColor()),
			"bold": Boolean(font.getBold()), "italic": Boolean(font.getItalic()), "underline": Asc.EUnderline.underlineNone !== font.getUnderline(),
			"lines": {"top": line(border.t), "bottom": line(border.b), "left": line(border.l), "right": line(border.r)}
		};
	}
	/** All that the file has, and all that Excel has. A file can give those of Excel another look. */
	Daftar["cellStyles"] = function (api) {
		const {CellStyles} = api.wbModel;
		CellStyles.DefaultStyles.find(({Name}) => "Accent3" === Name).BuiltinId = 37; // the engine has left it out
		return [
			...CellStyles.CustomStyles.filter((style) => null === style.BuiltinId && !style.Hidden).map((style) => lookOf(style, null)),
			...CellStyles.DefaultStyles.filter((style) => !style.Hidden).map((style) => ({...lookOf(CellStyles.getCustomStyleByBuiltinId(style.BuiltinId) || style, style.BuiltinId), "name": style.Name}))
		];
	};

	// ---- designs of tables ----

	/** The names of all designs, those of the file first. */
	Daftar["sheetTableStyles"] = function (api) {
		const {CustomStyles, DefaultStyles} = api.wbModel.TableStyles, forTables = (styles) => Object.keys(styles).filter((name) => styles[name].table);
		return [...forTables(CustomStyles), ...forTables(DefaultStyles)];
	};
	/** The address of a little picture of one of them, as the table at the chosen cell would look. */
	Daftar["sheetTablePicture"] = function (api, name) {
		const {CustomStyles, DefaultStyles} = api.wbModel.TableStyles, table = tableAt(api), look = new AscCommonExcel.TableStyleInfo(), old = table && table.TableStyleInfo;
		look.ShowRowStripes = old ? old.ShowRowStripes : true;
		look.ShowColumnStripes = Boolean(old && old.ShowColumnStripes);
		look.ShowFirstColumn = Boolean(old && old.ShowFirstColumn);
		look.ShowLastColumn = Boolean(old && old.ShowLastColumn);
		look.HeaderRowCount = !table || table.isHeaderRow();
		look.TotalsRowCount = Boolean(table && table.isTotalsRow());
		const canvas = document.createElement("canvas"), sharp = (size) => AscCommon.AscBrowser.convertToRetinaValue(size, true);
		canvas.width = sharp(72);
		canvas.height = sharp(52);
		const context = new Asc.DrawingContext({canvas: canvas, units: 0, fmgrGraphics: api.wb.fmgrGraphics, font: api.wb.m_oFont});
		api.wb._drawTableStyle(context, CustomStyles[name] || DefaultStyles[name], look, null, {w: canvas.width, h: canvas.height, row: 5, col: 5});
		return canvas.toDataURL();
	};

	// ---- the table at the chosen cell ----

	const sheetOf = (api) => api.wbModel.getActiveWs();
	function tableAt(api) {
		const found = sheetOf(api).autoFilters.getTableByActiveCell();
		return found && found.table;
	}
	/** The cell with the total of the chosen column. */
	function totalCell(api, table) {
		const {col} = sheetOf(api).selectionRange.activeCell, {r2} = table.Ref;
		return new Asc.Range(col, r2, col, r2);
	}
	/** All about it, or null. count: the number of the SUBTOTAL in the chosen column, 0 for none, null when there is something else. */
	Daftar["sheetTable"] = function (api) {
		const table = tableAt(api);
		if (!table)
			return null;
		const {TableStyleInfo: look, Ref} = table, {selectionRange} = sheetOf(api), chosen = selectionRange.getLast(), data = table.getRangeWithoutHeaderFooter();
		const isInside = selectionRange.isSingleRange() && Ref.containsRange(chosen), isInData = isInside && chosen.r1 >= data.r1 && chosen.r2 <= data.r2;
		let count = 0;
		if (table.isTotalsRow()) {
			const cell = sheetOf(api).getCell3(Ref.r2, selectionRange.activeCell.col), formula = cell.isFormula() ? cell.getFormula() : cell.getValue();
			const [, number] = formula.match(/^SUBTOTAL\((1[01]\d)\D/) || [];
			count = number ? Number(number) : formula ? null : 0;
		}
		return {
			"name": table.DisplayName, "cells": Ref.getName(), "design": look && look.Name || null,
			"head": table.isHeaderRow(), "total": Boolean(table.isTotalsRow()), "filter": true === table.isShowButton(),
			"rows": Boolean(look && look.ShowRowStripes), "columns": Boolean(look && look.ShowColumnStripes), "first": Boolean(look && look.ShowFirstColumn), "last": Boolean(look && look.ShowLastColumn),
			"count": count, "title": table.altText || "", "words": table.altTextSummary || "",
			"mayAddAbove": isInside && chosen.r1 >= data.r1, "mayAddBelow": isInside && chosen.r2 <= data.r2, "mayAddColumn": isInside, "mayDeleteRow": isInData && data.r1 < data.r2
		};
	};
	/**
	 * Puts a row or a column beside the chosen cells and goes there.
	 * @param {"above"|"below"|"left"|"right"} side
	 */
	Daftar["addToTable"] = function (api, side) {
		const table = tableAt(api), view = api.wb.getWorksheet(), name = table.DisplayName, before = table.Ref.clone(), options = Asc.c_oAscInsertOptions;
		const {activeCell: {row, col}} = view.model.selectionRange, {r2, c2} = view.model.selectionRange.getLast(), {History} = AscCommon;
		const isRow = "above" === side || "below" === side, isBefore = "above" === side || "left" === side;
		const isAtEnd = !isBefore && (isRow ? r2 === table.getRangeWithoutHeaderFooter().r2 : c2 === before.c2);
		History.Create_NewPoint();
		History.StartTransaction();
		// The engine only knows what is before the chosen cells, or the end of the table.
		if (isAtEnd)
			api.asc_insertCellsInTable(name, isRow ? options.InsertTableRowBelow : options.InsertTableColRight);
		if (!isBefore)
			view.setSelection(isRow ? new Asc.Range(col, r2 + 1, col, r2 + 1) : new Asc.Range(c2 + 1, row, c2 + 1, row));
		if (!isAtEnd)
			api.asc_insertCellsInTable(name, isRow ? options.InsertTableRowAbove : options.InsertTableColLeft);
		// Before its first column or row it moves the table and leaves the new cells out of it.
		if (table.Ref.c1 > before.c1 || table.Ref.r1 > before.r1)
			view.af_changeTableRange(name, new Asc.Range(before.c1, before.r1, table.Ref.c2, table.Ref.r2));
		History.EndTransaction();
	};
	/** What stands below the chosen column in the row with the totals. @param {number} number  of SUBTOTAL, 0 for nothing */
	Daftar["setTotal"] = function (api, number) {
		const KINDS = Asc.ETotalsRowFunction, kinds = {101: KINDS.totalrowfunctionAverage, 103: KINDS.totalrowfunctionCount, 104: KINDS.totalrowfunctionMax, 105: KINDS.totalrowfunctionMin, 107: KINDS.totalrowfunctionStdDev, 109: KINDS.totalrowfunctionSum, 110: KINDS.totalrowfunctionVar};
		const table = tableAt(api), range = totalCell(api, table), {autoFilters} = sheetOf(api);
		const column = table.TableColumns[range.c1 - table.Ref.c1].Name.replace(/['\[\]#]/g, "'$&");
		const formula = "SUBTOTAL(" + number + AscCommon.FormulaSeparators.functionArgumentSeparator + table.DisplayName + "[" + column + "])";
		Daftar["changeCells"](api, range, function () {
			sheetOf(api).getRange3(range.r1, range.c1, range.r2, range.c2).setValue(number ? "=" + formula : "");
			autoFilters._changeTotalsRowData(table, range, !number ? {val: ""} : kinds[number] ? {totalFunction: kinds[number]} : {formula: formula});
		});
	};
})();
