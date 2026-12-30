// Rows in order, rows that are there twice, one column that becomes several, rows from another file. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {c_oAscSortOptions: SORT, c_oAscSelectionSortExpand: EXPAND, ESortBy: SORTED_BY} = Asc;
	const BY = [["value", SORT.ByValue, SORTED_BY.sortbyValue], ["fill", SORT.ByColorFill, SORTED_BY.sortbyCellColor], ["letters", SORT.ByColorFont, SORTED_BY.sortbyFontColor]];
	const MOST = 500, LOOKED_AT = 1000; // so many columns have a name on the page, and so many rows are looked at to find out what the first one is

	const sheetOf = (api) => api.wbModel.getActiveWs();
	const isFilled = (range) => !range.isNullText();
	const textAt = (sheet, row, column) => sheet.getCell3(row, column).getValueWithFormat();
	const below = (range, hasHead) => new Asc.Range(range.c1, range.r1 + (hasHead ? 1 : 0), range.c2, range.r2);

	/** What act() does with these cells as the chosen ones. The person sees nothing of that. */
	function withCells(api, range, act) {
		const {History} = AscCommon, view = api.wb.getWorksheet(), sheet = view.model, before = sheet.selectionRange, chosen = before.clone();
		History.Create_NewPoint();
		History.StartTransaction();
		chosen.ranges = [range.clone()];
		chosen.activeCellId = 0;
		chosen.activeCell = new AscCommon.CellBase(range.r1, range.c1);
		sheet.selectionRange = chosen;
		try {
			return act(view);
		} finally {
			view.cleanSelection();
			sheet.selectionRange = before;
			view._drawSelection();
			History.EndTransaction();
		}
	}

	// ---- the list at the chosen cells ----

	/** Whether the first row looks like the names of the columns. @param last  how these cells were put in order the last time */
	function hasNames(sheet, range, last) {
		if (range.r1 === range.r2)
			return false;
		if (last && last.Ref && last.Ref.isEqual(range))
			return false;
		if (last && last.Ref && last.Ref.isEqual(below(range, true)))
			return true;
		if (AscCommonExcel.ignoreFirstRowSort(sheet, range))
			return true;
		const isSpecial = (cell, other) => (cell.getFont().getBold() && !other.getFont().getBold()) || (cell.getFillColor() && !other.getFillColor());
		let count = 0;
		for (let column = range.c1; column <= Math.min(range.c2, range.c1 + MOST); column++) {
			const cell = sheet.getCell3(range.r1, column);
			if (!isFilled(cell))
				continue;
			if (!isSpecial(cell, sheet.getCell3(range.r1 + 1, column)))
				return false;
			count++;
		}
		return count > 0;
	}
	/** Every column begins with a text that is not in it again, while others are: a guess, for somebody who sees it and can say otherwise. */
	function seemsNamed(sheet, range) {
		let isAnyTwice = false;
		if (range.c1 === range.c2)
			return false;
		for (let column = range.c1; column <= Math.min(range.c2, range.c1 + MOST); column++) {
			const first = sheet.getCell3(range.r1, column), found = new Set();
			if (!isFilled(first) || first.getType() !== AscCommon.CellValueType.String)
				return false;
			const name = first.getValue().toLowerCase();
			for (let row = range.r1 + 1; row <= Math.min(range.r2, range.r1 + LOOKED_AT); row++) {
				const text = sheet.getCell3(row, column).getValue().toLowerCase();
				if (text === name)
					return false;
				isAnyTwice = isAnyTwice || ("" !== text && found.has(text));
				found.add(text);
			}
		}
		return isAnyTwice;
	}

	/**
	 * The cells that are meant by the chosen ones.
	 * @param {boolean} isWide  with those beside them, where that is a question
	 * @returns {{problem: string} | {range, hasHead, isHeadFixed, asks, last}}  range: with the row of names. isHeadFixed: there is no other way.
	 *   asks: one row or column is chosen, and it has others beside it. last: how these cells were put in order the last time, or null
	 */
	function listAt(api, isWide) {
		const sheet = sheetOf(api), filters = sheet.autoFilters, chosen = Daftar["filledPart"](sheet, sheet.selectionRange.getLast()), list = sheet.AutoFilter && sheet.AutoFilter.Ref ? sheet.AutoFilter : null;
		if (sheet.selectionRange.ranges.length > 1)
			return {problem: "several"};
		if (sheet.inPivotTable(chosen))
			return {problem: "pivot"};
		const tables = filters.getTablesIntersectionRange(chosen) || [];
		if (tables.length > 1 || (tables.length && !tables[0].Ref.containsRange(chosen)))
			return {problem: "tables"};
		const part = tables[0] || (list && (list.Ref.isEqual(chosen) || (chosen.isOneCell() && list.Ref.containsRange(chosen))) ? list : null);
		if (part) {
			const rows = part.getRangeWithoutHeaderFooter(), hasHead = part.Ref.r1 < rows.r1;
			return {range: new Asc.Range(rows.c1, hasHead ? part.Ref.r1 : rows.r1, rows.c2, rows.r2), hasHead, isHeadFixed: true, asks: false, last: part.SortState || null};
		}
		const way = api.asc_sortCellsRangeExpand(), asks = way === EXPAND.showExpandMessage;
		let range = way === EXPAND.expandAndNotShowMessage || (asks && isWide) ? filters.expandRange(filters.cutRangeByDefinedCells(chosen), true) : chosen;
		range = filters.cutRangeByDefinedCells(range);
		if (range !== chosen && (way === EXPAND.expandAndNotShowMessage || (asks && isWide)))
			range = filters.checkExpandRangeForSort(range);
		if (filters._isEmptyRange(range, 0))
			return {problem: "empty"};
		const isOfFilter = Boolean(list) && list.Ref.r1 === range.r1 && Boolean(list.Ref.intersection(range)), isOne = range.r1 === range.r2;
		return {range, hasHead: isOfFilter || hasNames(sheet, range, sheet.sortState), isHeadFixed: isOfFilter || isOne, asks, last: sheet.sortState || null};
	}

	Daftar["listAt"] = function (api, isWide) {
		const {problem, range, hasHead} = listAt(api, isWide);
		return {"problem": problem || null, "range": range, "hasHead": hasHead};
	};

	/** The levels of an order that the sheet remembers, as far as it is about these rows. */
	function levelsOf(last, rows) {
		const {Ref: ref, ColumnSort: isAcross} = last;
		if (!ref || ref.c1 !== rows.c1 || ref.c2 !== rows.c2 || ref.r1 !== rows.r1)
			return [];
		return (last.SortConditions || []).filter((level) => level.Ref && rows.intersection(level.Ref)).flatMap(function (level) {
			const by = BY.find(([, , kind]) => kind === (level.ConditionSortBy || SORTED_BY.sortbyValue)), {dxf: look} = level;
			if (!by)
				return []; // by a symbol
			const fill = "fill" === by[0] && look && look.fill ? look.fill.bg() : null, letters = "letters" === by[0] && look && look.font ? look.font.getColor() : null, colour = fill || letters;
			return [{"place": isAcross ? level.Ref.r1 - rows.r1 : level.Ref.c1 - rows.c1, "by": by[0], "isDown": Boolean(level.ConditionDescending), "hex": colour ? Daftar["hexOf"](colour) : null}];
		});
	}

	/**
	 * All about the list at the chosen cells, or {problem}: 'several', 'pivot', 'tables' or 'empty'.
	 * names: what stands in its first row. columns, rows: what the sheet calls them, the first row being the one of the names.
	 * levels: {place, by: 'value'|'fill'|'letters', isDown, hex}: the first column that counts, the next one for those that are the same in it, and so on.
	 */
	Daftar["listPlan"] = function (api, isWide) {
		const sheet = sheetOf(api), found = listAt(api, isWide);
		if (found.problem)
			return {"problem": found.problem};
		const {range, last, isHeadFixed, asks} = found, hasHead = found.hasHead || (!isHeadFixed && seemsNamed(sheet, range)), rows = below(range, hasHead);
		const isKnown = Boolean(last && last.Ref) && levelsOf(last, rows).length > 0, active = sheet.selectionRange.activeCell;
		const columns = Array.from({length: Math.min(range.c2 - range.c1 + 1, MOST)}, (_, i) => range.c1 + i);
		return {
			"problem": null, "cells": range.getName(), "asks": asks, "isWide": Boolean(asks && isWide), "hasHead": hasHead, "isHeadFixed": isHeadFixed,
			"isAcross": isKnown && Boolean(last.ColumnSort), "isAcrossFixed": isHeadFixed && range.r1 !== range.r2, "isCase": isKnown && Boolean(last.CaseSensitive),
			"names": columns.map((column) => textAt(sheet, range.r1, column)), "columns": columns.map((column) => AscCommon.g_oCellAddressUtils.colnumToColstrFromWsView(column + 1)),
			"rows": Array.from({length: Math.min(range.r2 - range.r1 + 1, MOST)}, (_, i) => String(range.r1 + i + 1)),
			"levels": isKnown ? levelsOf(last, rows) : [{"place": active.col >= range.c1 && active.col <= range.c2 ? active.col - range.c1 : 0, "by": "value", "isDown": false, "hex": null}]
		};
	};
	/** The colours in one column of it, or in one row: {fill, letters}, each a list of colours like 'FF0000'. null: none. @param wanted  as sort() takes it */
	Daftar["coloursIn"] = function (api, wanted, place) {
		const rows = below(listAt(api, wanted["isWide"]).range, wanted["hasHead"] && !wanted["isAcross"]), isAcross = wanted["isAcross"];
		const line = isAcross ? new Asc.Range(rows.c1, rows.r1 + place, rows.c2, rows.r1 + place) : new Asc.Range(rows.c1 + place, rows.r1, rows.c1 + place, rows.r2);
		const {colors, fontColors} = sheetOf(api).getRowColColors(line, isAcross, true);
		const hexOf = (colour) => (colour ? [colour.asc_getR(), colour.asc_getG(), colour.asc_getB()].map((part) => ("0" + part.toString(16)).slice(-2)).join("").toUpperCase() : null);
		return {"fill": colors.map(hexOf), "letters": fontColors.map(hexOf)};
	};

	// ---- in order ----

	// The engine keeps the wish that capital letters count, but it does not follow it.
	const {_getSortElems: collect} = AscCommonExcel.Range.prototype;
	AscCommonExcel.Range.prototype._getSortElems = function (bbox, start, way, colour, isAcross, order) {
		if (!order || !order.CaseSensitive)
			return collect.apply(this, arguments);
		const cell = AscCommonExcel.Cell.prototype, {getValueWithoutFormat: valueOf} = cell;
		cell.getValueWithoutFormat = function () {
			const text = valueOf.call(this);
			return "" === text || !isNaN(text) ? text : Object.assign(new String(text), {toUpperCase: () => text}); // the engine compares the capital letters of all texts
		};
		try {
			return collect.apply(this, arguments);
		} finally {
			cell.getValueWithoutFormat = valueOf;
		}
	};

	/** @param {{isWide, hasHead, isAcross, isCase, levels}} wanted  see listPlan() */
	Daftar["sort"] = function (api, wanted) {
		const {range} = listAt(api, wanted["isWide"]);
		sortCells(api, below(range, wanted["hasHead"] && !wanted["isAcross"]), wanted);
	};
	/** These rows by one of their columns. */
	Daftar["sortRows"] = (api, rows, place) => sortCells(api, rows, {"hasHead": false, "isAcross": false, "isCase": false, "levels": [{"place": place, "by": "value", "isDown": false, "hex": null}]});
	function sortCells(api, cells, wanted) {
		const isAcross = wanted["isAcross"], hasHead = wanted["hasHead"] && !isAcross;
		withCells(api, cells, function (view) {
			const props = new Asc.CSortProperties(view);
			props.asc_setColumnSort(!isAcross);
			props.asc_setCaseSensitive(wanted["isCase"]);
			props.asc_setHasHeaders(hasHead);
			props.asc_setLevels(wanted["levels"].map(function (level) {
				const one = new Asc.CSortPropertiesLevel(), hex = level["hex"];
				one.asc_setIndex(level["place"]);
				one.asc_setSortBy(BY.find(([by]) => by === level["by"])[1]);
				one.asc_setDescending(level["isDown"] ? SORT.Descending : SORT.Ascending);
				one.asc_setColor(hex ? new Asc.asc_CColor(...hex.match(/../g).map((part) => parseInt(part, 16))) : null);
				return one;
			}));
			api.asc_setSortProps(props);
		});
	}
	/** By the column of the chosen cell. @param {boolean} [isWide]  undefined: not known yet. @returns {string|null} 'ask': whether others go along; or as `problem` in listPlan() */
	Daftar["sortQuickly"] = function (api, isDown, isWide) {
		const sheet = sheetOf(api), found = listAt(api, isWide), {col} = sheet.selectionRange.activeCell;
		if ("pivot" === found.problem) {
			api.asc_sortColFilter(isDown ? SORT.Descending : SORT.Ascending, "", undefined, undefined, true);
			return null;
		}
		if (found.problem)
			return found.problem;
		if (found.asks && isWide === undefined)
			return "ask";
		Daftar["sort"](api, {"isWide": isWide, "hasHead": found.hasHead, "isAcross": false, "isCase": false, "levels": [{"place": Math.max(0, col - found.range.c1), "by": "value", "isDown": isDown, "hex": null}]});
		return null;
	};

	// ---- doubles ----

	/**
	 * @param {{isWide, hasHead, columns: number[]}} wanted  columns: those that have to be the same
	 * @returns {{gone: number, left: number}|null}  null: it was not possible, and asc_onError has told why
	 */
	Daftar["removeDoubles"] = function (api, wanted) {
		const {RemoveDuplicates: DONE} = Asc.c_oAscError.ID, {handlers} = api, rows = below(listAt(api, wanted["isWide"]).range, wanted["hasHead"]), columns = wanted["columns"], first = rows.c1 + columns[0];
		const cells = AscCommonExcel.Range.prototype, {getValueWithFormat: shown} = cells, {trigger} = handlers;
		let isDone = false;
		return withCells(api, rows, function (view) {
			const props = new Asc.CRemoveDuplicatesProps(view);
			props.selection = props._newSelection = rows.clone();
			props.asc_getColumnList();
			props.columnList = Array.from({length: rows.c2 - rows.c1 + 1}, function (_, i) {
				const column = new AscCommonExcel.AutoFiltersOptionsElements();
				column.asc_setVisible(columns.includes(i));
				return column;
			});
			// The engine puts the rows together that have the same in the first of these columns, and compares each with all of the others then. With everything in
			// that one text there are no others, and capital letters are the same as small ones, as in Excel.
			cells.getValueWithFormat = function () {
				const {r1: row, c1: column} = this.bbox;
				return column === first ? "=" + columns.map((i) => shown.call(view.model.getCell3(row, rows.c1 + i)).toLowerCase()).join("\u0000") : "";
			};
			handlers.trigger = function (event, code) { // it tells of its success as if that were an error
				if ("asc_onError" !== event || code !== DONE)
					return trigger.apply(handlers, arguments);
				isDone = true;
			};
			try {
				api.asc_setRemoveDuplicates(props);
			} finally {
				cells.getValueWithFormat = shown;
				delete handlers.trigger;
			}
			return isDone ? {"gone": props.asc_getDuplicateValues() || 0, "left": rows.r2 - rows.r1 + 1 - (props.asc_getDuplicateValues() || 0)} : null;
		});
	};

	// ---- cells that come from texts ----

	/** The texts of the chosen column, as they are shown. @returns {{cell: string, texts: string[]}|null}  cell: the first one. null: several columns are chosen */
	Daftar["columnTexts"] = function (api) {
		const sheet = sheetOf(api), {ranges} = sheet.selectionRange, chosen = ranges[0].clone(true);
		if (ranges.length > 1 || chosen.c1 !== chosen.c2)
			return null;
		const {r1, r2, c1} = sheet.autoFilters.cutRangeByDefinedCells(chosen);
		return {"cell": new Asc.Range(c1, r1, c1, r1).getName(), "texts": Array.from({length: r2 - r1 + 1}, (_, i) => textAt(sheet, r1 + i, c1))};
	};

	/** The place for so many rows and columns that begins at a cell, or null. */
	function placeFor(cell, rows, columns) {
		const start = AscCommonExcel.g_oRangeCache.getAscRange(cell.trim().toUpperCase());
		return start ? new Asc.Range(start.c1, start.r1, start.c1 + columns - 1, start.r1 + rows - 1) : null;
	}
	/**
	 * What is in the way of rows that begin at this cell.
	 * @param {string|null} own  the first cell of the column that they are made of
	 * @returns {string|null}  'cell': there is no such one, 'large': the sheet ends before, 'merged', 'array', 'pivot'. 'full': something else is there, which may go
	 */
	Daftar["inTheWay"] = function (api, cell, rows, columns, own) {
		const sheet = sheetOf(api), view = api.wb.getWorksheet(), to = placeFor(cell, rows, columns), from = own ? placeFor(own, rows, 1) : null, merged = to && sheet.mergeManager.get(to);
		if (!to)
			return "cell";
		if (to.r2 > AscCommon.gc_nMaxRow0 || to.c2 > AscCommon.gc_nMaxCol0)
			return "large";
		if (merged.inner.length || merged.outer.length)
			return "merged";
		if (view.intersectionFormulaArray(to))
			return "array";
		if (sheet.inPivotTable(to))
			return "pivot";
		let isFull = false;
		sheet.getRange3(to.r1, to.c1, to.r2, to.c2)._foreachNoEmpty(function (one, row, column) {
			isFull = isFull || (!one.isNullText() && !(from && from.contains(column, row)));
		});
		return isFull ? "full" : null;
	};

	function put(cell, value) {
		if (undefined === value || "" === value) {
			if (isFilled(cell))
				cell.cleanText();
			return;
		}
		if ("string" === typeof value && !/^['=]/.test(value)) {
			cell.setValue(value);
			return;
		}
		const {["day"]: day} = value, text = "string" === typeof value ? value : value["text"], isText = text !== undefined, code = day ? 14 : value["code"], content = new AscCommonExcel.CCellValue();
		if (isText)
			content.text = text;
		else
			content.number = day ? Daftar["dayNumber"](null, day) : value["value"];
		content.type = isText ? AscCommon.CellValueType.String : AscCommon.CellValueType.Number;
		if (code !== undefined && 0 !== code)
			cell.setNumFormat("number" === typeof code ? AscCommonExcel.aStandartNumFormats[code] : code);
		cell.setValueData(new AscCommonExcel.UndoRedoData_CellValueData(null, content));
	}
	/**
	 * Puts rows into the sheet, beginning at a cell. The empty ones become empty.
	 * @param {(string|{text: string, code: string}|{value: number, code: string|number}|{day: string})[][]} rows  a string: as if somebody typed it, but never a formula. text: nothing
	 *   but a text. code: how it is shown. day: like '2026-01-05'
	 */
	Daftar["putRows"] = function (api, cell, rows) {
		const sheet = sheetOf(api), columns = Math.max(...rows.map(({length}) => length)), to = placeFor(cell, rows.length, columns);
		Daftar["changeCells"](api, to, function () {
			rows.forEach(function (row, i) {
				for (let j = 0; j < columns; j++)
					put(sheet.getCell3(to.r1 + i, to.c1 + j), row[j]);
			});
		});
	};
	/** How a number is shown. @param {string|number} code  as in putRows() */
	Daftar["shownNumber"] = (value, code) => AscCommon.oNumFormatCache.get(("number" === typeof code ? AscCommonExcel.aStandartNumFormats[code] : code) || "General").formatToChart(value);
})();
