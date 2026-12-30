// A sum for each part of a list, like one for each town, and one for all of it: rows with SUBTOTAL between the others, in groups that fold. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {CellValueType} = AscCommon, {gc_nMaxCol0: LAST_COLUMN, gc_nMaxRow0: LAST_ROW} = AscCommon;
	const CODES = {"average": 1, "numbers": 2, "count": 3, "most": 4, "least": 5, "product": 6, "spread": 7, "spreadAll": 8, "sum": 9, "variance": 10, "varianceAll": 11};
	const DEEPEST = 7; // so many levels a file can have
	const ONES = /^=?SUBTOTAL\(\s*(\d+)/i;

	const textOf = (sheet, row, column) => sheet.getCell3(row, column).getValueWithFormat();
	const nameOf = (column) => AscCommon.g_oCellAddressUtils.colnumToColstrFromWsView(column + 1);
	const levelOf = (sheet, row) => {
		let level = 0;
		sheet._getRowNoEmpty(row, (found) => { level = found ? found.getOutlineLevel() : 0; });
		return level;
	};

	/** The rows of the list that are sums: there is at least one SUBTOTAL in them, and nothing else but words. @returns {Map<number, number[]>}  row -> its functions */
	function sumsIn(sheet, rows) {
		const found = new Map(), others = new Set();
		sheet.getRange3(rows.r1, rows.c1, rows.r2, rows.c2)._foreachNoEmpty(function (cell, row) {
			if (cell.isNullText())
				return;
			const [, code] = (cell.isFormula() && cell.getValueForEdit().match(ONES)) || [];
			if (code)
				found.set(row, [...(found.get(row) || []), Number(code)]);
			else if (cell.isFormula() || cell.getType() !== CellValueType.String)
				others.add(row);
		});
		others.forEach((row) => found.delete(row));
		return found;
	}
	const keyAt = (sheet, row, column) => String(sheet.getCell3(row, column).getValueWithoutFormat()).toLowerCase();
	/** Rows that belong together: [first, last]. @param isEnd  whether a row is none of them, and ends a part */
	function partsOf(sheet, rows, column, isEnd) {
		const parts = [];
		let key = null;
		for (let row = rows.r1; row <= rows.r2; row++) {
			if (isEnd(row)) {
				key = null;
				continue;
			}
			const now = keyAt(sheet, row, column);
			if (null !== key && key === now)
				parts[parts.length - 1][1] = row;
			else
				parts.push([row, row]);
			key = now;
		}
		return parts;
	}
	/** The rows between the sums that stay. */
	function sectionsOf(rows, isEnd) {
		const sections = [];
		for (let row = rows.r1; row <= rows.r2; row++)
			if (!isEnd(row))
				(row > rows.r1 && !isEnd(row - 1)) ? sections[sections.length - 1][1] = row : sections.push([row, row]);
		return sections;
	}
	const isMerged = (sheet, rows) => {
		const {inner, outer} = sheet.mergeManager.get(rows);
		return inner.concat(outer).some(({bbox}) => bbox.r1 !== bbox.r2);
	};
	const isHidden = (sheet, row) => sheet.getRowHidden(row);
	/** The rows of the list, without the names above them, or {problem} */
	function rowsAt(api, isWide, hasHead) {
		const sheet = api.wbModel.getActiveWs(), found = Daftar["listAt"](api, isWide);
		if (found["problem"])
			return {problem: found["problem"]};
		const {["range"]: range} = found, isHead = undefined === hasHead ? found["hasHead"] : hasHead, rows = new Asc.Range(range.c1, range.r1 + (isHead ? 1 : 0), range.c2, range.r2);
		if (sheet.autoFilters.getTablesIntersectionRange(rows).length)
			return {problem: "table"};
		if (rows.r2 < rows.r1)
			return {problem: "empty"};
		if (isMerged(sheet, rows))
			return {problem: "merged"};
		for (let row = rows.r1; row <= rows.r2; row++)
			if (isHidden(sheet, row) && !levelOf(sheet, row)) // the others are only folded
				return {problem: "hidden"};
		const below = new Asc.Range(0, rows.r1, LAST_COLUMN, LAST_ROW), offset = new AscCommon.CellBase(1, 0);
		if (sheet.checkShiftPivotTable(below, offset) || !sheet.checkShiftArrayFormulas(below, offset))
			return {problem: "inTheWay"};
		return {problem: null, rows};
	}

	/**
	 * All about the list at the chosen cells, as listPlan() gives it, or {problem}. More of it:
	 * numbers: the columns that have numbers. sums: how many rows with sums it has. isBelow: whether they stand below their part.
	 */
	Daftar["sumsPlan"] = function (api, isWide) {
		const plan = Daftar["listPlan"](api, isWide), found = plan["problem"] ? {problem: plan["problem"]} : rowsAt(api, isWide, plan["hasHead"]);
		if (found.problem)
			return {"problem": found.problem};
		const {rows} = found, sheet = api.wbModel.getActiveWs(), sums = sumsIn(sheet, rows), numbers = new Set();
		sheet.getRange3(rows.r1, rows.c1, rows.r2, rows.c2)._foreachNoEmpty(function (cell, row, column) {
			if (!sums.has(row) && !cell.isNullText() && cell.getType() === CellValueType.Number)
				numbers.add(column - rows.c1);
		});
		return Object.assign(plan, {"numbers": [...numbers].sort((a, b) => a - b), "sums": sums.size, "isBelow": !sheet.sheetPr || false !== sheet.sheetPr.SummaryBelow});
	};
	/** Whether the rows with the same in this column stand together already. @param wanted  as makeSums() takes it */
	Daftar["areTogether"] = function (api, wanted, place) {
		const {rows} = rowsAt(api, wanted["isWide"], wanted["hasHead"]), sheet = api.wbModel.getActiveWs(), sums = sumsIn(sheet, rows), column = rows.c1 + place;
		if (wanted["isReplacing"]) {
			const known = new Set();
			let last = null;
			for (let row = rows.r1; row <= rows.r2; row++) {
				if (sums.has(row))
					continue;
				const key = keyAt(sheet, row, column);
				if (key !== last && known.has(key))
					return false;
				known.add(last = key);
			}
			return true;
		}
		return sectionsOf(rows, (row) => sums.has(row)).every(function ([first, last]) {
			const keys = partsOf(sheet, new Asc.Range(rows.c1, first, rows.c2, last), column, () => false).map(([row]) => keyAt(sheet, row, column));
			return new Set(keys).size === keys.length;
		});
	};

	// ---- rows in between ----

	/** What the engine does when somebody inserts or removes rows, without drawing the sheet each time. */
	function moveRows(view, first, last, isInserting) {
		const {model} = view, kind = isInserting ? Asc.c_oAscInsertOptions.InsertRows : Asc.c_oAscDeleteOptions.DeleteRows, count = last - first + 1, place = () => new Asc.Range(0, first, LAST_COLUMN, last);
		const beside = function () {
			view.cellCommentator.updateCommentsDependencies(isInserting, kind, place());
			view.shiftCellWatches(isInserting, kind, place());
			model.shiftDataValidation(isInserting, kind, place(), true);
		};
		if (isInserting) {
			model.insertRowsBefore(first, count);
			beside();
			model.workbook.handleChartsOnMoveRange(new AscCommonExcel.Range(model, first, 0, LAST_ROW, 0), new AscCommonExcel.Range(model, first + count, 0, first + 2 * count, 0), false);
		} else {
			beside();
			model.removeRows(first, last);
		}
		const {objectRender} = view;
		if (objectRender && objectRender.getDrawingObjects().length) {
			view._initCellsArea(AscCommonExcel.recalcType.full);
			objectRender.updateDrawingObject(isInserting, kind, place());
		}
	}
	/** One step, and the sheet is drawn once, at the end. */
	function inOneStep(api, act) {
		const {History} = AscCommon, view = api.wb.getWorksheet(), {model} = view, {bExcludeCollapsed: before} = model, formulas = model.workbook.dependencyFormulas;
		History.Create_NewPoint();
		History.StartTransaction();
		formulas.lockRecal();
		model.bExcludeCollapsed = true; // else the engine says of rows that a group is folded beside them
		try {
			return act(view, model);
		} finally {
			model.bExcludeCollapsed = before;
			formulas.unlockRecal();
			History.EndTransaction();
			view._updateGroups();
			view.changeWorksheet("update", {reinitRanges: true});
		}
	}
	const isBroken = (sheet, row) => Boolean(sheet.rowBreaks && sheet.rowBreaks.getBreaks().some(({id}) => id === row));
	const setBreak = function (sheet, row, isOn) {
		if (row > 0 && isBroken(sheet, row) !== isOn)
			sheet._changeRowColBreaks(isOn ? null : row, isOn ? row : null, null, LAST_COLUMN, true, null, false, true);
	};
	/** All rows are seen, and none is in a group. */
	function withoutGroups(sheet, rows) {
		sheet.getRange3(Math.max(0, rows.r1 - 1), 0, rows.r2 + 1, LAST_COLUMN)._foreachRowNoEmpty(function (row) {
			if (row.getCollapsed())
				sheet.setCollapsedRow(false, row.index);
		});
		open(sheet, rows);
		sheet.setOutlineRow(0, rows.r1, rows.r2);
	}
	/** Rows of folded groups are seen again. */
	function open(sheet, rows) {
		for (let row = rows.r1; row <= rows.r2; row++)
			if (isHidden(sheet, row)) {
				sheet.setRowHidden(false, row, row);
				sheet.setCollapsedRow(false, row);
			}
	}
	/** @returns {Asc.Range} the rows that are left */
	function withoutSums(view, rows) {
		const {model: sheet} = view, gone = [...sumsIn(sheet, rows).keys()].sort((a, b) => b - a);
		if (!gone.length)
			return rows;
		withoutGroups(sheet, rows);
		for (let i = 0; i < gone.length; i++) {
			const last = gone[i];
			while (gone[i + 1] === gone[i] - 1)
				i++;
			[last + 1, gone[i]].forEach((row) => setBreak(sheet, row, false)); // where the app puts one: below the sums of a part, or above them
			moveRows(view, gone[i], last, false);
		}
		return new Asc.Range(rows.c1, rows.r1, rows.c2, rows.r2 - gone.length);
	}

	/** Takes all sums out of the list. */
	Daftar["removeSums"] = function (api, wanted) {
		const {problem, rows} = rowsAt(api, wanted["isWide"], wanted["hasHead"]);
		if (!problem)
			inOneStep(api, (view) => withoutSums(view, rows));
		return problem;
	};

	/**
	 * @param {{isWide, hasHead, by: number, how: string, of: number[], isSorting, isReplacing, isBreaking, isBelow, words: {part, all, empty}}} wanted
	 *   by: the column whose value makes a part. of: those that are summed. words: part has '{name}' in it
	 * @returns {string|null} a problem, as in sumsPlan(), or 'deep'
	 */
	Daftar["makeSums"] = function (api, wanted) {
		const {problem, rows: before} = rowsAt(api, wanted["isWide"], wanted["hasHead"]), {["of"]: summed, ["isBelow"]: isBelow, ["words"]: words} = wanted;
		if (problem)
			return problem;
		const sheet = api.wbModel.getActiveWs(), column = before.c1 + wanted["by"], code = CODES[wanted["how"]], isCount = ["count", "numbers"].includes(wanted["how"]);
		const kept = wanted["isReplacing"] ? new Map() : sumsIn(sheet, before);
		let deepest = 0;
		for (let row = before.r1; row <= before.r2; row++)
			deepest = Math.max(deepest, levelOf(sheet, row));
		if (!wanted["isReplacing"] && deepest + (kept.size ? 1 : 2) > DEEPEST)
			return "deep";
		return inOneStep(api, function (view) {
			let rows = before, sums = kept;
			if (wanted["isReplacing"])
				rows = withoutSums(view, rows);
			else
				open(sheet, rows);
			if (wanted["isSorting"])
				for (const [first, last] of sectionsOf(rows, (row) => sums.has(row)))
					Daftar["sortRows"](api, new Asc.Range(rows.c1, first, rows.c2, last), wanted["by"]);

			// Which rows: each part with its sums below or above it, and beyond them the sums of all.
			const parts = partsOf(sheet, rows, column, (row) => sums.has(row)), labels = parts.map(([row]) => textOf(sheet, row, column) || words["empty"]);
			const labelled = summed.includes(wanted["by"]) ? Array.from({length: rows.c2 - rows.c1 + 1}, (_, i) => i).find((i) => !summed.includes(i)) : wanted["by"];
			const isOuter = (row) => sums.has(row) && !levelOf(sheet, row);
			let end = isBelow ? rows.r2 : rows.r1;
			while (isOuter(end))
				end += isBelow ? -1 : 1;
			const outers = isBelow ? rows.r2 - end : end - rows.r1; // sums of all that are there already
			const hasOuter = Array.from({length: outers}, (_, i) => (isBelow ? end + 1 + i : rows.r1 + i)).some((row) => sums.get(row).length >= summed.length && sums.get(row).every((one) => one === code)
				&& summed.every((i) => ONES.test(sheet.getCell3(row, rows.c1 + i).getValueForEdit())));
			const isNew = !sums.size, levels = parts.map(([row]) => levelOf(sheet, row) + (isNew ? 1 : 0));

			// From below, so that the rows above keep their numbers.
			const looks = parts.map(([row]) => Array.from({length: rows.c2 - rows.c1 + 1}, (_, i) => sheet.getCell3(row, rows.c1 + i).getXfs(false)));
			if (isNew)
				sheet.setGroupRow(false, rows.r1, rows.r2);
			if (isBelow && !hasOuter)
				moveRows(view, end + 1, end + 1, true);
			for (let i = parts.length - 1; i >= 0; i--) {
				const [first, last] = parts[i], at = isBelow ? last + 1 : first;
				sheet.setGroupRow(false, first, last);
				moveRows(view, at, at, true);
				sheet.setOutlineRow(levels[i], at, at);
			}
			if (!isBelow && !hasOuter)
				moveRows(view, end, end, true);

			function write(row, label, from, to, look) {
				const cells = sheet.getRange3(row, rows.c1, row, rows.c2);
				look.forEach((xfs, i) => sheet.getCell3(row, rows.c1 + i).setStyle(xfs));
				cells.setBold(true);
				const name = sheet.getCell3(row, rows.c1 + labelled);
				name.setNumFormat("General");
				name.setValueData(new AscCommonExcel.UndoRedoData_CellValueData(null, new AscCommonExcel.CCellValue({text: label, multiText: null, number: null, type: CellValueType.String})));
				for (const i of summed) {
					const cell = sheet.getCell3(row, rows.c1 + i), letter = nameOf(rows.c1 + i);
					if (isCount)
						cell.setNumFormat("General");
					cell.setValue("=SUBTOTAL(" + code + "," + letter + (from + 1) + ":" + letter + (to + 1) + ")");
				}
			}
			const head = !isBelow && !hasOuter ? 1 : 0, shift = (i) => (isBelow ? i : i + head + 1);
			parts.forEach(function ([first, last], i) {
				const from = first + shift(i), to = last + shift(i), at = isBelow ? to + 1 : from - 1;
				write(at, words["part"].replace("{name}", () => labels[i]), from, to, looks[i]);
				if (wanted["isBreaking"] && i > 0)
					setBreak(sheet, isBelow ? from : at, true);
			});
			if (!hasOuter) {
				const at = isBelow ? end + parts.length + 1 : end;
				sheet.setOutlineRow(0, at, at);
				write(at, words["all"], isBelow ? rows.r1 : at + 1, isBelow ? at - 1 : rows.r2 + parts.length + 1, looks[0]);
			}
			if (isBelow !== (!sheet.sheetPr || false !== sheet.sheetPr.SummaryBelow))
				sheet.setSummaryBelow(isBelow);
			return null;
		});
	};
})();
