// Rows and columns in groups that fold. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {WorksheetView} = AscCommonExcel, {gc_nMaxRow0, gc_nMaxCol0} = AscCommon;
	const DEEPEST = 7; // so many levels a file can have
	const FINGER = 28; // px: so far from its middle a button is still meant

	const viewOf = (api) => api.wb.getWorksheet();
	const isBelow = (sheet) => !sheet.sheetPr || false !== sheet.sheetPr.SummaryBelow;
	const isRight = (sheet) => !sheet.sheetPr || false !== sheet.sheetPr.SummaryRight;

	/** All groups of rows or columns: {level, start, end, sum, isFolded}. sum: the line beside it that has its button. */
	function groupsOf(view, isRows) {
		const {groupArr} = (isRows ? view.arrRowGroups : view.arrColGroups) || {}, isAfter = isRows ? isBelow(view.model) : isRight(view.model), result = [];
		(groupArr || []).forEach((groups, level) => (groups || []).forEach(function ({start, end}) {
			const sum = isAfter ? end + 1 : start - 1;
			result.push({level, start, end, sum, isFolded: sum >= 0 && Boolean(view._getGroupCollapsed(sum, !isRows) && view._getHidden(start, !isRows) && view._getHidden(end, !isRows))});
		}));
		return result;
	}
	/** The chosen rows or columns as pieces that do not touch each other: [[first, last]] */
	function chosenLines(view, isRows) {
		const pieces = view.model.selectionRange.ranges.map(({r1, r2, c1, c2}) => (isRows ? [r1, r2] : [c1, c2])).sort((a, b) => a[0] - b[0]), result = [];
		for (const [first, last] of pieces) {
			const before = result[result.length - 1];
			if (before && first <= before[1] + 1)
				before[1] = Math.max(before[1], last);
			else
				result.push([first, last]);
		}
		return result;
	}
	const meets = (lines, first, last) => lines.some(([from, to]) => from <= last && to >= first);
	/** The groups that one touch folds or opens: of those around the chosen lines the innermost ones that are open, or the outermost ones that are folded. */
	function meant(view, isRows, isFolding) {
		const lines = chosenLines(view, isRows), isSeen = (line) => !view._getHidden(line, !isRows);
		const found = groupsOf(view, isRows).filter(({start, end, sum, isFolded}) => sum >= 0 && isFolded !== isFolding && meets(lines, Math.min(start, sum), Math.max(end, sum))
			&& (!isFolding || isSeen(start) || isSeen(end)));
		const levels = found.map(({level}) => level), level = isFolding ? Math.max(...levels) : Math.min(...levels);
		return found.filter((group) => group.level === level);
	}

	function inOneStep(action) {
		const {History} = AscCommon;
		History.Create_NewPoint();
		History.StartTransaction();
		try {
			action();
		} finally {
			History.EndTransaction();
		}
	}
	/** Changes levels and what is hidden, and shows it. */
	function change(view, isRows, act) {
		const {model} = view, before = model.bExcludeCollapsed;
		inOneStep(function () {
			model.bExcludeCollapsed = true; // else the engine says of the line behind them that a group is folded there
			try {
				act(model);
			} finally {
				model.bExcludeCollapsed = before;
			}
		});
		view._updateAfterChangeGroup(isRows || undefined, !isRows || undefined, true);
	}
	const show = (model, isRows, {start, end, sum}) => {
		isRows ? model.setRowHidden(false, start, end) : model.setColHidden(false, start, end);
		isRows ? model.setCollapsedRow(false, sum) : model.setCollapsedCol(false, sum);
	};

	const nameOf = (isRows, line) => (isRows ? String(line + 1) : AscCommon.g_oCellAddressUtils.colnumToColstrFromWsView(line + 1));
	function aboutLines(view, isRows) {
		const lines = chosenLines(view, isRows), groups = groupsOf(view, isRows), most = isRows ? gc_nMaxRow0 : gc_nMaxCol0;
		const deepest = Math.max(0, ...groups.map(({level}) => level)), first = Math.min(deepest + 1, ...groups.filter(({isFolded}) => isFolded).map(({level}) => level));
		return {
			"lines": lines.map(([first, last]) => [nameOf(isRows, first), nameOf(isRows, last)]), "depth": deepest,
			"shown": groups.every(({level, isFolded}) => level !== first || isFolded) ? first : null,
			"isAll": lines.some(([first, last]) => 0 === first && last >= most),
			"isDeepest": groups.some(({level, start, end}) => DEEPEST === level && meets(lines, start, end)),
			"canUngroup": groups.some(({start, end}) => meets(lines, start, end)), "canFold": meant(view, isRows, true).length > 0, "canOpen": meant(view, isRows, false).length > 0
		};
	}
	/** @returns {{rows, columns, isBelow, isRight}}  rows and columns: {lines: [[first, last]] by name, depth: how many levels the sheet has, shown: down to which one they are open, or null, isAll, isDeepest, canUngroup, canFold, canOpen} */
	Daftar["groupsHere"] = function (api) {
		const view = viewOf(api);
		return {"rows": aboutLines(view, true), "columns": aboutLines(view, false), "isBelow": isBelow(view.model), "isRight": isRight(view.model)};
	};
	/** The chosen rows or columns go one level deeper, or one level up. Those that are folded are seen again when their group goes. */
	Daftar["groupLines"] = function (api, isRows, isUngrouping) {
		const view = viewOf(api), lines = chosenLines(view, isRows), folded = isUngrouping ? groupsOf(view, isRows).filter(({start, end, isFolded}) => isFolded && meets(lines, start, end)) : [];
		change(view, isRows, function (model) {
			folded.forEach((group) => show(model, isRows, group));
			lines.forEach(([first, last]) => (isRows ? model.setGroupRow(isUngrouping, first, last) : model.setGroupCol(isUngrouping, first, last)));
		});
	};
	Daftar["foldLines"] = function (api, isRows, isFolding) {
		const view = viewOf(api), groups = meant(view, isRows, isFolding);
		inOneStep(() => groups.forEach((group) => view._tryChangeGroup(group, group.isFolded, group.level, !isRows)));
	};
	/** Folds all groups from this level on, and opens those above it. */
	Daftar["showLevel"] = (api, isRows, level) => viewOf(api).hideGroupLevel(level, !isRows);
	Daftar["clearGroups"] = function (api) {
		const view = viewOf(api);
		inOneStep(() => [true, false].forEach(function (isRows) {
			const groups = groupsOf(view, isRows);
			change(view, isRows, (model) => groups.forEach(function (group) {
				if (group.isFolded)
					show(model, isRows, group);
				if (1 === group.level)
					isRows ? model.setOutlineRow(0, group.start, group.end) : model.setOutlineCol(0, group.start, group.end);
			}));
		}));
	};
	/** Whether the sums stand behind their group: below the rows, or right of the columns. */
	Daftar["setSumsPlace"] = (api, isRows, isAfter) => api.asc_setGroupSummary(isAfter, !isRows);

	// ---- in the file ----

	/** A sheet says how deep its groups go, else Excel has no buttons for them at its edge. The engine writes what it has read once. */
	function tellLevels(sheet) {
		let rows = 0;
		sheet.getRange3(0, 0, gc_nMaxRow0, 0)._foreachRowNoEmpty((row) => { rows = Math.max(rows, row.getOutlineLevel()); });
		const about = sheet.oSheetFormatPr;
		if (rows || about.oAllRow)
			sheet.getAllRow().setOutlineLevel(rows, false, true);
		about.nOutlineLevelCol = sheet.aCols.reduce((most, column) => Math.max(most, column ? column.getOutlineLevel() : 0), 0);
	}
	const getFile = Asc.spreadsheet_api.prototype.asc_nativeGetFileData;
	Asc.spreadsheet_api.prototype["asc_nativeGetFileData"] = Asc.spreadsheet_api.prototype.asc_nativeGetFileData = function () {
		this.wbModel.aWorksheets.forEach(tellLevels);
		return getFile.apply(this, arguments);
	};

	// ---- a finger on the margin ----

	const middle = ({x, y, w, h}) => [x + w / 2, y + h / 2];
	/** The button that a finger means: they are smaller than it. */
	function buttonFor(view, x, y, target) {
		const isRows = AscCommonExcel.c_oTargetType.GroupRow === target.target, reach = AscCommon.AscBrowser.convertToRetinaValue(FINGER, true);
		const {groupArr} = (isRows ? view.arrRowGroups : view.arrColGroups) || {};
		if (!groupArr || view.getRightToLeft())
			return null;
		let found = null;
		const offer = function (place, line) {
			const far = Math.hypot(place[0] - x, place[1] - y);
			if (far <= reach && (!found || far < found.far))
				found = {far, place, line};
		};
		if ((isRows ? target.row : target.col) < 0)
			for (let i = 0; i <= groupArr.length; i++)
				offer(middle(view.getGroupDataMenuButPos(i, !isRows)), -1);
		else {
			const frozen = view.topLeftFrozenCell, sizeOf = (line) => (isRows ? view._getRowTop(line) : view._getColLeft(line));
			const offset = (isRows ? view._getOffsetY() : view._getOffsetX()) - (frozen ? sizeOf(isRows ? frozen.getRow0() : frozen.getCol0()) - sizeOf(0) : 0);
			for (const {level, sum} of groupsOf(view, isRows)) {
				if (sum < 0 || view._getHidden(sum, !isRows))
					continue;
				const [left, top] = middle(view._getGroupDataButtonPos(sum, level, !isRows));
				offer(isRows ? [left, top - offset] : [left - offset, top], sum);
			}
		}
		return found;
	}
	const {groupRowClick} = WorksheetView.prototype;
	WorksheetView.prototype.groupRowClick = function (x, y, target, type) {
		const found = target && buttonFor(this, x, y, target);
		if (!found)
			return groupRowClick.call(this, x, y, target, type);
		const isRows = AscCommonExcel.c_oTargetType.GroupRow === target.target;
		return groupRowClick.call(this, ...found.place, Object.assign({}, target, isRows ? {row: found.line} : {col: found.line}), type);
	};
})();
