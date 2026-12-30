// Formulas: what comes of one before it is in a cell, names for cells, watched cells, and when all of it is calculated.
// Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {parserHelp} = AscCommon;

	const activeSheet = (api) => api.wbModel.getActiveWs();
	const activeCell = (api) => activeSheet(api).selectionRange.activeCell;
	/** Several changes that are taken back as one. */
	function inOneStep(act) {
		AscCommon.History.Create_NewPoint();
		AscCommon.History.StartTransaction();
		try {
			return act();
		} finally {
			AscCommon.History.EndTransaction();
		}
	}

	// ---- help while a formula is written ----

	// The keyboard of a phone holds back the word that is being written, and the engine knows no formula until it is finished. It is told of it all the same.
	const editor = AscCommonExcel.CellEditor.prototype, {_fireUpdated: tell, End_CompositeInput: finish} = editor;
	editor._fireUpdated = function () {
		const {beginCompositePos} = this;
		this.beginCompositePos = -1;
		try {
			tell.call(this);
		} finally {
			this.beginCompositePos = beginCompositePos;
		}
	};
	editor.End_CompositeInput = function () {
		finish.call(this);
		if (this.isOpened)
			this._fireUpdated();
	};

	// ---- a formula that is not in a cell yet ----

	function parsed(api, text, isComplete) {
		const formula = new AscCommonExcel.parserFormula(text, null, activeSheet(api)), result = new AscCommonExcel.ParseResult([], []);
		formula.parse(true, true, result, !isComplete);
		return result.error || !formula.outStack.length ? null : formula;
	}
	const NAMES = [AscCommonExcel.cElementType.name, AscCommonExcel.cElementType.name3D];

	/** Can this be a part of a formula? A word that is no name of anything can't. @param {string} text  without = */
	const isExpression = Daftar["isExpression"] = function (api, text) {
		const formula = parsed(api, text, true);
		return Boolean(formula) && !formula.outStack.some((one) => NAMES.includes(one.type) && !one.getDefName());
	};

	/** The way in which the cell would show the result, as the engine does it when somebody types the formula. */
	function formatOf(formula, value) {
		const {numFormat} = value;
		if ("string" === typeof numFormat)
			return numFormat;
		if (0 <= numFormat)
			return AscCommonExcel.aStandartNumFormats[numFormat] || "General";
		const range = AscCommonExcel.cNumFormatFirstCell === numFormat && formula.getFirstRange();
		return range && range.getNumFormatStr ? range.getNumFormatStr() : "General";
	}

	/** @param {string} text  a formula with its = @returns {{text: string, isError: boolean}|null} what the cell would show. null: it is not complete */
	Daftar["resultOf"] = function (api, text) {
		const formula = parsed(api, text.replace(/^=/, ""), true), {row, col} = activeCell(api);
		if (!formula)
			return null;
		let value;
		AscFormat.ExecuteNoHistory(() => { value = formula.calculate(null, new Asc.Range(col, row, col, row)); }, null, []);
		const {cElementType: Kind} = AscCommonExcel;
		if (value && (Kind.cell === value.type || Kind.cell3D === value.type)) {
			const format = formatOf(formula, value);
			value = value.getValue();
			value.numFormat = format;
		}
		if (!value)
			return null;
		if (Kind.number !== value.type)
			return {"text": value.toLocaleString().slice(0, 200), "isError": Kind.error === value.type};
		return {"text": AscCommon.oNumFormatCache.get(formatOf(formula, value)).formatToChart(value.getValue()), "isError": false};
	};

	/** Opens the chosen cell with this text in the place of what was there. */
	function openWith(api, text, then) {
		const options = new AscCommonExcel.CEditorEnterOptions();
		options.newText = text;
		AscFonts.FontPickerByCharacter.checkText(text, api, () => api._loadFonts([], () => api.wb._onEditCell(options, then)));
	}
	/** Does what somebody does who types this formula into the chosen cell. What is wrong with it is said, and the cell stays open then. */
	Daftar["putFormula"] = (api, text) => openWith(api, text, () => api.asc_closeCellEditor(false));
	/** Begins to write this into the chosen cell. */
	Daftar["beginCell"] = (api, text) => openWith(api, text, function () {});

	// Another sheet while a formula is open: the engine writes its name there without the quotation marks that a name with a space needs.
	const {_onSelectionRangeChanged: onRange} = AscCommonExcel.WorkbookView.prototype;
	AscCommonExcel.WorkbookView.prototype._onSelectionRangeChanged = function (cells) {
		const names = this.model.aWorksheets.map((sheet) => sheet.getName()), name = "string" === typeof cells && names.find((name) => cells.startsWith(name + "!"));
		return onRange.call(this, name ? parserHelp.get3DRef(name, cells.slice(name.length + 1)) : cells);
	};

	// ---- cells with an error ----

	const MOST = 200;
	/** The cells of the open sheet whose formula gives an error: {cell, error}, 200 at most. */
	Daftar["errorCells"] = function (api) {
		const sheet = activeSheet(api), found = [];
		sheet.getRange3(0, 0, Math.max(sheet.getRowsCount() - 1, 0), Math.max(sheet.getColsCount() - 1, 0))._foreachNoEmpty(function (cell, row, column) {
			if (found.length < MOST && AscCommon.CellValueType.Error === cell.getType())
				found.push({"cell": new Asc.Range(column, row, column, row).getName(), "error": cell.getValue()});
		});
		return found;
	};

	// ---- one formula for many cells ----

	// The formula stands in the first of them. Excel writes only the results into the others, and the engine also an empty formula.
	const {prototype} = AscCommonExcel.InitSaveManager, prepare = prototype.PrepareFormulaToWrite;
	prototype.PrepareFormulaToWrite = function (cell) {
		const written = prepare.call(this, cell);
		return this.isCopyPaste || written.formula || undefined !== written.si ? written : null;
	};

	// ---- names ----

	const isOwn = (one) => !one.asc_getIsHidden() && !one.asc_getIsXlnm() && ![Asc.c_oAscDefNameType.table, Asc.c_oAscDefNameType.slicer].includes(one.asc_getType());
	const ownNames = (api) => api.asc_getDefinedNames(Asc.c_oAscGetDefinedNamesList.All).filter(isOwn);
	const isAt = (sheet) => (one) => (null === sheet ? null === one.asc_getScope() : sheet === one.asc_getScope());
	const findName = (api, name, sheet) => ownNames(api).filter(isAt(sheet)).find((one) => one.asc_getName() === name);

	/** All names that somebody has given: {name, cells, sheet}. sheet: the index of the only one that knows the name, or null. cells may be a formula, too */
	Daftar["names"] = (api) => ownNames(api).map((one) => ({"name": one.asc_getName(), "cells": one.asc_getRef(), "sheet": undefined === one.asc_getScope() ? null : one.asc_getScope()}));
	/** A name for the chosen cells: what is written in the first of them, if that can be one. */
	Daftar["proposedName"] = (api) => legalName(api, api.asc_getDefaultDefinedName().asc_getName() || "") || "";

	/** @returns {"wrong"|"taken"|null} */
	function whatIsWrong(api, name, sheet) {
		const {WrongName, Existed, IsLocked} = Asc.c_oAscDefinedNameReason, reason = api.asc_checkDefinedName(name, sheet).asc_getReason();
		return WrongName === reason ? "wrong" : [Existed, IsLocked].includes(reason) ? "taken" : null; // a formula may wait for this name already
	}

	/**
	 * @param {{name: string, sheet: number|null}|null} before  the one to be changed
	 * @param {string} cells  or a formula, or a number
	 * @returns {"wrong"|"taken"|"cells"|null} what is wrong, or null when it is done
	 */
	Daftar["putName"] = function (api, before, name, cells, sheet) {
		const old = before && findName(api, before["name"], before["sheet"]), isSame = old && old.asc_getName().toLowerCase() === name.toLowerCase() && before["sheet"] === sheet;
		const wrong = isSame ? null : whatIsWrong(api, name, sheet);
		if (wrong)
			return wrong;
		const text = cells.trim().replace(/^=/, ""), ref = Daftar["fullCells"](api, text) || (isExpression(api, text) ? text : null);
		if (!ref)
			return "cells";
		const now = new Asc.asc_CDefName(name, ref, sheet);
		if (old)
			api.asc_editDefinedNames(old, now);
		else
			api.asc_setDefinedNames(now);
		return null;
	};
	Daftar["removeName"] = (api, name, sheet) => api.asc_delDefinedNames(findName(api, name, sheet));

	/** What is written over a column as a name for it: "चाय पत्ती" becomes चाय_पत्ती. null: there is nothing to make one of */
	function legalName(api, text) {
		const name = text.trim().replace(new RegExp("[^\\p{L}\\p{M}\\p{N}_.\\\\]+", "gu"), "_");
		if (!new RegExp("[\\p{L}\\p{N}]", "u").test(name))
			return null;
		const begun = new RegExp("^[\\p{L}_\\\\]", "u").test(name) ? name : "_" + name;
		return "wrong" === whatIsWrong(api, begun, null) ? begun + "_" : begun; // like A1, which is a cell
	}

	/**
	 * Gives the chosen rows and columns the names that stand at their edge.
	 * @param {{top: boolean, left: boolean, bottom: boolean, right: boolean}} edges  where names stand
	 * @returns {{made: number, kept: number}} kept: so many names were there already and are as they were
	 */
	Daftar["namesFrom"] = function (api, edges) {
		const sheet = activeSheet(api), range = sheet.selectionRange.getLast(), counted = {"made": 0, "kept": 0};
		const c1 = range.c1, r1 = range.r1, c2 = Math.min(range.c2, sheet.getColsCount() - 1), r2 = Math.min(range.r2, sheet.getRowsCount() - 1);
		const left = c1 + (edges["left"] ? 1 : 0), right = c2 - (edges["right"] ? 1 : 0), top = r1 + (edges["top"] ? 1 : 0), bottom = r2 - (edges["bottom"] ? 1 : 0);
		function add(row, column, cells) {
			const name = cells.c1 <= cells.c2 && cells.r1 <= cells.r2 ? legalName(api, sheet.getCell3(row, column).getValueWithFormat()) : null;
			if (!name)
				return;
			if (whatIsWrong(api, name, null))
				return ++counted["kept"];
			api.asc_setDefinedNames(new Asc.asc_CDefName(name, parserHelp.get3DRef(sheet.getName(), cells.getAbsName()), null));
			++counted["made"];
		}
		inOneStep(function () {
			for (let column = left; column <= right; ++column) {
				if (edges["top"])
					add(r1, column, new Asc.Range(column, top, column, bottom));
				if (edges["bottom"])
					add(r2, column, new Asc.Range(column, top, column, bottom));
			}
			for (let row = top; row <= bottom; ++row) {
				if (edges["left"])
					add(row, c1, new Asc.Range(left, row, right, row));
				if (edges["right"])
					add(row, c2, new Asc.Range(left, row, right, row));
			}
		});
		return counted;
	};

	// ---- arrows ----

	Daftar["hasArrows"] = (api) => Boolean(api.wb.getWorksheet().traceDependentsManager.isHaveData());
	/** The engine cleans a little less than it has drawn. */
	Daftar["removeArrows"] = function (api) {
		const view = api.wb.getWorksheet();
		view.traceDependentsManager.clear(Asc.c_oAscRemoveArrowsType.all);
		view.overlayCtx.clear();
		view.updateSelection();
	};

	// ---- watched cells ----

	const watches = (api) => api.asc_getCellWatches() || [];
	const WATCHED = 100;
	/** {sheet, cell, value, formula} of each, wherever it is in the file. */
	Daftar["watches"] = (api) => watches(api).map((one) => ({
		"sheet": one.asc_getSheet(), "cell": one.asc_getCell(), "formula": one.asc_getFormula() || "", "value": api.wbModel.getWorksheetByName(one.asc_getSheet()).getCell3(one.r.r1, one.r.c1).getValueWithFormat()
	}));
	/** Watches the chosen cells that have something in them, or the one alone. No more than a hundred at once. */
	Daftar["addWatches"] = function (api) {
		const sheet = activeSheet(api), cells = [], {row, col} = activeCell(api);
		sheet.selectionRange.ranges.forEach((range) => sheet.getRange3(range.r1, range.c1, range.r2, range.c2)._foreachNoEmpty(function (cell, row, column) {
			if (cells.length < WATCHED && !cell.isNullText())
				cells.push(new Asc.Range(column, row, column, row));
		}));
		inOneStep(() => (cells.length ? cells : [new Asc.Range(col, row, col, row)]).forEach((cell) => api.asc_addCellWatches(parserHelp.get3DRef(sheet.getName(), cell.getName()))));
	};
	/** @param {number|null} index  null: all of them */
	Daftar["removeWatches"] = (api, index) => api.asc_deleteCellWatches(null === index ? null : [watches(api)[index]], null === index);

	// ---- calculating ----

	// The engine keeps what a file says about calculating by hand, but calculates all the same. Here it does as the file says: a formula that is new is
	// calculated, and the others wait until somebody asks for it.
	const {manual} = Asc.c_oAscCalcMode, OWN = 1000; // a number of our own for this change, among those of the engine
	let isAsked = false, waits = false;
	const isByHand = (workbook) => manual === workbook.calcPr.calcMode;

	/** Does a formula look at one of these cells? */
	function areUsed(graph, cells, ranges) {
		const areas = (id) => Object.values(graph.sheetListeners[id] ? graph.sheetListeners[id].areaMap : {}), single = (id) => (graph.sheetListeners[id] ? graph.sheetListeners[id].cellMap : {});
		const inCells = Object.keys(cells || {}).some((id) => Object.values(cells[id]).some(function (index) {
			const {row, col} = AscCommonExcel.getFromCellIndex(index, true);
			return Boolean(single(id)[index]) || areas(id).some((area) => area.bbox.contains(col, row));
		}));
		return inCells || Object.keys(ranges || {}).some((id) => Object.values(ranges[id]).some((range) => areas(id).some((area) => area.bbox.isIntersect(range)) ||
			Object.values(single(id)).some(function (cell) { const {row, col} = AscCommonExcel.getFromCellIndex(cell.cellIndex, true); return range.contains(col, row); })));
	}

	let isWrapped = false;
	function wrapGraph(graph) {
		isWrapped = true;
		const all = Object.getPrototypeOf(graph), {_broadscastVolatile: volatile, _broadcastDefNames: names, _broadcastCells: cells, _broadcastRanges: ranges} = all;
		const goesOn = (graph) => isAsked || !isByHand(graph.wb);
		all._broadscastVolatile = function (data) {
			if (goesOn(this))
				volatile.call(this, data);
		};
		all._broadcastDefNames = function (data) { // comes first
			if (goesOn(this))
				return names.call(this, data);
			waits = waits || Boolean(this.changedDefNameRepeated) || areUsed(this, this.changedCellRepeated, this.changedRangeRepeated);
			this.changedDefNameRepeated = this.changedCellRepeated = this.changedRangeRepeated = null;
		};
		all._broadcastCells = function (data) {
			if (goesOn(this))
				cells.call(this, data);
		};
		all._broadcastRanges = function (data) {
			if (goesOn(this))
				ranges.call(this, data);
		};
	}
	const Workbook = AscCommonExcel.Workbook.prototype, {init} = Workbook;
	Workbook.init = function () {
		if (!isWrapped)
			wrapGraph(this.dependencyFormulas);
		return init.apply(this, arguments);
	};

	const History = AscCommonExcel.UndoRedoWorkbook.prototype, {UndoRedo: undoRedo} = History;
	History.UndoRedo = function (type, data, sheet, isUndo, workbook) {
		if (OWN === type)
			(workbook || this.wb).calcPr.calcMode = isUndo ? data.from : data.to;
		else
			undoRedo.apply(this, arguments);
	};

	/** What act() calculates is calculated, also when formulas wait for that. */
	const asAsked = Daftar["asAsked"] = function (act) {
		const before = isAsked;
		isAsked = true;
		try {
			return act();
		} finally {
			isAsked = before;
		}
	};
	const calculate = (api, type) => asAsked(() => api.asc_calculate(type));

	/** isByHand: formulas wait. isWaiting: some of them show an old result. repeats: a formula that needs its own result is calculated `times` times, or until less than `change` changes */
	Daftar["calculation"] = function (api) {
		const settings = api.asc_GetCalcSettings();
		return {
			"isByHand": isByHand(api.wbModel), "isWaiting": waits && isByHand(api.wbModel),
			"repeats": Boolean(settings.asc_getIterativeCalc()), "times": settings.asc_getMaxIterations(), "change": settings.asc_getMaxChange()
		};
	};
	Daftar["setByHand"] = function (api, on) {
		const {calcPr} = api.wbModel, before = calcPr.calcMode;
		inOneStep(function () {
			if (!on && waits)
				calculate(api, Asc.c_oAscCalculateType.Workbook);
			calcPr.calcMode = on ? manual : null;
			AscCommon.History.Add(AscCommonExcel.g_oUndoRedoWorkbook, OWN, null, null, new AscCommonExcel.UndoRedoData_FromTo(before, calcPr.calcMode));
		});
		waits = false;
	};
	/** @param {boolean} isSheet  only the open sheet */
	Daftar["calculate"] = function (api, isSheet) {
		calculate(api, isSheet ? Asc.c_oAscCalculateType.ActiveSheet : Asc.c_oAscCalculateType.Workbook);
		waits = waits && isSheet && api.asc_getWorksheetsCount() > 1;
	};
	/** @param {{repeats: boolean, times: number, change: number}} wanted */
	Daftar["setRepeats"] = function (api, wanted) {
		const settings = api.asc_GetCalcSettings();
		settings.asc_setIterativeCalc(wanted["repeats"]);
		settings.asc_setMaxIterations(wanted["times"]);
		settings.asc_setMaxChange(wanted["change"]);
		api.asc_UpdateCalcSettings(settings);
	};
})();
