// What may be written in a cell: the rules, lists to choose from, and what happens when something else is typed. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {EDataValidationType: KIND, EDataValidationOperator: IS, EDataValidationErrorStyle: STYLE} = Asc;
	const KINDS = [["any", KIND.None], ["whole", KIND.Whole], ["decimal", KIND.Decimal], ["list", KIND.List], ["date", KIND.Date], ["time", KIND.Time], ["length", KIND.TextLength], ["own", KIND.Custom]];
	const WAYS = [["between", IS.Between], ["outside", IS.NotBetween], ["is", IS.Equal], ["isNot", IS.NotEqual], ["more", IS.GreaterThan], ["atLeast", IS.GreaterThanOrEqual], ["less", IS.LessThan], ["atMost", IS.LessThanOrEqual]];
	const STYLES = [["stop", STYLE.Stop], ["warn", STYLE.Warning], ["inform", STYLE.Information]];
	const LONGEST = 255; // so many letters of a list may stand in the rule itself: a file with more does not open in Excel
	const MOST = 1000, LOOKED_AT = 100000; // so many wrong cells are named, and so many cells are looked at for them
	const DAY = 86400; // seconds

	const {CDataValidation, CDataValidations, parserFormula, cElementType} = AscCommonExcel;
	const wordFor = (pairs, value) => (pairs.find(([, one]) => one === value) || pairs[0])[0];
	const valueFor = (pairs, word) => pairs.find(([one]) => one === word)[1];
	const sheetOf = (api) => api.wbModel.getActiveWs();
	const chosenIn = (sheet) => sheet.selectionRange.ranges;
	const isNumber = (text) => null != text && "" !== String(text).trim() && isFinite(text);
	const isTwo = (is) => "between" === is || "outside" === is;
	const areaOf = (ranges) => ranges.reduce((sum, {r1, r2, c1, c2}) => sum + (r2 - r1 + 1) * (c2 - c1 + 1), 0);

	// ---- formulas: a rule keeps them as they read from its first cell ----

	const firstOf = (ranges) => new AscCommon.CellBase(Math.min(...ranges.map(({r1}) => r1)), Math.min(...ranges.map(({c1}) => c1)));
	function parsed(sheet, text) {
		const formula = new parserFormula(text, null, sheet);
		return formula.parse(true, true) ? formula : null;
	}
	/** A formula that is written for one cell, as it reads from another one. */
	function moved(sheet, text, from, to) {
		const offset = new AscCommon.CellBase(to.row - from.row, to.col - from.col);
		if (null == text || isNumber(text) || !(offset.row || offset.col))
			return text;
		const formula = parsed(sheet, text);
		return formula ? formula.changeOffset(offset, null, true).assemble(true) : text;
	}
	const textOf = (formula) => formula && null != formula.text ? String(formula.text) : null;
	/** The same rule for other cells. @param {boolean} isAsked  only to ask it something, and not for the sheet */
	function withRanges(sheet, rule, ranges, isAsked) {
		const result = rule.clone(), from = firstOf(rule.ranges), to = firstOf(ranges);
		result.ranges = ranges.map((range) => range.clone());
		for (const formula of [result.formula1, result.formula2]) {
			if (formula)
				formula.text = moved(sheet, textOf(formula), from, to);
		}
		result._init(sheet, isAsked);
		return result;
	}

	// The engine takes the first cell of several ranges for another one, forgets it where a limit is not a plain number,
	// and lets the formulas of a rule stand still when its first cells get another one.
	CDataValidation.prototype.calculateOffset = function (sheet) {
		if (!this.ranges || !this.ranges.length)
			return null;
		const first = firstOf(this.ranges), {activeCell} = sheet.getSelection();
		return new AscCommon.CellBase(activeCell.row - first.row, activeCell.col - first.col);
	};
	CDataValidations.prototype.clear = function (sheet, ranges, isUndoable) {
		for (const rule of this.elems.slice()) {
			const before = rule.ranges || [];
			const left = ranges.reduce((rest, cut) => rest.flatMap((range) => {
				const both = range.intersection(cut);
				return both ? both.difference(range) : [range];
			}), before);
			if (!left.length)
				this.delete(sheet, rule.Id, isUndoable);
			else if (left.length !== before.length || areaOf(left) !== areaOf(before))
				this.change(sheet, rule, withRanges(sheet, rule, left), isUndoable);
		}
	};

	let isKept = false; // the person has said that what is typed may stay
	const checkValue = CDataValidation.prototype.checkValue;
	function fits(rule, cell, sheet) {
		const {row, col} = sheet.getSelection().activeCell, hasFormula = [rule.formula1, rule.formula2].some((formula) => formula && !isNumber(formula.text));
		const asked = KIND.List !== rule.type && hasFormula ? withRanges(sheet, rule, [new Asc.Range(col, row, col, row)], true) : rule;
		if (checkValue.call(asked, cell, sheet))
			return true;
		if (KIND.List !== rule.type || AscCommon.CellValueType.Number !== cell.getType())
			return false;
		const items = itemsOf(rule);
		return Boolean(items) && items.some((item) => { // like 10% or a day
			const number = AscCommon.g_oFormatParser.parse(item);
			return Boolean(number) && number.value === cell.getNumberValue();
		});
	}
	CDataValidation.prototype.checkValue = function (cell, sheet) {
		return isKept || fits(this, cell, sheet);
	};
	/** Finishes the open cell although it breaks its rule. */
	Daftar["keepTyped"] = function (api) {
		isKept = true;
		try {
			return api.asc_closeCellEditor(false);
		} finally {
			isKept = false;
		}
	};

	// ---- the rule of the chosen cells ----

	/** The words that stand in the rule itself, or null when they come from cells. */
	function itemsOf(rule) {
		const text = textOf(rule.formula1), found = KIND.List === rule.type && null !== text && text.match(/^"((?:[^"]|"")*)"$/);
		return found ? found[1].replace(/""/g, "\"").split(",").map((item) => item.trim()).filter(Boolean) : null;
	}
	const two = (number) => String(number).padStart(2, "0");
	function timeOf(number) {
		const seconds = Math.round(number * DAY), rest = seconds % 60;
		return two(Math.floor(seconds / 3600)) + ":" + two(Math.floor(seconds / 60) % 60) + (rest ? ":" + two(rest) : "");
	}
	/** A limit as the page has it: a number, a day like 2026-01-31, a time like 09:30, or a formula with = */
	function limitOf(sheet, rule, formula, cell) {
		const text = textOf(formula);
		if (null === text)
			return "";
		if (!isNumber(text))
			return "=" + moved(sheet, text, firstOf(rule.ranges), cell);
		const number = Number(text);
		if (KIND.Date === rule.type && Number.isInteger(number) && number > 0)
			return new Date(new Asc.cDate().getDateFromExcel(number).getTime()).toISOString().slice(0, 10);
		return KIND.Time === rule.type && number >= 0 && number < 1 ? timeOf(number) : text;
	}
	const refusalOf = (rule) => ({"isOn": rule.showErrorMessage, "way": wordFor(STYLES, rule.errorStyle), "title": rule.errorTitle || "", "text": rule.error || ""});
	function described(sheet, rule, cell) {
		const kind = wordFor(KINDS, rule.type), items = itemsOf(rule);
		return {
			"kind": kind, "is": wordFor(WAYS, rule.operator), "items": items, "first": items ? "" : limitOf(sheet, rule, rule.formula1, cell), "second": limitOf(sheet, rule, rule.formula2, cell),
			"hasArrow": !rule.showDropDown, "mayBeEmpty": rule.allowBlank,
			"hint": {"isOn": rule.showInputMessage && Boolean(rule.prompt || rule.promptTitle), "title": rule.promptTitle || "", "text": rule.prompt || ""},
			"refusal": refusalOf(rule)
		};
	}
	/** The rules that hold for some of the chosen cells. */
	function rulesHere(sheet) {
		const {intersection, contain} = sheet.dataValidations ? sheet.dataValidations.getIntersections(chosenIn(sheet)) : {intersection: [], contain: []};
		return [...contain, ...intersection.filter((rule) => !contain.includes(rule))];
	}
	const inside = (rule, ranges) => rule.ranges.flatMap((one) => ranges.map((range) => one.intersection(range)).filter(Boolean));

	/**
	 * What may be written in the chosen cells. state: "none", "one", "some" (not all of them have the rule) or "several" (then it is about no one of them).
	 * others: how many more cells have the same rule.
	 */
	Daftar["checkHere"] = function (api) {
		const sheet = sheetOf(api), found = rulesHere(sheet), chosen = chosenIn(sheet), {activeCell} = sheet.selectionRange;
		const isOne = found.length > 0 && found.every((rule) => rule.isEqual(found[0]));
		const rule = isOne ? found[0] : sheet.getDataValidationProps(null, null) || null;
		const state = !found.length ? "none" : !isOne ? "several" : areaOf(found.flatMap((one) => inside(one, chosen))) < areaOf(chosen) ? "some" : "one";
		const same = "one" === state && 1 === found.length ? sheet.dataValidations.getSameSettingsElems(rule) : [];
		if (!rule.ranges)
			rule.ranges = chosen;
		return Object.assign(described(sheet, rule, activeCell), {"state": state, "others": areaOf(same.flatMap((one) => one.ranges)) - (same.length ? areaOf(inside(rule, chosen)) : 0)});
	};
	/** What a value has broken that the engine did not take, for asc_onError. */
	Daftar["brokenRule"] = (api, rule) => described(sheetOf(api), rule, sheetOf(api).selectionRange.activeCell);

	// ---- a new rule ----

	/** @returns {{problem: string}|{text: string}}  the text for the file */
	function limitFrom(api, kind, text, place) {
		const sheet = sheetOf(api);
		text = text.trim();
		if ("" === text)
			return {problem: kind};
		if ("=" !== text[0]) {
			const number = "date" === kind ? Daftar["dayNumber"](api, text) : "time" === kind ? fractionOf(text) : isNumber(text) ? Number(text) : null;
			return null === number || ("length" === kind && number < 0) ? {problem: kind} : {text: String(number)};
		}
		const formula = parsed(sheet, text.slice(1));
		if (!formula)
			return {problem: "formula"};
		const {NamedRangeNotFound, No, FormulaEvaluateError} = Asc.c_oAscError.ID, error = new CDataValidation().isValidDataRef(sheet, text, valueFor(KINDS, kind));
		if (NamedRangeNotFound === error)
			return {problem: "name"};
		if (No !== error && FormulaEvaluateError !== error)
			return {problem: kind};
		const now = new Asc.CDataFormula(text.slice(1)).getValue(sheet, null, true), content = now && (cElementType.cell === now.type || cElementType.cell3D === now.type) ? now.getValue() : now;
		return content && cElementType.string === content.type ? {problem: kind} : {text: moved(sheet, formula.assemble(true), sheet.selectionRange.activeCell, place)}; // words are no limit
	}
	function fractionOf(text) {
		const found = text.match(/^(\d{1,2}):(\d\d)(?::(\d\d))?$/);
		return found ? (found[1] * 3600 + found[2] * 60 + Number(found[3] || 0)) / DAY : null;
	}
	function listFrom(api, {"items": items, "first": first}, place) {
		const sheet = sheetOf(api);
		if (items) {
			const words = items.map((item) => item.trim()).filter(Boolean);
			if (!words.length)
				return {problem: "noItems"};
			if (words.some((word) => word.includes(",")))
				return {problem: "comma"};
			return words.join(",").length > LONGEST ? {problem: "long"} : {text: "\"" + words.join(",").replace(/"/g, "\"\"") + "\""};
		}
		const formula = "=" === first.trim()[0] && parsed(sheet, first.trim().slice(1));
		if (!formula)
			return {problem: first.trim() ? "formula" : "noCells"};
		const {NamedRangeNotFound, No, FormulaEvaluateError} = Asc.c_oAscError.ID, error = new CDataValidation().isValidDataRef(sheet, first.trim(), KIND.List);
		if (NamedRangeNotFound === error)
			return {problem: "name"};
		return No === error || FormulaEvaluateError === error ? {text: moved(sheet, formula.assemble(true), sheet.selectionRange.activeCell, place)} : {problem: "cells"};
	}
	function ownFrom(api, text, place) {
		const sheet = sheetOf(api), formula = text.trim() && parsed(sheet, text.trim().replace(/^=/, ""));
		return formula ? {text: moved(sheet, formula.assemble(true), sheet.selectionRange.activeCell, place)} : {problem: text.trim() ? "formula" : "noFormula"};
	}
	/** @param place  the first cell of the rule @returns {{problem: string}|{rule: CDataValidation|null}} */
	function made(api, wanted, place) {
		const {"kind": kind, "is": is, "hint": hint, "refusal": refusal} = wanted, rule = new CDataValidation(), formula = (text) => new Asc.CDataFormula(text);
		let first = null, second = null;
		if ("list" === kind)
			first = listFrom(api, wanted, place);
		else if ("own" === kind)
			first = ownFrom(api, wanted["first"], place);
		else if ("any" !== kind) {
			first = limitFrom(api, kind, wanted["first"], place);
			second = isTwo(is) ? limitFrom(api, kind, wanted["second"], place) : null;
			rule.operator = valueFor(WAYS, is);
		}
		for (const limit of [first, second]) {
			if (limit && limit.problem)
				return limit;
		}
		if (first && second && isNumber(first.text) && isNumber(second.text) && Number(second.text) < Number(first.text))
			return {problem: "order"};
		const hasHint = hint["isOn"] && Boolean(hint["title"] || hint["text"]);
		if ("any" === kind && !hasHint)
			return {rule: null};
		rule.type = valueFor(KINDS, kind);
		rule.formula1 = first && formula(first.text);
		rule.formula2 = second && formula(second.text);
		rule.showDropDown = "list" === kind && !wanted["hasArrow"];
		rule.allowBlank = wanted["mayBeEmpty"];
		rule.showInputMessage = hasHint;
		rule.promptTitle = hint["title"] || null;
		rule.prompt = hint["text"] || null;
		rule.showErrorMessage = "any" !== kind && refusal["isOn"];
		rule.errorStyle = valueFor(STYLES, refusal["way"]);
		rule.errorTitle = refusal["title"] || null;
		rule.error = refusal["text"] || null;
		return {rule};
	}
	/** One step that can be undone, for the rules of the open sheet. */
	function change(api, act) {
		const {History} = AscCommon, view = api.wb.getWorksheet();
		History.Create_NewPoint();
		History.StartTransaction();
		act(view.model);
		History.EndTransaction();
		view.draw();
		view.handlers.trigger("selectionChanged");
	}
	const clear = (sheet) => sheet.clearDataValidation(chosenIn(sheet).map((range) => range.clone()), true);

	/**
	 * Makes a rule for the chosen cells, in the place of all that hold for them now.
	 * @param wanted  like the answer of checkHere()
	 * @param {boolean} isEverywhere  also for the other cells that have the same rule now
	 * @returns {string|null} a word for what is wrong with it
	 */
	Daftar["setCheck"] = function (api, wanted, isEverywhere) {
		const sheet = sheetOf(api), [here] = isEverywhere ? rulesHere(sheet) : [], {problem, rule} = made(api, wanted, firstOf(here ? here.ranges : chosenIn(sheet)));
		if (problem)
			return problem;
		change(api, function () {
			if (!here) {
				clear(sheet);
				if (rule) {
					rule.ranges = chosenIn(sheet).map((range) => range.clone());
					rule._init(sheet);
					sheet.addDataValidation(rule, true);
				}
				return;
			}
			for (const one of sheet.dataValidations.getSameSettingsElems(here)) {
				if (!rule) {
					sheet.dataValidations.delete(sheet, one.Id, true);
					continue;
				}
				const next = rule.clone();
				next.ranges = one.ranges.map((range) => range.clone());
				next._init(sheet);
				sheet.dataValidations.change(sheet, one, next, true);
			}
		});
		return null;
	};
	Daftar["removeCheck"] = (api) => change(api, clear);

	// ---- the words that a cell offers ----

	/** What the list of a rule offers: {text, value, format} for each cell, {text} for each word. */
	function offered(sheet, rule) {
		const items = itemsOf(rule);
		if (items)
			return items.map((text) => ({text}));
		const source = rule.formula1 && textOf(rule.formula1) ? rule.formula1.clone() : null, seen = new Set(), result = [];
		if (source)
			source._init(sheet, null, true);
		const cells = source && source.getValue(sheet, false, null, rule.calculateOffset(sheet));
		const put = function (text, more) {
			if ("" === text || seen.has(text))
				return;
			seen.add(text);
			result.push(Object.assign({text}, more));
		};
		if (!cells || cElementType.error === cells.type)
			return [];
		if (cElementType.array === cells.type)
			cells.foreach((element) => put(String(element.getValue()), null));
		else if (cells.getRange && cells.getRange()) {
			cells.getRange()._foreachNoEmpty(function (cell) {
				if (!cell.isNullText())
					put(cell.getValue(), {value: new AscCommonExcel.CCellValue(cell), format: cell.getNumFormatStr()});
			});
		} else
			String(cells.getValue()).split(",").forEach((text) => put(text.trim(), null));
		return result;
	}
	const listHere = function (sheet) {
		const {activeCell: {row, col}} = sheet.selectionRange, rule = sheet.getDataValidation(col, row);
		return rule && KIND.List === rule.type ? rule : null;
	};
	/** All that the chosen cell offers: from its rule, or what stands in its column already. */
	function valuesHere(api) {
		const sheet = sheetOf(api), rule = listHere(sheet);
		return rule ? offered(sheet, rule) : api.wb.getWorksheet().getCellAutoCompleteValues(sheet.selectionRange.activeCell).map((text) => ({text}));
	}
	Daftar["valuesHere"] = (api) => valuesHere(api).map(({text}) => text);

	/** Writes one of them into the chosen cell. A number comes with all its digits, and a day as a day. */
	Daftar["putValue"] = function (api, number) {
		const sheet = sheetOf(api), {row, col} = sheet.selectionRange.activeCell, {text, value, format} = valuesHere(api)[number];
		const range = sheet.getCell3(row, col);
		Daftar["changeCells"](api, range.bbox, function () {
			if (!value) {
				range.setValue(text);
				return;
			}
			range.setValueData(new AscCommonExcel.UndoRedoData_CellValueData(null, value));
			if (AscCommon.CellValueType.Number === value.type && Asc.c_oAscNumFormatType.General === range.getNumFormatType())
				range.setNumFormat(format);
		});
	};

	// ---- cells that break their rule already ----

	/** The cells of the open sheet with something that nobody could type there: [{cell, text}] */
	Daftar["wrongCells"] = function (api) {
		const sheet = sheetOf(api), result = [], {selectionRange} = sheet, {activeCell} = selectionRange;
		let count = 0;
		for (const rule of sheet.dataValidations ? sheet.dataValidations.elems : []) {
			if (KIND.None === rule.type)
				continue;
			const strict = rule.clone();
			strict.showErrorMessage = true;
			for (const {r1, c1, r2, c2} of rule.ranges) {
				sheet.getRange3(r1, c1, Math.min(r2, sheet.getRowsCount() - 1), Math.min(c2, sheet.getColsCount() - 1))._foreachNoEmpty(function (cell, row, col) {
					if (cell.isNullText() || result.length >= MOST || count++ > LOOKED_AT)
						return;
					selectionRange.activeCell = new AscCommon.CellBase(row, col);
					if (!fits(strict, cell, sheet))
						result.push({row, col, "cell": cell.getName(), "text": cell.getValue()});
				});
			}
		}
		selectionRange.activeCell = activeCell;
		return result.sort((a, b) => a.row - b.row || a.col - b.col).map(({"cell": cell, "text": text}) => ({"cell": cell, "text": text}));
	};
})();
