// Tries numbers in cells and sees what the formulas make of them. And the question that a solver gets, kept in the file as Excel does it. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"], {History, CellValueType, parserHelp} = AscCommon;
	const PIECES = /(?:'(?:[^']|'')*'|[^,'])+/g; // what stands between commas, but not between those in the name of a sheet

	/** Every cell of a text like "B2:B4, Sheet2!C1"; of cells that are joined, only the first. A word: why not. */
	function placesOf(api, text, most) {
		const full = Daftar["fullCells"](api, text);
		if (!full)
			return "cells";
		const areas = full.match(PIECES).map(function (piece) {
			const {sheet, range} = parserHelp.parse3DRef(piece);
			return {sheet: api.wbModel.getWorksheetByName(sheet), range: AscCommonExcel.g_oRangeCache.getAscRange(range)};
		});
		if (areas.reduce((all, {range}) => all + (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1), 0) > most)
			return "many";
		return areas.flatMap(function ({sheet, range}) {
			const places = [];
			for (let row = range.r1; row <= range.r2; row++) for (let column = range.c1; column <= range.c2; column++) {
				const joined = sheet.getMergedByCell(row, column);
				if (!joined || (joined.r1 === row && joined.c1 === column))
					places.push({sheet, row, column});
			}
			return places;
		});
	}
	/** The number in a cell as formulas see it: none is 0, and words or mistakes are no number. */
	function numberAt({sheet, row, column}) {
		let number = 0;
		sheet._getCellNoEmpty(row, column, function (cell) {
			if (cell && !cell.isNullText())
				number = CellValueType.Number === cell.getType() || CellValueType.Bool === cell.getType() ? cell.getNumberValue() : NaN;
		});
		return number;
	}

	/** @param {number} most  so many cells and not more. @returns {{problem: string}|{cells: object[]}} */
	Daftar["cellsFor"] = function (api, text, most) {
		const places = placesOf(api, text, most), open = api.wbModel.getActiveWs();
		if (typeof places === "string")
			return {"problem": places};
		return {
			"cells": places.map(function (place) {
				const {sheet, row, column} = place, range = sheet.getCell3(row, column), number = numberAt(place), name = range.getName();
				return {
					"name": sheet === open ? name : parserHelp.get3DRef(sheet.getName(), name), "number": isNaN(number) ? null : number, "text": range.getValueWithFormat(),
					"isFormula": range.isFormula(), "isLocked": Boolean(sheet.getSheetProtection() && !Daftar["mayWriteInto"](sheet, new Asc.Range(column, row, column, row)))
				};
			})
		};
	};

	const numberData = function (number) {
		const value = new AscCommonExcel.CCellValue();
		value.number = number;
		return new AscCommonExcel.UndoRedoData_CellValueData(null, value);
	};
	function put(api, places, data) {
		const graph = api.wbModel.dependencyFormulas;
		graph.lockRecal();
		places.forEach(({sheet, row, column}, i) => sheet._getCell(row, column, (cell) => cell.setValueData(data[i])));
		Daftar["asAsked"](() => graph.unlockRecal());
	}

	/**
	 * Something to try numbers with. Between begin() and end() the sheet has other numbers than it shows; afterwards everything is as it was.
	 * @param {string} changing  the cells that get the numbers. @param {string[]} seen  those whose results are wanted
	 */
	Daftar["trial"] = function (api, changing, seen) {
		const cells = placesOf(api, changing, Infinity), results = seen.flatMap((text) => placesOf(api, text, Infinity)), workbook = api.wbModel;
		const before = cells.map(function ({sheet, row, column}) {
			let data;
			sheet._getCell(row, column, (cell) => { data = cell.getValueData(); });
			return data;
		});
		let handlers = null;
		return {
			"begin": function () {
				History.TurnOff();
				handlers = workbook.handlers;
				workbook.handlers = {trigger: function () {}}; // nobody is told: what the sheet shows would have to be measured again each time
			},
			"evaluate": function (numbers) {
				put(api, cells, numbers.map(numberData));
				return results.map(numberAt);
			},
			"end": function () {
				put(api, cells, before);
				workbook.handlers = handlers;
				History.TurnOn();
			}
		};
	};

	/** Writes the numbers into the cells, in one step to undo. */
	Daftar["putNumbers"] = function (api, changing, numbers) {
		const places = placesOf(api, changing, Infinity);
		Daftar["asAsked"](function () { // the end of the step calculates
			History.Create_NewPoint();
			History.StartTransaction();
			try {
				put(api, places, numbers.map(numberData));
			} finally {
				History.EndTransaction();
			}
		});
		for (const sheet of new Set(places.map((place) => place.sheet))) {
			const view = api.wb.getWorksheetById(sheet.getId());
			for (const {row, column} of places.filter((place) => sheet === place.sheet))
				view._updateRange(new Asc.Range(column, row, column, row));
		}
		api.wb.getWorksheet().draw();
	};

	// ---- the question of the solver ----

	// Excel keeps it in names that nobody sees, for each sheet its own
	const SIGN = "solver_", ALWAYS = 2147483647, KINDS = {"atMost": 1, "equal": 2, "atLeast": 3, "whole": 4, "binary": 5, "different": 6}, WORDS = {"whole": "\"integer\"", "binary": "\"binary\"", "different": "\"AllDifferent\""};
	const GOALS = {"max": 1, "min": 2, "exact": 3}, HOW = {"curve": 1, "line": 2, "order": 3};
	/** What Excel wants to find beside our own names. */
	const USUAL = {
		"cvg": 0.0001, "drv": 1, "est": 1, "itr": ALWAYS, "mip": ALWAYS, "mni": 30, "mrt": 0.075, "msl": 2, "nod": ALWAYS, "nwt": 1, "pre": 0.000001,
		"rbv": 1, "rlx": 2, "rsd": 0, "scl": 1, "sho": 2, "ssz": 100, "tol": 0.01, "ver": 3
	};
	const wordOf = (words, number) => Object.keys(words).find((word) => words[word] === Number(number));
	function namesIn(api) {
		const found = {}, sheet = api.wbModel.getActiveWs();
		api.wbModel.dependencyFormulas._foreachDefNameSheet(sheet.getId(), function (name) {
			if (0 === name.name.toLowerCase().indexOf(SIGN))
				found[name.name.toLowerCase().slice(SIGN.length)] = name.ref;
		});
		return found;
	}
	/** Changes the names to these; null: away with it. */
	function setNames(api, wanted) {
		const graph = api.wbModel.dependencyFormulas, id = api.wbModel.getActiveWs().getId(), before = namesIn(api);
		const changed = Object.keys(wanted).filter((key) => (null === wanted[key] ? key in before : before[key] !== String(wanted[key])));
		if (!changed.length)
			return;
		History.TurnOff(); // it is not a change to what the person sees, so there is nothing to undo
		try {
			for (const key of changed) {
				if (key in before)
					graph._removeDefName(id, SIGN + key, null);
				if (null !== wanted[key])
					graph.addDefName(SIGN + key, String(wanted[key]), id, true);
			}
		} finally {
			History.TurnOn();
		}
		Daftar["markUnsaved"](api);
	}

	/** The question that the open sheet has, or null: {of, goal, exactly, by, isPositive, seconds, limits: [{cells, kind, to}]} */
	Daftar["solverTask"] = function (api) {
		const names = namesIn(api), limits = [];
		if (!names["opt"] && !names["adj"])
			return null;
		for (let i = 1; i <= Number(names["num"] || 0); i++) {
			const kind = wordOf(KINDS, names["rel" + i]);
			if (kind && names["lhs" + i])
				limits.push({"cells": names["lhs" + i], "kind": kind, "to": WORDS[kind] ? "" : (names["rhs" + i] || "").replace(/^=/, "")});
		}
		const seconds = Number(names["tim"]);
		return {
			"of": names["opt"] || "", "goal": wordOf(GOALS, names["typ"]) || "max", "exactly": names["val"] || "0", "by": names["adj"] || "", "isPositive": "2" !== names["neg"],
			"seconds": seconds > 0 && seconds < ALWAYS ? seconds : null, "limits": limits
		};
	};
	/** @param {object|null} task  null: forget it. how: 'line', 'curve' or 'order', the way that has led to the answer */
	Daftar["keepSolverTask"] = function (api, task) {
		const before = namesIn(api), wanted = {}, full = (text) => Daftar["fullCells"](api, text) || text;
		if (!task) {
			for (const key of Object.keys(before))
				wanted[key] = null;
			return setNames(api, wanted);
		}
		for (const key of Object.keys(before)) if (/^(lhs|rel|rhs)\d+$/.test(key))
			wanted[key] = null;
		for (const key of Object.keys(USUAL)) if (!(key in before))
			wanted[key] = USUAL[key];
		wanted["opt"] = full(task["of"]);
		wanted["adj"] = full(task["by"]);
		wanted["typ"] = GOALS[task["goal"]];
		wanted["val"] = Number(task["exactly"]) || 0;
		wanted["neg"] = task["isPositive"] ? 1 : 2;
		wanted["eng"] = HOW[task["how"]];
		wanted["tim"] = task["seconds"] || ALWAYS;
		wanted["num"] = task["limits"].length;
		task["limits"].forEach(function (limit, i) {
			wanted["lhs" + (i + 1)] = full(limit["cells"]);
			wanted["rel" + (i + 1)] = KINDS[limit["kind"]];
			wanted["rhs" + (i + 1)] = WORDS[limit["kind"]] || full(limit["to"]);
		});
		setNames(api, wanted);
	};
})();
