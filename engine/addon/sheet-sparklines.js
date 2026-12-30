// Little charts that stand in one cell each: made, changed, put together and taken away. Those that look alike are a group. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {sparklineGroup: Group, g_oRangeCache: ranges} = AscCommonExcel;
	const TYPES = ["line", "column", "winLoss"], GAPS = ["line", "gap", "zero"], LIMITS = ["each", "same", "own"]; // by the engine's numbers
	const DESIGNS = 36, MOST = 1000;
	/** The points that can stand out: whether they do, and in which colour. */
	const POINTS = {
		"high": {isOn: (group) => group.high, colour: (group) => group.colorHigh, show: (look, isOn) => { look.high = isOn; }, paint: (look, colour) => { look.colorHigh = colour; }},
		"low": {isOn: (group) => group.low, colour: (group) => group.colorLow, show: (look, isOn) => { look.low = isOn; }, paint: (look, colour) => { look.colorLow = colour; }},
		"first": {isOn: (group) => group.first, colour: (group) => group.colorFirst, show: (look, isOn) => { look.first = isOn; }, paint: (look, colour) => { look.colorFirst = colour; }},
		"last": {isOn: (group) => group.last, colour: (group) => group.colorLast, show: (look, isOn) => { look.last = isOn; }, paint: (look, colour) => { look.colorLast = colour; }},
		"negative": {isOn: (group) => group.negative, colour: (group) => group.colorNegative, show: (look, isOn) => { look.negative = isOn; }, paint: (look, colour) => { look.colorNegative = colour; }},
		"markers": {isOn: (group) => group.markers, colour: (group) => group.colorMarkers, show: (look, isOn) => { look.markers = isOn; }, paint: (look, colour) => { look.colorMarkers = colour; }}
	};

	const sheetOf = (api) => api.wbModel.getActiveWs();
	function groupHere(api) {
		const sheet = sheetOf(api), {row, col} = sheet.selectionRange.activeCell;
		return sheet.getSparklineGroup(col, row);
	}

	// The engine frames the group while one of its cells is chosen. It left the frame there when other cells were chosen without a finger, by a search for example.
	const view = AscCommonExcel.WorksheetView.prototype, {updateSelectionWithSparklines: update} = view;
	view.updateSelectionWithSparklines = function () {
		if (this.oOtherRanges && this.oOtherRanges.ranges[0].noColor)
			this.oOtherRanges = null;
		update.call(this);
	};

	// ---- cells ----

	const nameOf = ({c1, r1, c2, r2}) => new Asc.Range(c1, r1, c2, r2).getName();
	const areaOf = ({c1, r1, c2, r2}) => (c2 - c1 + 1) * (r2 - r1 + 1);
	/** The one range that several of them fill, one below the other or one beside the other, or null. */
	function together(parts) {
		const below = parts.slice().sort((a, b) => a.r1 - b.r1), beside = parts.slice().sort((a, b) => a.c1 - b.c1), [{c1, r1}] = below, {c2, r2} = beside[beside.length - 1];
		if (below.every((part, i) => part.c1 === c1 && part.c2 === c2 && (!i || part.r1 === below[i - 1].r2 + 1)))
			return {c1, r1, c2, r2: below[below.length - 1].r2};
		return beside.every((part, i) => part.r1 === r1 && part.r2 === r2 && (!i || part.c1 === beside[i - 1].c2 + 1)) ? {c1: beside[0].c1, r1, c2, r2} : null;
	}
	/** Their numbers as someone would write them: 'B2:D4', with the sheet if it is another one. */
	function numbersOf(items, sheet) {
		const known = items.map(({_f}) => _f).filter(Boolean);
		if (!known.length)
			return "";
		const inOne = known.every((one) => one.sheet === known[0].sheet) && together(known);
		return (inOne ? [Object.assign(inOne, {sheet: known[0].sheet})] : known).map((one) => one.sheet === sheet.getName() ? nameOf(one) : AscCommon.parserHelp.get3DRef(one.sheet, nameOf(one))).join(",");
	}
	function placesOf(items) {
		const places = items.map(({sqRef}) => sqRef), inOne = together(places);
		return (inOne ? [inOne] : places).map(nameOf).join(",");
	}

	/** Cells of this file, with the name of their sheet, or null. One range only. */
	function read(api, text) {
		const full = Daftar["fullCells"](api, text);
		return full ? ranges.getRange3D(full) : null;
	}
	/**
	 * Which numbers go where.
	 * @returns {{problem: string|null, numbers: object, place: object}} problem: 'cells' no such cells, 'line' the places are not in one row or column,
	 *   'count' there must be as many rows or columns of numbers as places
	 */
	function readBoth(api, numbersText, placeText) {
		const numbers = read(api, numbersText), place = read(api, placeText);
		if (!numbers || !place || place.sheet !== sheetOf(api).getName())
			return {problem: "cells"};
		const code = Group.prototype.isValidDataRef(numbers, place), {ID} = Asc.c_oAscError;
		return {problem: !code ? null : ID.SingleColumnOrRowError === code ? "line" : ID.LocationOrDataRangeError === code ? "count" : "cells", numbers, place};
	}
	/** The little charts for them, as the engine shares the numbers out: by rows, or else by columns. */
	function shareOut(sheet, numbers, place) {
		const group = new Group();
		group.worksheet = sheet;
		group.setSparklinesFromRange(numbers, place, false);
		group.arrSparklines.forEach(({sqRef}) => sqRef.setAbs(false, false, false, false)); // Excel writes no $ here
		return group.arrSparklines;
	}

	// ---- changes ----

	/** In one step that can be undone. @param {object[]} places  the cells that it is about */
	function change(api, places, act) {
		const all = new Asc.Range(places[0].c1, places[0].r1, places[0].c2, places[0].r2);
		places.forEach((place) => all.union2(place));
		Daftar["changeCells"](api, all, act);
		const view = api.wb.getWorksheet();
		view.cleanSelection();
		view.updateSelectionWithSparklines();
	}
	/** A group instead of what is at its places and at those of `old`. */
	function put(sheet, look, items, old) {
		const group = new Group(true);
		[...old, ...items].forEach(({sqRef}) => sheet.removeSparklines(sqRef));
		group.setWorksheet(sheet);
		group.set(look);
		group.setSparklines(items, true);
		sheet.addSparklineGroups(group);
	}

	/** What someone may want to see, and where: the chosen numbers, and the cells beside them. Without numbers the place is what is chosen. {numbers, place} */
	Daftar["sparklinesFor"] = function (api) {
		const sheet = sheetOf(api), chosen = sheet.selectionRange.getLast(), whole = new Asc.Range(0, 0, Math.max(sheet.getColsCount() - 1, 0), Math.max(sheet.getRowsCount() - 1, 0));
		const used = chosen.intersectionSimple(whole), rows = new Set(), columns = new Set();
		if (used)
			sheet.getRange3(used.r1, used.c1, used.r2, used.c2)._foreachNoEmpty(function (cell, row, column) {
				if (null !== cell.getNumberValue()) {
					rows.add(row);
					columns.add(column);
				}
			});
		if (!rows.size || 1 === areaOf(chosen)) {
			const isLine = (chosen.c1 === chosen.c2 || chosen.r1 === chosen.r2) && areaOf(chosen) <= MOST;
			return {"numbers": "", "place": nameOf(isLine ? chosen : {c1: chosen.c1, r1: chosen.r1, c2: chosen.c1, r2: chosen.r1})};
		}
		const numbers = {c1: Math.min(...columns), r1: Math.min(...rows), c2: used.c2, r2: used.r2}; // without the names above and beside them
		const isColumn = numbers.c1 === numbers.c2, place = isColumn ? {c1: numbers.c1, c2: numbers.c1, r1: numbers.r2 + 1, r2: numbers.r2 + 1} : {c1: numbers.c2 + 1, c2: numbers.c2 + 1, r1: numbers.r1, r2: numbers.r2};
		const hasRoom = place.c1 <= AscCommon.gc_nMaxCol0 && place.r1 <= AscCommon.gc_nMaxRow0;
		return {"numbers": nameOf(numbers), "place": hasRoom ? nameOf(place) : ""};
	};
	/** What is wrong with them: see readBoth(). null: nothing. */
	Daftar["sparklineProblem"] = (api, numbers, place) => readBoth(api, numbers, place).problem;
	/** @param {'line'|'column'|'winLoss'} type */
	Daftar["addSparklines"] = function (api, type, numbersText, placeText) {
		const {numbers, place} = readBoth(api, numbersText, placeText), sheet = sheetOf(api), look = new Group();
		look.default();
		look.type = TYPES.indexOf(type);
		look.displayEmptyCellsAs = GAPS.indexOf("gap"); // as Excel begins
		change(api, [place], () => put(sheet, look, shareOut(sheet, numbers, place), []));
	};

	/** What is among the chosen cells: the little charts in the order of reading, and the groups that they belong to. */
	function chosenOnes(sheet) {
		const {ranges: parts} = sheet.selectionRange, isChosen = ({sqRef}) => parts.some((part) => part.contains(sqRef.c1, sqRef.r1));
		const groups = sheet.aSparklineGroups.filter(({arrSparklines}) => arrSparklines.some(isChosen));
		const chosen = groups.flatMap(({arrSparklines}) => arrSparklines.filter(isChosen)).sort((a, b) => a.sqRef.r1 - b.sqRef.r1 || a.sqRef.c1 - b.sqRef.c1);
		return {chosen, groups};
	}
	function designOf(group) {
		for (let i = 0; i < DESIGNS; i++) {
			const look = new Group();
			look.asc_setStyle(i);
			if (group._isEqualStyle(look))
				return i;
		}
		return -1;
	}

	/**
	 * All about the group at the active cell, or null.
	 * numbers, places: like 'B2:D4', or several with commas. here: the numbers of the one in this cell. isApart: its places are not beside each other.
	 * canJoin: ones of several groups are chosen. canSplit: a chosen one is not alone. design: the number of its ready-made colours, or -1.
	 * points, colours: by high, low, first, last, negative, markers. smallest, largest: {kind: 'each'|'same'|'own', number}
	 */
	Daftar["sparklines"] = function (api) {
		const group = groupHere(api);
		if (!group)
			return null;
		const sheet = sheetOf(api), {row, col} = sheet.selectionRange.activeCell, items = group.arrSparklines, places = placesOf(items), points = {}, colours = {};
		for (const key of Object.keys(POINTS)) {
			points[key] = Boolean(POINTS[key].isOn(group));
			colours[key] = Daftar["hexOf"](POINTS[key].colour(group));
		}
		const {chosen, groups} = chosenOnes(sheet);
		return {
			"type": TYPES[group.type || 0], "numbers": numbersOf(items, sheet), "places": places, "here": numbersOf([items[group.contains(col, row)]], sheet), "isApart": places.includes(","),
			"canJoin": groups.length > 1, "canSplit": groups.some(({arrSparklines}) => arrSparklines.length > 1) && chosen.length > 0, "design": designOf(group),
			"weight": group.lineWeight, "colour": Daftar["hexOf"](group.colorSeries), "points": points, "colours": colours,
			"hasAxis": Boolean(group.displayXAxis), "isFromRight": Boolean(group.rightToLeft), "hasHidden": Boolean(group.displayHidden), "gaps": GAPS[group.displayEmptyCellsAs || 0],
			"smallest": {"kind": LIMITS[group.minAxisType || 0], "number": group.manualMin}, "largest": {"kind": LIMITS[group.maxAxisType || 0], "number": group.manualMax}
		};
	};
	/** Little pictures of all ready-made colours, as addresses. */
	Daftar["sparklineDesigns"] = (api) => groupHere(api).asc_getStyles().slice(0, DESIGNS);

	const toColour = (hex) => new AscCommonExcel.RgbColor(parseInt(hex, 16));
	const LOOKS = {
		"type": (look, type) => { look.type = TYPES.indexOf(type); },
		"weight": (look, points) => { look.lineWeight = points; },
		"colour": (look, hex) => { look.colorSeries = toColour(hex); },
		"design": (look, number) => look.asc_setStyle(number),
		"points": (look, points) => Object.keys(points).forEach((key) => POINTS[key].show(look, points[key])),
		"colours": (look, colours) => Object.keys(colours).forEach((key) => POINTS[key].paint(look, toColour(colours[key]))),
		"hasAxis": (look, isOn) => { look.displayXAxis = isOn; },
		"isFromRight": (look, isOn) => { look.rightToLeft = isOn; },
		"hasHidden": (look, isOn) => { look.displayHidden = isOn; },
		"gaps": (look, kind) => { look.displayEmptyCellsAs = GAPS.indexOf(kind); },
		"smallest": function (look, limit) {
			look.minAxisType = LIMITS.indexOf(limit["kind"]);
			look.manualMin = limit["number"];
		},
		"largest": function (look, limit) {
			look.maxAxisType = LIMITS.indexOf(limit["kind"]);
			look.manualMax = limit["number"];
		}
	};
	const placesIn = (items) => items.map(({sqRef}) => sqRef);
	/** @param {object} wanted  what is to be another way, with the names of sparklines(). The whole group gets it, in one step to undo */
	Daftar["changeSparklines"] = function (api, wanted) {
		const group = groupHere(api), look = new Group(); // what is null in it stays as it is
		Object.keys(wanted).forEach((key) => LOOKS[key](look, wanted[key]));
		change(api, placesIn(group.arrSparklines), () => group.set(look));
	};
	/** Other numbers or other places for the whole group. @returns {string|null} what is wrong: see readBoth() */
	Daftar["moveSparklines"] = function (api, numbersText, placeText) {
		const {problem, numbers, place} = readBoth(api, numbersText, placeText), sheet = sheetOf(api), group = groupHere(api);
		if (!problem)
			change(api, [...placesIn(group.arrSparklines), place], () => put(sheet, group, shareOut(sheet, numbers, place), group.arrSparklines.slice()));
		return problem;
	};
	/** Other numbers for the one at the active cell. */
	Daftar["moveSparkline"] = function (api, numbersText) {
		const {row, col} = sheetOf(api).selectionRange.activeCell, {problem, numbers, place} = readBoth(api, numbersText, nameOf({c1: col, r1: row, c2: col, r2: row})), group = groupHere(api);
		if (!problem) {
			const [mine] = shareOut(sheetOf(api), numbers, place), here = group.contains(col, row);
			change(api, [mine.sqRef], () => group.setSparklines(group.arrSparklines.map((one, i) => i === here ? mine : one.clone()), true, true));
		}
		return problem;
	};
	/** @param {boolean} isAll  the whole groups go, not only the chosen ones */
	Daftar["removeSparklines"] = function (api, isAll) {
		const sheet = sheetOf(api), {chosen, groups} = chosenOnes(sheet), places = placesIn(isAll ? groups.flatMap(({arrSparklines}) => arrSparklines) : chosen);
		change(api, places, () => places.forEach((place) => sheet.removeSparklines(place)));
	};
	/** All chosen ones become one group, which looks like the one at the active cell. */
	Daftar["joinSparklines"] = function (api) {
		const sheet = sheetOf(api), group = groupHere(api), items = chosenOnes(sheet).chosen.map((one) => one.clone());
		change(api, placesIn(items), () => put(sheet, group, items, []));
	};
	/** Each of the chosen ones is on its own from now on. */
	Daftar["splitSparklines"] = function (api) {
		const sheet = sheetOf(api), {groups} = chosenOnes(sheet), {ranges: parts} = sheet.selectionRange, own = [];
		for (const group of groups)
			for (const one of group.arrSparklines)
				if (group.arrSparklines.length > 1 && parts.some((part) => part.contains(one.sqRef.c1, one.sqRef.r1)))
					own.push({group, one: one.clone()});
		change(api, placesIn(own.map(({one}) => one)), () => own.forEach(({group, one}) => put(sheet, group, [one], [])));
	};
})();
