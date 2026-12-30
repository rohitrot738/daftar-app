// The filter of one column: of a table or a list with buttons in its first row, or of a field of a pivot table. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {AutoFiltersOptions, c_oAscAutoFilterTypes: WAYS, c_oAscCustomAutoFilter: RULE, c_oAscDynamicAutoFilter: PERIOD, c_oAscSortOptions: SORT} = Asc;
	/** What a rule asks, by the engine's numbers. */
	const RULES = [["is", RULE.equals], ["isNot", RULE.doesNotEqual], ["more", RULE.isGreaterThan], ["atLeast", RULE.isGreaterThanOrEqualTo], ["less", RULE.isLessThan], ["atMost", RULE.isLessThanOrEqualTo], ["begins", RULE.beginsWith], ["beginsNot", RULE.doesNotBeginWith], ["ends", RULE.endsWith], ["endsNot", RULE.doesNotEndWith], ["contains", RULE.contains], ["containsNot", RULE.doesNotContain]];
	const PERIODS = [["aboveAverage", PERIOD.aboveAverage], ["belowAverage", PERIOD.belowAverage], ["today", PERIOD.today], ["yesterday", PERIOD.yesterday], ["tomorrow", PERIOD.tomorrow], ["thisWeek", PERIOD.thisWeek], ["lastWeek", PERIOD.lastWeek], ["nextWeek", PERIOD.nextWeek], ["thisMonth", PERIOD.thisMonth], ["lastMonth", PERIOD.lastMonth], ["nextMonth", PERIOD.nextMonth], ["thisQuarter", PERIOD.thisQuarter], ["lastQuarter", PERIOD.lastQuarter], ["nextQuarter", PERIOD.nextQuarter], ["thisYear", PERIOD.thisYear], ["lastYear", PERIOD.lastYear], ["nextYear", PERIOD.nextYear], ["untilToday", PERIOD.yearToDate],
		["month1", PERIOD.m1], ["month2", PERIOD.m2], ["month3", PERIOD.m3], ["month4", PERIOD.m4], ["month5", PERIOD.m5], ["month6", PERIOD.m6], ["month7", PERIOD.m7], ["month8", PERIOD.m8], ["month9", PERIOD.m9], ["month10", PERIOD.m10], ["month11", PERIOD.m11], ["month12", PERIOD.m12], ["quarter1", PERIOD.q1], ["quarter2", PERIOD.q2], ["quarter3", PERIOD.q3], ["quarter4", PERIOD.q4]];
	const nameIn = (list, type) => (list.find(([, one]) => one === type) || [null])[0], typeIn = (list, name) => list.find(([one]) => one === name)[1];

	const sheetOf = (api) => api.wbModel.getActiveWs();
	/** The column that is asked about: {sheet: its id, pivot: the id of a pivot table, field} or {sheet, table: the name of a table or null, column: on the sheet} */
	let place = null;
	/** The answer, as long as nothing has changed. */
	let known = {options: null, answer: null};
	const keepKnown = Daftar["createKeeper"](), keepCounted = Daftar["createKeeper"]();

	const pivotOf = (api) => api.wbModel.getPivotTableById(place.pivot);
	/** The engine's own words about the filter at that place, or null when it is not there any more. */
	function askEngine(api) {
		const sheet = place && sheetOf(api);
		if (!sheet || sheet.getId() !== place.sheet)
			return null;
		if (place.pivot) {
			const pivot = pivotOf(api), options = new AutoFiltersOptions();
			if (!pivot || !pivot.asc_getPivotFields()[place.field])
				return null;
			pivot.checkPivotFieldItems(place.field);
			pivot.fillAutoFiltersOptions(options, place.field);
			return options.asc_getValues() ? options : null;
		}
		const at = place.table === null ? null : sheet.TableParts.findIndex((table) => table.DisplayName === place.table), filter = at === null ? sheet.AutoFilter : at < 0 ? null : sheet.TableParts[at].AutoFilter;
		return filter && filter.Ref.containsCol(place.column) ? sheet.autoFilters.getAutoFiltersOptions(sheet, {id: at, colId: place.column - filter.Ref.c1}) : null;
	}

	/** From a button in the sheet: what it is for is remembered. @param options  as asc_onSetAFDialog gives them */
	Daftar["takeFilter"] = function (api, options) {
		const sheet = sheetOf(api), cell = AscCommonExcel.g_oRangeCache.getAscRange(options.asc_getCellId()), field = options.asc_getPivotObj();
		if (field)
			place = {sheet: sheet.getId(), pivot: sheet.getPivotTable(cell.c1, cell.r1).Get_Id(), field: field.asc_getPivotField()};
		else
			place = {sheet: sheet.getId(), table: options.asc_getDisplayName(), column: cell.c1};
	};
	/** The filter of a field of the pivot table at the chosen cell. */
	Daftar["filterPivot"] = function (api, index) {
		const sheet = sheetOf(api), {row, col} = sheet.selectionRange.activeCell;
		place = {sheet: sheet.getId(), pivot: sheet.getPivotTable(col, row).Get_Id(), field: index};
	};

	/** The table or the list with buttons that the chosen cell belongs to, or null. */
	function listHere(sheet) {
		const {row, col} = sheet.selectionRange.activeCell, table = sheet.TableParts.find((one) => one.Ref.contains(col, row)), list = table || sheet, filter = list.AutoFilter;
		return filter && filter.Ref && filter.Ref.containsCol(col) && list.AutoFilter.Ref.contains(col, row) ? {table, filter, column: col} : null;
	}
	/** The filter at the chosen cell: {isApplied, all, left}. all: how many rows its list has. left: how many of them are seen. null: there are no buttons. */
	Daftar["filterHere"] = function (api) {
		const sheet = sheetOf(api), here = listHere(sheet);
		if (!here)
			return null;
		const {filter, table} = here, {r1, r2, c1} = filter.Ref;
		return keepCounted([sheet.getId(), r1, r2, c1].join(), function () {
			const isApplied = (table || filter).isApplyAutoFilter();
			let left = r2 - r1;
			if (isApplied)
				for (let row = r1 + 1; row <= r2; row++)
					left -= sheet.getRowHidden(row) ? 1 : 0;
			return {"isApplied": isApplied, "all": r2 - r1, "left": left};
		});
	};
	/** The buttons of the list or table at the chosen cell come or go. */
	Daftar["toggleFilterButtons"] = function (api) {
		const info = api.asc_getCellInfo().asc_getAutoFilterInfo(), table = info.asc_getTableName(), isOn = info.asc_getIsAutoFilter();
		if (table || isOn)
			api.asc_changeAutoFilter(table, Asc.c_oAscChangeFilterOptions.filter, !isOn);
		else
			api.asc_addAutoFilter();
	};
	/** What has been changed since then is filtered, too. The engine itself would only hide more rows. */
	Daftar["filterAgain"] = function (api) {
		const {History} = AscCommon, sheet = sheetOf(api), {table, filter: {Ref: range}} = listHere(sheet);
		History.Create_NewPoint();
		History.StartTransaction();
		sheet.setRowHidden(false, range.r1 + 1, range.r2);
		// The engine puts the rows in order again by the first column that counts, and hands over the whole order in a place where nobody looks for it.
		const inOrder = AscCommonExcel.Worksheet.prototype._doSort;
		sheet._doSort = (rows, way, start, colour, guess, isAcross, unused, order) => inOrder.call(sheet, rows, null, null, null, null, order.ColumnSort, order);
		try {
			api.asc_reapplyAutoFilter(table ? table.DisplayName : null);
		} finally {
			delete sheet._doSort;
			History.EndTransaction();
		}
	};
	/** From now on it is about the column of the chosen cell. */
	Daftar["takeFilterHere"] = function (api) {
		const sheet = sheetOf(api), {table, column} = listHere(sheet);
		place = {sheet: sheet.getId(), table: table ? table.DisplayName : null, column};
	};

	// ---- what is filtered ----

	const hexOf = (colour) => colour ? [colour.asc_getR(), colour.asc_getG(), colour.asc_getB()].map((part) => ("0" + part.toString(16)).slice(-2)).join("").toUpperCase() : null;
	// Dates go to the engine as the number of their day, and come back as this country writes them.
	const DAY = 86400000, FIRST = 25569; // 1970-01-01 as Excel counts
	const toDay = (date) => String(Date.parse(date) / DAY + FIRST);
	function toDate(text) {
		const [month, day, year] = text.split(/\D+/); // the engine writes "2-11-2026" for 11 February, in every country
		return year ? year + "-" + month.padStart(2, "0") + "-" + day.padStart(2, "0") : text;
	}
	const WAY = {[WAYS.None]: "all", [WAYS.Filters]: "values", [WAYS.CustomFilters]: "rule", [WAYS.DynamicFilter]: "period", [WAYS.Top10]: "best", [WAYS.ColorFilter]: "colour"};
	function describe(api, options) {
		const filter = options.asc_getFilterObj(), field = options.asc_getPivotObj(), way = WAY[filter.asc_getType()], how = filter.asc_getFilter(), pivot = place.pivot ? pivotOf(api) : null, sort = options.asc_getSortState();
		return {
			"name": pivot ? pivot.getPivotFieldName(place.field) : options.asc_getColumnName() || options.asc_getSheetColumnName(), "isPivot": !!pivot, "isPage": !!field && field.asc_getIsPageFilter(), "takesMany": !field || !field.asc_getIsPageFilter() || field.asc_getIsMultipleItemSelectionAllowed(),
			"kind": options.asc_getIsDateFilter() ? "date" : options.asc_getIsTextFilter() || pivot ? "text" : "number", "way": way,
			"values": options.asc_getValues().map((value) => (value.asc_getIsDateFormat() ? {"text": value.asc_getText(), "isShown": value.asc_getVisible(), "year": value.asc_getYear(), "month": value.asc_getMonth(), "day": value.asc_getDay()} : {"text": value.asc_getText(), "isShown": value.asc_getVisible()})),
			"rules": way === "rule" ? how.asc_getCustomFilters().map((rule) => ({"is": nameIn(RULES, rule.asc_getOperator()), "value": options.asc_getIsDateFilter() ? toDate(String(rule.asc_getVal())) : String(rule.asc_getVal())})) : [], "isAnd": way === "rule" && !!how.asc_getAnd(),
			"period": way === "period" ? nameIn(PERIODS, how.asc_getType()) : null,
			"best": way === "best" ? {"count": how.asc_getVal(), "isTop": how.asc_getTop() !== false, "unit": field && field.asc_getIsTop10Sum() ? "sum" : how.asc_getPercent() ? "percent" : "items"} : null,
			"colour": way === "colour" ? {"isFont": how.asc_getCellColor() === false, "hex": hexOf(how.asc_getCColor())} : null,
			"cellColours": pivot ? [] : (options.asc_getColorsFill() || []).map(hexOf), "fontColours": pivot ? [] : (options.asc_getColorsFont() || []).map(hexOf),
			"sort": sort === SORT.Ascending ? "up" : sort === SORT.Descending ? "down" : null,
			"sums": field ? field.asc_getDataFields().slice(1) : [], "by": field ? field.asc_getDataFieldIndexFilter() - 1 : -1, "sortBy": field ? field.asc_getDataFieldIndexSorting() - 1 : -1
		};
	}
	/** All about it, or null. "by": which sum of the pivot table a rule looks at, −1 for the names themselves. */
	Daftar["filter"] = function (api) {
		if (!place)
			return null;
		known = keepKnown(JSON.stringify([place, sheetOf(api).getId()]), function () {
			const options = askEngine(api);
			return {options, answer: options && describe(api, options)};
		});
		return known.answer;
	};

	// ---- another filter ----

	function toColour(hex) {
		const colour = new Asc.asc_CColor(), at = (i) => parseInt(hex.slice(i, i + 2), 16);
		colour.asc_putR(at(0));
		colour.asc_putG(at(2));
		colour.asc_putB(at(4));
		return colour;
	}
	function filterWith(type, wanted, hasDates) {
		const filter = new Asc.AutoFilterObj();
		filter.asc_setType(type);
		if (type === WAYS.CustomFilters) {
			const rules = new Asc.CustomFilters();
			rules.asc_setCustomFilters(wanted["rules"].map(({["is"]: is, ["value"]: value}) => new Asc.CustomFilter(typeIn(RULES, is), hasDates ? toDay(value) : value)));
			rules.asc_setAnd(!!wanted["isAnd"]);
			filter.asc_setFilter(rules);
		} else if (type === WAYS.DynamicFilter) {
			const period = new Asc.DynamicFilter();
			period.asc_setType(typeIn(PERIODS, wanted["period"]));
			filter.asc_setFilter(period);
		} else if (type === WAYS.Top10) {
			const best = new Asc.Top10(), {["count"]: count, ["isTop"]: isTop, ["unit"]: unit} = wanted["best"];
			best.asc_setVal(count);
			best.asc_setTop(isTop);
			best.asc_setPercent(unit === "percent");
			filter.asc_setFilter(best);
		} else if (type === WAYS.ColorFilter) {
			const colour = new Asc.ColorFilter(), {["isFont"]: isFont, ["hex"]: hex} = wanted["colour"];
			colour.asc_setCellColor(isFont ? false : null);
			colour.asc_setCColor(hex === null ? null : toColour(hex));
			filter.asc_setFilter(colour);
		}
		return filter;
	}
	/**
	 * One of {shown: numbers of the values that stay, takesMany}, {rules, isAnd, by}, {period}, {best, by} and {colour}. What is meant by them is in filter().
	 * null: everything is there again.
	 */
	Daftar["setFilter"] = function (api, wanted) {
		const {options} = known, pivot = place.pivot ? pivotOf(api) : null, shown = wanted && wanted["shown"];
		if (!wanted || (shown && shown.length === options.asc_getValues().length)) {
			if (pivot)
				pivot.removeFiltersWithLock(api, [place.field], false);
			else
				api.asc_clearFilterColumn(options.asc_getCellId(), options.asc_getDisplayName());
			return;
		}
		options.asc_setFilterObj(filterWith(shown ? WAYS.Filters : wanted["rules"] ? WAYS.CustomFilters : wanted["period"] ? WAYS.DynamicFilter : wanted["best"] ? WAYS.Top10 : WAYS.ColorFilter, wanted, options.asc_getIsDateFilter() && !(wanted["by"] >= 0)));
		if (shown)
			options.asc_getValues().forEach(function (value, i) {
				value.asc_setVisible(shown.includes(i));
				if (value.asc_getIsDateFormat())
					value.asc_setDateTimeGrouping(value.hour || value.minute || value.second ? Asc.EDateTimeGroup.datetimegroupSecond : Asc.EDateTimeGroup.datetimegroupDay); // the engine means the whole year
			});
		if (!pivot) {
			api.asc_applyAutoFilter(options);
			return;
		}
		const field = options.asc_getPivotObj();
		field.asc_setDataFieldIndexFilter((wanted["by"] ?? -1) + 1);
		field.asc_setIsTop10Sum(!!wanted["best"] && wanted["best"]["unit"] === "sum");
		if (wanted["takesMany"] !== undefined)
			field.asc_setIsMultipleItemSelectionAllowed(wanted["takesMany"]);
		pivot.filterByFieldIndex(api, options, place.field, false);
	};
	/** way: 'up' | 'down' */
	Daftar["sortFiltered"] = function (api, way) {
		const {options} = known, type = way === "up" ? SORT.Ascending : SORT.Descending;
		if (place.pivot)
			pivotOf(api).sortByFieldIndex(api, place.field, type, -1);
		else
			api.asc_sortColFilter(type, options.asc_getCellId(), options.asc_getDisplayName(), undefined, true);
	};
})();
