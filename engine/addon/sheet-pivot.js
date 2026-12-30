// Pivot tables: what is in one, and every way to change it. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const VALUES = AscCommonExcel.st_VALUES; // the "field" that stands where the names of several sums stand
	const KINDS = ["text", "number", "date"]; // by the engine's numbers
	const COUNTS = ["", "average", "numbers", "count", "most", "least", "product", "spread", "spreadAll", "sum", "variance", "varianceAll"];
	const SHOWN = ["plain", "difference", "percentOf", "percentMore", "running", "ofRow", "ofColumn", "ofTotal", "index", "ofParent", "ofParentRow", "ofParentColumn", "runningPercent", "rankDown", "rankUp"];
	/** What one field can be summed up by below its own items: the name here and the engine's. */
	const SUBTOTALS = [["sum", Asc.c_oAscItemType.Sum], ["count", Asc.c_oAscItemType.CountA], ["average", Asc.c_oAscItemType.Avg], ["most", Asc.c_oAscItemType.Max], ["least", Asc.c_oAscItemType.Min], ["product", Asc.c_oAscItemType.Product], ["numbers", Asc.c_oAscItemType.Count], ["spread", Asc.c_oAscItemType.StdDev], ["spreadAll", Asc.c_oAscItemType.StdDevP], ["variance", Asc.c_oAscItemType.Var], ["varianceAll", Asc.c_oAscItemType.VarP]];
	const PREVIOUS = AscCommonExcel.st_BASE_ITEM_PREV, NEXT = AscCommonExcel.st_BASE_ITEM_NEXT;

	/** The names that a value gets by itself, %1 being its field. The app translates them. */
	const NAMES = ["", "Average of %1", "Numbers of %1", "Count of %1", "Max of %1", "Min of %1", "Product of %1", "StdDev of %1", "StdDevp of %1", "Sum of %1", "Var of %1", "Varp of %1"];
	const nameFor = (pivot, by, index) => AscCommon.translateManager.getValue(NAMES[by]).replace("%1", pivot.getPivotFieldName(index));
	// The engine puts such a name together from an English word and the field, and then a number right behind it.
	Asc.CT_pivotTableDefinition.prototype.getNewDataFieldName = function (value, index) {
		const name = nameFor(this, value.subtotal, index);
		let free = name, number = 1;
		while (this.dataFields.checkDuplicateName(free))
			free = name + " " + (++number);
		return free;
	};
	/** Whether nobody has given this value a name of its own. */
	const isNamedByItself = (pivot, value) => value.asc_getName().replace(/ \d+$/, "") === nameFor(pivot, value.asc_getSubtotal(), value.asc_getIndex());

	const sheetOf = (api) => api.wbModel.getActiveWs();
	function pivotHere(api) {
		const sheet = sheetOf(api), {row, col} = sheet.selectionRange.activeCell;
		return sheet.getPivotTable(col, row);
	}
	const without = (name) => name.replace(/\$/g, "");

	// ---- a new one ----

	/** The cells around the chosen ones, as the engine takes them: with their sheet. A table goes by its name. */
	Daftar["pivotCells"] = function (api) {
		const options = api.asc_getAddPivotTableOptions();
		return options ? without(options.asc_getRange()) : "";
	};
	/** Cells or a name, as somebody writes them, for the engine. null: neither. */
	function sourceOf(api, text) {
		const name = text.trim();
		return Daftar["fullCells"](api, name) || (Asc.CT_pivotTableDefinition.prototype.isValidDataRef(name) ? name : null);
	}
	/**
	 * Why there can't be one. 'cells': these are none, or one row alone. 'names': a column has no name on top. 'place': no cell for it. null: there can.
	 * @param {string | null} place  null: on a sheet of its own
	 */
	Daftar["pivotProblem"] = function (api, cells, place) {
		const source = sourceOf(api, cells);
		if (!source)
			return "cells";
		if (!Asc.CT_pivotTableDefinition.prototype.isValidDataRef(source))
			return "names";
		return place === null || Daftar["fullCells"](api, place) ? null : "place";
	};
	Daftar["addPivot"] = function (api, cells, place) {
		const source = sourceOf(api, cells);
		if (place === null)
			api.asc_insertPivotNewWorksheet(source, api.asc_createSheetName());
		else
			api.asc_insertPivotExistingWorksheet(source, Daftar["fullCells"](api, place), false);
	};

	// ---- what is in it ----

	const indexes = (fields) => (fields || []).map((field) => field.asc_getIndex());
	const AREAS = {"rows": (pivot) => pivot.asc_getRowFields(), "columns": (pivot) => pivot.asc_getColumnFields(), "filters": (pivot) => pivot.asc_getPageFields(), "values": (pivot) => pivot.asc_getDataFields()};
	const areaOf = (pivot, area) => AREAS[area](pivot) || [];

	/** Which field the chosen cell belongs to: {area, place}, or null. */
	function placeHere(api, pivot) {
		const info = api.asc_getPivotInfo();
		if (!info)
			return null;
		const places = {"filters": info.asc_getPageFieldIndex(), "rows": info.asc_getRowFieldIndex(), "columns": info.asc_getColFieldIndex(), "values": info.asc_getDataFieldIndex()};
		const area = Object.keys(places).find((area) => places[area] >= 0 && places[area] < areaOf(pivot, area).length);
		return area ? {"area": area, "place": places[area]} : null;
	}
	function layoutOf(pivot, fields) {
		const shown = fields.length ? fields : pivot.asc_getPivotFields();
		if (shown.every((field) => field.asc_getCompact() && field.asc_getOutline()))
			return "compact";
		if (shown.every((field) => field.asc_getOutline()))
			return "outline";
		return shown.every((field) => !field.asc_getOutline()) ? "table" : "mixed";
	}
	function totalsOf(fields) {
		if (fields.every((field) => !field.asc_getDefaultSubtotal()))
			return "none";
		return fields.every((field) => field.asc_getSubtotalTop()) ? "top" : "bottom";
	}

	/** Everything about the one at the chosen cell, or null. A field is meant by its number, the place where it stands in its area by "place". */
	Daftar["pivot"] = function (api) {
		const pivot = pivotHere(api);
		if (!pivot)
			return null;
		const look = pivot.asc_getStyleInfo(), fields = pivot.asc_getPivotFields(), sources = pivot.asc_getCacheFields(), rows = indexes(pivot.asc_getRowFields()), columns = indexes(pivot.asc_getColumnFields());
		const inside = rows.concat(columns).filter((index) => index !== VALUES).map((index) => fields[index]), values = pivot.asc_getDataFields() || [];
		return {
			"name": pivot.asc_getName(), "title": pivot.asc_getTitle() || "", "words": pivot.asc_getDescription() || "", "cells": without(pivot.asc_getDataRef()), "isWhole": pivot.checkPivotUnderlyingData(),
			"design": look ? look.asc_getName() : null, "heads": !!look && look.asc_getShowRowHeaders(), "topHeads": !!look && look.asc_getShowColHeaders(), "bandedRows": !!look && look.asc_getShowRowStripes(), "bandedColumns": !!look && look.asc_getShowColStripes(),
			"totalRows": pivot.asc_getColGrandTotals(), "totalColumns": pivot.asc_getRowGrandTotals(), "layout": layoutOf(pivot, inside), "subtotals": totalsOf(inside.length ? inside : fields),
			"hasBlanks": inside.some((field) => field.asc_getInsertBlankRow()), "repeats": inside.length > 0 && inside.every((field) => field.asc_getFillDownLabelsDefault()), "hasButtons": pivot.asc_getShowHeaders(),
			"fields": fields.map((field, i) => ({
				"name": pivot.getPivotFieldName(i), "source": sources[i].asc_getName(), "kind": KINDS[pivot.asc_getFieldGroupType(i)], "isUsed": rows.includes(i) || columns.includes(i) || indexes(pivot.asc_getPageFields()).includes(i) || indexes(values).includes(i)
			})),
			"rows": rows, "columns": columns, "filters": indexes(pivot.asc_getPageFields()),
			"values": values.map((value) => ({
				"field": value.asc_getIndex(), "name": value.asc_getName(), "by": COUNTS[value.asc_getSubtotal()], "shown": SHOWN[value.asc_getShowDataAs()], "against": value.asc_getBaseField(),
				"item": value.asc_getBaseItem() === PREVIOUS ? "previous" : value.asc_getBaseItem() === NEXT ? "next" : value.asc_getBaseItem(), "code": value.asc_getNumFormat()
			})),
			"here": placeHere(api, pivot), "canOpen": !!api.asc_getPivotInfo()?.asc_canExpandCollapse(), "hasDetails": !!api.asc_getPivotInfo()?.asc_showDetails()
		};
	};
	/** What can stand in a field: the items that a sum can be compared with. [{name, item}] */
	Daftar["pivotItems"] = function (api, index) {
		const pivot = pivotHere(api);
		pivot.checkPivotFieldItems(index);
		return pivot.asc_getPivotFields()[index].asc_getBaseItemObject(pivot.asc_getCacheFields()[index]).slice(2).map((item) => ({"name": item["name"], "item": item["baseItem"]}));
	};
	/** More about a field in rows or columns. */
	Daftar["pivotField"] = function (api, index) {
		const pivot = pivotHere(api), field = pivot && pivot.asc_getPivotFields()[index];
		if (!field)
			return null;
		const own = field.asc_getSubtotals(false), sorted = field.getSortVal(), by = field.getSortDataIndex();
		return {
			"name": pivot.getPivotFieldName(index), "subtotals": !field.asc_getDefaultSubtotal() ? "none" : own.length ? "own" : "auto", "ownSubtotals": SUBTOTALS.filter(([, type]) => own.includes(type)).map(([name]) => name),
			"layout": layoutOf(pivot, [field]), "hasBlanks": field.asc_getInsertBlankRow(), "repeats": field.asc_getFillDownLabelsDefault(), "hasEmpty": field.asc_getShowAll(), "isClosed": field.asc_isAllHidden(), "code": field.asc_getNumFormat(),
			"sort": sorted === Asc.c_oAscSortOptions.Ascending ? "up" : sorted === Asc.c_oAscSortOptions.Descending ? "down" : "none", "sortBy": by >= 0 ? by : null, "isFiltered": pivot.hasFilter(index), "isGrouped": pivot.asc_getCacheFields()[index].hasGroup()
		};
	};

	// ---- which fields stand where ----

	/** Puts a field into an area, at its end. One that stood in rows, columns or filters leaves there. In values it is there once more. */
	Daftar["putPivotField"] = function (api, index, area) {
		const pivot = pivotHere(api);
		if (area === "values")
			pivot.asc_addDataField(api, index);
		else
			moveTo(api, pivot, index, undefined, area);
	};
	function moveTo(api, pivot, index, value, area) {
		if (area === "rows")
			pivot.asc_moveToRowField(api, index, value);
		else if (area === "columns")
			pivot.asc_moveToColField(api, index, value);
		else if (area === "filters")
			pivot.asc_moveToPageField(api, index, value);
		else
			pivot.asc_moveToDataField(api, index, value);
	}
	/** From one area into another. */
	Daftar["movePivotField"] = function (api, from, place, to) {
		const pivot = pivotHere(api);
		moveTo(api, pivot, areaOf(pivot, from)[place].asc_getIndex(), from === "values" ? place : undefined, to);
	};
	/** To another place in the same area. */
	Daftar["shiftPivotField"] = function (api, area, from, to) {
		const pivot = pivotHere(api);
		if (area === "rows")
			pivot.asc_moveRowField(api, from, to);
		else if (area === "columns")
			pivot.asc_moveColField(api, from, to);
		else if (area === "filters")
			pivot.asc_movePageField(api, from, to);
		else
			pivot.asc_moveDataField(api, from, to);
	};
	Daftar["removePivotField"] = function (api, area, place) {
		const pivot = pivotHere(api), index = areaOf(pivot, area)[place].asc_getIndex();
		if (area === "values")
			pivot.asc_removeDataField(api, index, place);
		else
			pivot.asc_removeNoDataField(api, index);
	};
	/** In or out, as with the ticks of Excel: numbers go to the values, all others to the rows. */
	Daftar["togglePivotField"] = function (api, index, isIn) {
		const pivot = pivotHere(api);
		if (isIn)
			pivot.asc_addField(api, index);
		else
			pivot.asc_removeField(api, index);
	};

	// ---- how it counts and looks ----

	/** What nobody asked for stays as it is. wanted: {name, by, shown, against, item, code} */
	Daftar["changePivotValue"] = function (api, place, wanted) {
		const pivot = pivotHere(api), next = new Asc.CT_DataField(), value = areaOf(pivot, "values")[place];
		if (wanted["name"])
			next.asc_setName(wanted["name"]);
		if (wanted["by"]) {
			next.asc_setSubtotal(COUNTS.indexOf(wanted["by"]));
			if (isNamedByItself(pivot, value))
				next.asc_setName(pivot.getNewDataFieldName(next, value.asc_getIndex()));
		}
		if (wanted["shown"])
			next.asc_setShowDataAs(SHOWN.indexOf(wanted["shown"]));
		if (wanted["against"] !== undefined)
			next.asc_setBaseField(wanted["against"]);
		if (wanted["item"] !== undefined)
			next.asc_setBaseItem(wanted["item"] === "previous" ? PREVIOUS : wanted["item"] === "next" ? NEXT : wanted["item"]);
		if (wanted["code"])
			next.asc_setNumFormat(wanted["code"]);
		value.asc_set(api, pivot, place, next);
	};
	function setLayout(next, layout) {
		next.asc_setCompact(layout === "compact");
		next.asc_setOutline(layout !== "table");
	}
	/** wanted: {name, subtotals: 'none' | 'auto' | [names], layout, hasBlanks, repeats, hasEmpty, code} */
	Daftar["changePivotField"] = function (api, index, wanted) {
		const pivot = pivotHere(api), next = new Asc.CT_PivotField(), {["subtotals"]: subtotals} = wanted;
		if (wanted["name"])
			next.asc_setName(wanted["name"]);
		if (subtotals) {
			next.asc_setDefaultSubtotal(subtotals !== "none");
			next.asc_setSubtotals(Array.isArray(subtotals) ? SUBTOTALS.filter(([name]) => subtotals.includes(name)).map(([, type]) => type) : []);
		}
		if (wanted["layout"])
			setLayout(next, wanted["layout"]);
		if (wanted["hasBlanks"] !== undefined)
			next.asc_setInsertBlankRow(wanted["hasBlanks"]);
		if (wanted["repeats"] !== undefined)
			next.asc_setFillDownLabelsDefault(wanted["repeats"]);
		if (wanted["hasEmpty"] !== undefined)
			next.asc_setShowAll(wanted["hasEmpty"]);
		if (wanted["code"])
			next.asc_setNumFormat(wanted["code"]);
		pivot.asc_getPivotFields()[index].asc_set(api, pivot, index, next);
	};
	/** wanted: {name, title, words, cells, totalRows, totalColumns, layout, subtotals: 'none' | 'top' | 'bottom', hasBlanks, repeats, hasButtons} */
	Daftar["changePivot"] = function (api, wanted) {
		const pivot = pivotHere(api), next = new Asc.CT_pivotTableDefinition();
		if (wanted["name"])
			next.asc_setName(wanted["name"]);
		if (wanted["title"] !== undefined)
			next.asc_setTitle(wanted["title"]);
		if (wanted["words"] !== undefined)
			next.asc_setDescription(wanted["words"]);
		if (wanted["cells"])
			next.asc_setDataRef(sourceOf(api, wanted["cells"]));
		if (wanted["totalRows"] !== undefined)
			next.asc_setColGrandTotals(wanted["totalRows"]);
		if (wanted["totalColumns"] !== undefined)
			next.asc_setRowGrandTotals(wanted["totalColumns"]);
		if (wanted["layout"])
			setLayout(next, wanted["layout"]);
		if (wanted["subtotals"]) {
			next.asc_setDefaultSubtotal(wanted["subtotals"] !== "none");
			if (wanted["subtotals"] !== "none")
				next.asc_setSubtotalTop(wanted["subtotals"] === "top");
		}
		if (wanted["hasBlanks"] !== undefined)
			next.asc_setInsertBlankRow(wanted["hasBlanks"]);
		if (wanted["repeats"] !== undefined)
			next.asc_setFillDownLabelsDefault(wanted["repeats"]);
		if (wanted["hasButtons"] !== undefined)
			next.asc_setShowHeaders(wanted["hasButtons"]);
		pivot.asc_set(api, next);
	};
	/** How it looks. A file may say nothing about that. */
	function lookOf(pivot) {
		if (!pivot.pivotTableStyleInfo)
			pivot.pivotTableStyleInfo = new Asc.CT_PivotTableStyle();
		return pivot.pivotTableStyleInfo;
	}
	/** wanted: {design, heads, topHeads, bandedRows, bandedColumns} */
	Daftar["changePivotLook"] = function (api, wanted) {
		const pivot = pivotHere(api), look = lookOf(pivot);
		if (wanted["design"] !== undefined)
			look.asc_setName(api, pivot, wanted["design"]);
		if (wanted["heads"] !== undefined)
			look.asc_setShowRowHeaders(api, pivot, wanted["heads"]);
		if (wanted["topHeads"] !== undefined)
			look.asc_setShowColHeaders(api, pivot, wanted["topHeads"]);
		if (wanted["bandedRows"] !== undefined)
			look.asc_setShowRowStripes(api, pivot, wanted["bandedRows"]);
		if (wanted["bandedColumns"] !== undefined)
			look.asc_setShowColStripes(api, pivot, wanted["bandedColumns"]);
	};

	/** The names of all designs for pivot tables, those of the file first. */
	Daftar["pivotDesigns"] = function (api) {
		const {CustomStyles, DefaultStylesPivot} = api.wbModel.TableStyles;
		return [...Object.keys(CustomStyles).filter((name) => CustomStyles[name].pivot), ...Object.keys(DefaultStylesPivot)];
	};
	/** The address of a little picture of one of them. */
	Daftar["pivotPicture"] = function (api, name) {
		const {CustomStyles, DefaultStylesPivot} = api.wbModel.TableStyles, pivot = pivotHere(api), canvas = document.createElement("canvas"), sharp = (size) => AscCommon.AscBrowser.convertToRetinaValue(size, true);
		canvas.width = sharp(72);
		canvas.height = sharp(56);
		lookOf(pivot);
		const context = new Asc.DrawingContext({canvas: canvas, units: 0, fmgrGraphics: api.wb.fmgrGraphics, font: api.wb.m_oFont});
		api.wb._drawTableStyle(context, CustomStyles[name] || DefaultStylesPivot[name], null, pivot, {w: canvas.width, h: canvas.height, row: 8, col: 5});
		return canvas.toDataURL();
	};

	// ---- its numbers ----

	/** @param {boolean} isAll  every one of the file */
	Daftar["refreshPivot"] = function (api, isAll) {
		if (isAll)
			api.asc_refreshAllPivots();
		else
			pivotHere(api).asc_refresh(api);
	};
	/** way: 'up' | 'down' | 'none'. value: the place of the value that it goes by, or null for the names themselves */
	Daftar["sortPivot"] = function (api, index, way, value) {
		pivotHere(api).sortByFieldIndex(api, index, way === "up" ? Asc.c_oAscSortOptions.Ascending : way === "down" ? Asc.c_oAscSortOptions.Descending : null, value === null ? -1 : value);
	};
	/** Shows or hides what stands below the items of a field. */
	Daftar["openPivotField"] = function (api, index, isOpen) {
		pivotHere(api).setVisibleField(api, isOpen, index);
	};
	/** The same for the item in the chosen cell alone: closed when it is open, open when it is closed. */
	Daftar["openPivotItem"] = function (api) {
		const {row, col} = sheetOf(api).selectionRange.activeCell;
		pivotHere(api).toggleExpandCollapseByActiveCell(api, row, col, false);
	};

	// ---- items in groups ----

	const PARTS = ["seconds", "minutes", "hours", "days", "months", "quarters", "years"]; // of a date, by the engine's numbers, from 1 on
	const isoOf = (time) => time ? new Date(time).toISOString().slice(0, 10) : "";
	const isGroup = (cache, item) => !!cache.containsGroup({[item.x]: 1}); // several items stand in it
	/**
	 * How a field in rows or columns is or could be grouped. kind 'date': by parts of the date, and by "step" days when these alone are among them. 'number': in steps.
	 * 'text': its items can be put together. "isGrouped": what there is can be taken apart again.
	 */
	Daftar["pivotGroup"] = function (api, index) {
		const pivot = pivotHere(api), field = pivot && pivot.asc_getPivotFields()[index];
		if (!field)
			return null;
		pivot.checkPivotFieldItems(index);
		const base = pivot.getGroupBase(index), known = pivot.getGroupRangePr(base), cache = pivot.asc_getCacheFields()[index], items = field.getItems() || [];
		if (known || KINDS[pivot.getFieldGroupType(index)] !== "text") {
			const {rangePr: range, dateTypes: parts} = known || pivot.createGroupRangePr(base), isDate = !!parts;
			return {
				"kind": isDate ? "date" : "number", "isGrouped": !!known, "parts": (parts || []).map((part) => PARTS[part - 1]), "step": range.asc_getGroupInterval(), "items": [],
				"from": isDate ? isoOf(range.asc_getStartDate()) : String(range.asc_getStartNum()), "to": isDate ? isoOf(range.asc_getEndDate()) : String(range.asc_getEndNum())
			};
		}
		const some = items.map((item, i) => ({"name": item.getName(cache), "item": i, "isGroup": item.isData() && isGroup(cache, item), "isData": item.isData()})).filter((item) => item["isData"]);
		return {"kind": "text", "isGrouped": some.some((item) => item["isGroup"]), "parts": [], "step": 1, "from": "", "to": "", "items": some};
	};
	function layoutFor(pivot, index, items) {
		const layout = pivot.getLayoutsForGroup({activeCell: {row: 0, col: 0}, ranges: []}, {getGroupCellLayout: () => null}); // empty: the engine fills it from chosen cells
		layout.fld = index;
		items.forEach(function (item) { layout.groupMap[item] = 1; });
		return layout;
	}
	/** @param wanted  {parts, step, from, to} for dates, {step, from, to} for numbers, {items} for others. What isn't said stays. @returns the number of the field from now on */
	Daftar["groupPivot"] = function (api, index, wanted) {
		const pivot = pivotHere(api), base = pivot.getGroupBase(index), {["parts"]: parts, ["step"]: step, ["from"]: from, ["to"]: to, ["items"]: items} = wanted;
		if (items) {
			const layout = layoutFor(pivot, index, items), group = (isSure) => pivot.groupPivot(api, layout, isSure, () => group(true));
			group(false);
			return index;
		}
		const {rangePr, dateTypes} = pivot.getGroupRangePr(base) || pivot.createGroupRangePr(base), range = rangePr.clone();
		if (step !== undefined)
			range.asc_setGroupInterval(step);
		if (from !== undefined) {
			range.asc_setAutoStart(false);
			dateTypes ? range.asc_setStartDate(Date.parse(from)) : range.asc_setStartNum(Number(from));
		}
		if (to !== undefined) {
			range.asc_setAutoEnd(false);
			dateTypes ? range.asc_setEndDate(Date.parse(to)) : range.asc_setEndNum(Number(to));
		}
		// The engine compares the kinds. A field whose date stands in several parts has words now, but the last of these parts still knows that it is a date.
		const caches = pivot.asc_getCacheFields(), kind = range.getFieldGroupType(), known = pivot.getFieldGroupType(base) === kind ? base : caches.findIndex((cache, i) => cache.getGroupBase() === base && pivot.getFieldGroupType(i) === kind);
		const layout = layoutFor(pivot, known, []), types = dateTypes && (parts ? parts.map((part) => PARTS.indexOf(part) + 1) : dateTypes);
		const group = (isSure) => pivot.groupPivot(api, layout, isSure, () => group(true), range, types);
		group(false);
		return base;
	};
	/** Takes groups apart: these items, or everything when it is about steps. @returns as before */
	Daftar["ungroupPivot"] = function (api, index, items) {
		const pivot = pivotHere(api), base = pivot.getGroupBase(index), isRange = !!pivot.getGroupRangePr(base), below = pivot.asc_getCacheFields().findIndex((cache) => cache.getGroupPar() === index), before = pivot.asc_getPivotFields().length;
		const layout = layoutFor(pivot, index, items || []), ungroup = (isSure) => pivot.ungroupPivot(api, layout, isSure, () => ungroup(true));
		ungroup(false);
		return isRange ? base : pivotHere(api).asc_getPivotFields().length < before ? below : index;
	};

	Daftar["choosePivot"] = function (api) {
		pivotHere(api).asc_select(api);
	};
	Daftar["removePivot"] = function (api) {
		Daftar["choosePivot"](api);
		api.asc_emptyCells(Asc.c_oAscCleanOptions.All);
	};
	/** Takes every field out. The empty table stays. */
	Daftar["emptyPivot"] = function (api) {
		const pivot = pivotHere(api);
		api._changePivotWithLock(pivot, function () {
			pivot.asc_getPivotFields().forEach(function (field, i) {
				pivot.removeNoDataField(i, true);
				pivot.removeDataFieldAndReIndex(i, undefined, true);
			});
		});
	};
})();
