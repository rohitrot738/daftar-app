// Slicers: boxes on the sheet with a button for each value of a column of a table, or of a field of pivot tables. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const MM = 3; // so the engine calls them
	const EMU = 36000; // in a mm
	const WIDEST = 50.8, HIGHEST = 70.1, NARROWEST = 35, LOWEST = 45, GAP = 3; // of a new one: mm
	const NAME = /^SlicerStyle(Light|Other|Dark)(\d+)$/;

	const viewOf = (api) => api.wb.getWorksheet();
	const controllerOf = (api) => viewOf(api).objectRender.controller;

	// ---- a new one ----

	/** The table or the pivot table around the chosen cell. */
	function sourceRange(api) {
		const sheet = viewOf(api).model, {row, col} = sheet.selectionRange.activeCell, table = sheet.autoFilters.getTableByActiveCell(), pivot = sheet.getPivotTable(col, row);
		return table ? table.table.Ref : pivot ? pivot.getRange() : null;
	}

	/** Side by side below the table if there is room, so that its rows are seen at the same time, else in the middle of what is seen. */
	function putInPlace(api, views, range) {
		const view = viewOf(api), room = Daftar["seenOfSheet"](api), bottom = room.top + room.height;
		const columns = Math.min(views.length, Math.max(1, Math.floor((room.width - GAP) / (NARROWEST + GAP)))), rows = Math.ceil(views.length / columns);
		const width = Math.min(WIDEST, (room.width - GAP) / columns - GAP), below = range ? view.getCellTop(range.r2 + 1, MM) + GAP : 0;
		const heightFrom = (top) => (bottom - top) / rows - GAP, isBelow = below > room.top && heightFrom(below) >= LOWEST;
		const height = Math.max(LOWEST, Math.min(HIGHEST, heightFrom(isBelow ? below : room.top + GAP)));
		const left = room.left + (room.width - columns * (width + GAP) + GAP) / 2, top = isBelow ? below : Math.max(room.top + GAP, room.top + (room.height - rows * (height + GAP) + GAP) / 2);
		views.forEach(function (one, i) {
			const {xfrm} = one.spPr;
			xfrm.setOffX(left + i % columns * (width + GAP));
			xfrm.setOffY(top + Math.floor(i / columns) * (height + GAP));
			xfrm.setExtX(width);
			xfrm.setExtY(height);
			one.checkDrawingBaseCoords();
		});
	}

	/** Other programs show a drawing by the name that it has here. The engine gives none. */
	function nameView(view, name) {
		withProps(view).getCNvProps().setName(name); // its own setName() is about the slicer
	}
	function withProps(view) {
		if (!view.getCNvProps())
			view.setNvSpPr(new AscFormat.UniNvPr());
		return view;
	}

	/** @param {string[]} names  of columns, or of the fields of a pivot table: some of asc_beforeInsertSlicer() */
	Daftar["addSlicers"] = function (api, names) {
		const range = sourceRange(api), added = names.slice(); // the engine puts the names of the slicers in here
		History.Create_NewPoint();
		History.StartTransaction();
		viewOf(api).insertSlicers(added);
		const views = allOf(controllerOf(api).getDrawingArray()).filter((one) => added.includes(one.getName()));
		views.forEach((one) => nameView(one, one.getName()));
		putInPlace(api, views, range);
		History.EndTransaction();
		redraw(api);
	};
	function redraw(api) {
		controllerOf(api).startRecalculate();
		viewOf(api).setSelectionShape(true);
	}

	// ---- the chosen ones ----

	function allOf(drawings) {
		const views = [];
		drawings.forEach((one) => one.getAllSlicerViews(views));
		return views;
	}
	function chosenOf(api) {
		const {selection, selectedObjects} = controllerOf(api);
		return allOf(selection.groupSelection ? selection.groupSelection.selectedObjects : selectedObjects).filter((one) => one.getSlicer());
	}

	const isShown = (value) => value.asc_getVisible();
	/** All pivot tables that its field could rule, and whether it does. */
	function pivotsOf(cache) {
		const source = cache.getPivotCache();
		return source ? cache.wb.getPivotTablesByCache(source).map((pivot) => ({pivot, isRuled: cache.indexOfPivotTable(pivot.GetWS().getId(), pivot.asc_getName()) >= 0})) : [];
	}
	function describe(view) {
		const slicer = view.getSlicer(), cache = slicer.getCacheDefinition(), up = Asc.ST_tabularSlicerCacheSortOrder.Ascending;
		return {
			"name": slicer.name, "title": slicer.caption, "hasTitle": slicer.showCaption, "columns": slicer.columnCount, "buttonHeight": slicer.rowHeight / EMU, "buttonWidth": view.getButtonWidth() / EMU,
			"design": view.getStyleName(), "sort": slicer.getSortOrder() === up ? "up" : "down", "isFixed": !!slicer.lockedPosition,
			"hidesEmpty": slicer.getHideItemsWithNoData(), "marksEmpty": slicer.getIndicateItemsWithNoData(), "putsEmptyLast": slicer.getShowItemsWithNoDataLast(),
			"source": cache.getSourceName(), "formula": cache.name
		};
	}
	const keep = Daftar["createKeeper"]();
	/**
	 * All about the chosen ones, null: there is none. What they have in different ways is undefined. Lengths are in mm.
	 * Only for a single one: "values": {text, isShown, isEmpty}[], isEmpty: another filter hides all its rows. "pivots": {name, sheet, isRuled}[]
	 */
	Daftar["slicer"] = function (api) {
		const views = chosenOf(api);
		if (!views.length)
			return null;
		return keep(views.map((one) => one.Get_Id()).join(), function () {
			const [first, ...others] = views.map(describe), answer = Object.fromEntries(Object.entries(first).map(([key, value]) => [key, others.every((one) => one[key] === value) ? value : undefined]));
			answer["count"] = views.length;
			if (1 === views.length) {
				const cache = views[0].getSlicer().getCacheDefinition(), found = cache.getFilterValues();
				answer["values"] = (found ? found.values : []).map((value) => ({"text": value.asc_getText(), "isShown": isShown(value), "isEmpty": !!value.hiddenByOtherColumns}));
				answer["pivots"] = pivotsOf(cache).map(({pivot, isRuled}) => ({"name": pivot.asc_getName(), "sheet": pivot.GetWS().getName(), "isRuled": isRuled}));
			}
			return answer;
		});
	};

	const PUT = {
		"name": (one, name) => one.asc_setName(name), "title": (one, text) => one.asc_setCaption(text), "hasTitle": (one, is) => one.asc_setShowCaption(is), "columns": (one, count) => one.asc_setColumnCount(count),
		"buttonHeight": (one, mm) => one.asc_setRowHeight(Math.round(mm * EMU)), "design": (one, name) => one.asc_setStyle(name), "isFixed": (one, is) => one.asc_setLockedPosition(is),
		"sort": (one, way) => one.asc_setSortOrder("up" === way ? Asc.ST_tabularSlicerCacheSortOrder.Ascending : Asc.ST_tabularSlicerCacheSortOrder.Descending),
		"hidesEmpty": (one, is) => one.asc_setHideItemsWithNoData(is), "marksEmpty": (one, is) => one.asc_setIndicateItemsWithNoData(is), "putsEmptyLast": (one, is) => one.asc_setShowItemsWithNoDataLast(is)
	};
	/** @param {object} wanted  what is to be another way, with the names of describe(). All of it is one step to undo */
	Daftar["changeSlicers"] = function (api, wanted) {
		History.Create_NewPoint();
		History.StartTransaction();
		chosenOf(api).forEach(function (view) {
			const slicer = view.getSlicer(), change = slicer.clone();
			Object.keys(PUT).filter((key) => key in wanted).forEach((key) => PUT[key](change, wanted[key]));
			slicer.set(change);
			if ("name" in wanted)
				nameView(view, wanted["name"]);
			if ("isFixed" in wanted)
				[AscFormat.LOCKS_MASKS.noMove, AscFormat.LOCKS_MASKS.noResize].forEach((lock) => view.setLockValue(lock, wanted["isFixed"] || undefined));
			if ("buttonWidth" in wanted)
				view.setButtonWidth(wanted["buttonWidth"] * EMU);
		});
		History.EndTransaction();
		redraw(api);
	};
	// The words for people who cannot see: the engine forgets the slicers among the chosen drawings.
	const {applyDrawingProps} = AscFormat.DrawingObjectsController.prototype;
	AscFormat.DrawingObjectsController.prototype.applyDrawingProps = function (props) {
		const answer = applyDrawingProps.apply(this, arguments);
		if (typeof props.title === "string" || typeof props.description === "string")
			allOf(this.getSelectedArray()).map(withProps).forEach(function (view) {
				view.setTitle(props.title);
				view.setDescription(props.description);
			});
		return answer;
	};
	/** Is there another one with this name? */
	Daftar["hasSlicer"] = (api, name) => null !== api.wbModel.getSlicerByName(name);

	/** Shows only the rows with these of its values: numbers in the list of slicer(). null: all. */
	Daftar["showInSlicer"] = function (api, numbers) {
		const [view] = chosenOf(api), values = view.getSlicer().getCacheDefinition().getFilterValues().values;
		values.forEach((value, i) => value.asc_setVisible(!numbers || numbers.includes(i)));
		api.wb.setFilterValuesFromSlicer(view.getName(), values);
	};

	/** A pivot table comes under the chosen slicer and shows what that shows, or does what it wants from now on. number: in the list of slicer() */
	Daftar["ruleWithSlicer"] = function (api, number, isRuled) {
		const slicer = chosenOf(api)[0].getSlicer(), cache = slicer.getCacheDefinition(), {pivot} = pivotsOf(cache)[number];
		History.Create_NewPoint();
		History.StartTransaction();
		if (isRuled) {
			const values = cache.getFilterValues().values, before = new AscCommonExcel.UndoRedoData_BinaryWrapper2(cache);
			cache.addPivotTable(pivot);
			History.Add(AscCommonExcel.g_oUndoRedoSlicer, AscCH.historyitem_Slicer_SetCacheData, null, null, new AscCommonExcel.UndoRedoData_Slicer(cache.name, before, new AscCommonExcel.UndoRedoData_BinaryWrapper2(cache)));
			cache.applyPivotFilterWithLock(api, values, slicer.name, null, false);
		} else
			cache.deletePivotTable(pivot.GetWS().getId(), pivot.asc_getName());
		History.EndTransaction();
	};

	/** The looks as pictures: those of the file first, then those that every file has. */
	Daftar["slicerDesigns"] = (api) => api.asc_getSlicerPictures().map((one) => ({"name": one.asc_getName(), "picture": one.asc_getImage()}))
		.sort((one, other) => ["Light", "Other", "Dark"].indexOf((NAME.exec(one["name"]) || [])[1]) - ["Light", "Other", "Dark"].indexOf((NAME.exec(other["name"]) || [])[1]));

	/** Chooses the slicer under a finger that rests on it. Were it a tap, one of its buttons would do its work. @param {number} x, y  in mm */
	Daftar["chooseSlicerAt"] = function (api, x, y) {
		const found = controllerOf(api).getDrawingArray().slice().reverse().find((one) => one.hit(x, y));
		if (!found || !allOf([found]).length)
			return false;
		Daftar["chooseDrawings"](api, [found.Get_Id()]);
		return true;
	};

	// ---- a finger on a list that is longer than its box ----

	// A mouse chooses all buttons that it is drawn over. A finger draws the list, since the scroll bar is too thin for it.
	const {onMouseDown, onMouseMove, onMouseUp} = AscFormat.CSlicer.prototype;
	AscFormat.CSlicer.prototype.onMouseDown = function (e, x, y) {
		const answer = onMouseDown.call(this, e, x, y), list = this.buttonsContainer;
		this.drawn = list && this.eventListener === list && !list.eventListener && list.getScrolledRows() > 0 ? {y, from: list.scrollTop, isMoved: false} : null;
		return answer;
	};
	AscFormat.CSlicer.prototype.onMouseMove = function (e, x, y) {
		const {drawn} = this, list = this.buttonsContainer;
		if (!drawn || !e.IsLocked || this.getLocked())
			return onMouseMove.call(this, e, x, y);
		const lines = Math.round((drawn.y - y) / (list.getRowStart(1) - list.getRowStart(0)));
		if (lines || drawn.isMoved) {
			if (!drawn.isMoved)
				list.removeAllButtonsTmpState();
			drawn.isMoved = true;
			list.scroll.setTmpScroll(list.scroll.internalGetRelScrollerY(Math.max(0, Math.min(list.getScrolledRows(), drawn.from + lines))));
			list.scroll.endScroll();
		}
		return true;
	};
	AscFormat.CSlicer.prototype.onMouseUp = function (e, x, y) {
		const {drawn} = this;
		this.drawn = null;
		if (!drawn || !drawn.isMoved || !this.eventListener)
			return onMouseUp.call(this, e, x, y);
		this.buttonsContainer.setEventListener(null);
		this.onUpdate(this.bounds);
		return true;
	};

	// ---- values that are dates ----

	// The engine's own copy has something else for the year and the month.
	const {clone} = AscCommonExcel.AutoFiltersOptionsElements.prototype;
	AscCommonExcel.AutoFiltersOptionsElements.prototype.clone = function () {
		const copy = clone.call(this);
		copy.year = this.year;
		copy.month = this.month;
		return copy;
	};
	// The engine has the last year first, as the filter button of a column does, and never turns them round.
	const {getFilterValues} = Asc.CT_slicerCacheDefinition.prototype;
	Asc.CT_slicerCacheDefinition.prototype.getFilterValues = function () {
		const found = getFilterValues.call(this);
		if (this.tableSlicerCache && found) {
			const {values} = found, isUp = this.tableSlicerCache.sortOrder === Asc.ST_tabularSlicerCacheSortOrder.Ascending, isLast = (value) => this.getShowItemsWithNoDataLast() && !!value.hiddenByOtherColumns;
			for (let from = 0, to; from < values.length; from = to) {
				for (to = from + 1; to < values.length && values[from].isDateFormat && values[to].isDateFormat && isLast(values[from]) === isLast(values[to]);)
					to++;
				values.splice(from, to - from, ...values.slice(from, to).sort((one, other) => (one.val - other.val) * (isUp ? 1 : -1)));
			}
		}
		return found;
	};
	// A button is one day or one moment, but the engine means the whole year of it.
	AscCommonExcel.WorksheetView.prototype.setFilterValuesFromSlicer = (function (filter) {
		return function (slicer, values) {
			values.forEach(function (value) {
				if (value.isDateFormat)
					value.dateTimeGrouping = value.hour || value.minute || value.second ? Asc.EDateTimeGroup.datetimegroupSecond : Asc.EDateTimeGroup.datetimegroupDay;
			});
			return filter.apply(this, arguments);
		};
	})(AscCommonExcel.WorksheetView.prototype.setFilterValuesFromSlicer);

	// ---- the file ----

	/** How many parts of a file are there for slicers: one for each source, and one or two for a sheet that shows some. @returns {number} */
	Daftar["partsOfSlicers"] = function (api) {
		const parts = {};
		api.wbModel.aWorksheets.forEach(function (sheet) {
			sheet.aSlicers.forEach(function (slicer) {
				parts["sheet" + sheet.getId() + slicer.isExt()] = true;
				parts["source" + slicer.getSlicerCache().name] = true;
			});
		});
		return Object.keys(parts).length;
	};

	// Every workbook would say that it has timelines, and then name none.
	const getFile = Asc.spreadsheet_api.prototype.asc_nativeGetFileData;
	Asc.spreadsheet_api.prototype["asc_nativeGetFileData"] = Asc.spreadsheet_api.prototype.asc_nativeGetFileData = function () {
		const book = this.wbModel, {timelineCaches} = book;
		if (timelineCaches && !timelineCaches.length)
			book.timelineCaches = null;
		try {
			return getFile.apply(this, arguments);
		} finally {
			book.timelineCaches = timelineCaches;
		}
	};
})();
