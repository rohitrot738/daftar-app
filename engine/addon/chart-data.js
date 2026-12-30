// The table of numbers that a chart is made of, and changes to it. The chart has them itself; the workbook inside it, with
// which Word lets a person change them, is made anew from them by the converter. Each change is one step to undo.
(function () {
	const Daftar = window["Daftar"];
	const seriesOf = Daftar["seriesOfChart"];
	const SHEET = "Sheet1";

	const isScatter = (series) => AscDFH.historyitem_type_ScatterSer === series.getObjectType();
	const valuesOf = (series) => isScatter(series) ? series.yVal : series.val;
	const categoriesOf = (series) => isScatter(series) ? series.xVal : series.cat;
	const numbersOf = (values) => values && (values.numRef && values.numRef.numCache || values.numLit) || null;
	const same = (one, other) => one.length === other.length && one.every((value, i) => value === other[i]);

	/** @returns {{kind: string, items: Array, format: string|null, levels?: object}}  kind: "text", "number", "levels" or "none". A number has {number, format} for an item */
	function readCategories(cat, rows) {
		const levels = cat && cat.multiLvlStrRef, texts = cat && (cat.strRef && cat.strRef.strCache || cat.strLit), numbers = cat && numbersOf(cat);
		const all = (cache, item) => Array.from({ length: rows }, (_, row) => { const point = cache.getPtByIndex(row); return point ? item(point) : null; });
		if (levels && levels.multiLvlStrCache)
			return { kind: "levels", items: all(levels.getFirstLvlCache(), (point) => point.val), format: null, levels };
		if (texts)
			return { kind: "text", items: all(texts, (point) => point.val), format: null };
		if (numbers)
			return { kind: "number", items: all(numbers, (point) => ({ number: point.val, format: point.formatCode })), format: numbers.formatCode };
		return { kind: "none", items: Array(rows).fill(null), format: null };
	}
	const written = ({ number, format }, usual) => {
		const code = format || usual;
		return code && "General" !== code ? AscCommon.oNumFormatCache.get(code).formatToChart(number) : String(Number(number.toPrecision(15)));
	};
	const textOf = (item, { kind, format }) => null === item ? "" : "number" === kind ? written(item, format) : item;

	/** Can its numbers be changed here? Not if there is more behind them than a table with a row for each category. */
	function canChange(chart, all) {
		if (chart.isChartEx() || !all.length || chart.pivotSource)
			return false;
		const places = all.filter(isScatter).map((one) => numbersOf(one.xVal)).map((numbers) => numbers ? numbers.pts.map((point) => point.val) : []);
		return all.every((one) => AscDFH.historyitem_type_BubbleSeries !== one.getObjectType() && !one.datalabelsRange && !(one.errBars || []).some((bars) => AscFormat.st_errvaltypeCUST === bars.errValType))
			&& (all.every(isScatter) ? places.every((one) => same(one, places[0])) : !all.some(isScatter));
	}

	function read(chart) {
		const all = seriesOf(chart), count = (cache) => cache ? cache.getPtCount() : 0, cat = categoriesOf(all[0]);
		const rows = Math.max(...all.map((one) => count(numbersOf(valuesOf(one)))), cat ? count(cat.getLit()) : 0);
		return {
			rows: Array.from({ length: rows }, (_, row) => row), // where each of them was before
			categories: readCategories(cat, rows),
			series: all.map(function (series, i) {
				const numbers = numbersOf(valuesOf(series));
				return {
					from: i, name: series.tx ? series.getSeriesName() : "", format: numbers && (numbers.formatCode || numbers.pts.length && numbers.pts[0].formatCode) || "General",
					values: Array.from({ length: rows }, (_, row) => { const point = numbers && numbers.getPtByIndex(row); return point ? point.val : null; })
				};
			})
		};
	}

	Daftar["chartData"] = function (api) {
		const chart = Daftar["chosenChart"](api), all = chart ? seriesOf(chart) : [];
		if (!chart || !canChange(chart, all))
			return null;
		const { categories, series, rows } = read(chart);
		return {
			"hasBook": !!(chart.XLSX && chart.XLSX.length), "kind": categories.kind, "isScatter": isScatter(all[0]), "rows": rows.length,
			"categories": categories.items.map((item) => textOf(item, categories)), "series": series.map(({ name, values }) => ({ "name": name, "values": values }))
		};
	};

	// ---- writing ----

	const column = (i) => (i >= 26 ? column(Math.floor(i / 26) - 1) : "") + String.fromCharCode(65 + i % 26);
	const cells = (from, to, rows) => SHEET + "!$" + column(from) + "$2" + (rows > 1 || to > from ? ":$" + column(to) + "$" + (rows + 1) : "");
	const cache = (numbers, item, format, rows) => {
		numbers.setFormatCode(format);
		item.forEach(function (value, row) {
			if (null === value)
				return;
			const point = new AscFormat.CNumericPoint();
			point.setIdx(row);
			point.setVal("object" === typeof value ? value.number : value);
			if ("object" === typeof value && value.format)
				point.setFormatCode(value.format);
			numbers.addPt(point);
		});
		numbers.setPtCount(rows);
		return numbers;
	};
	// New objects instead of changes to the old ones: the engine cannot undo those, it keeps another value for the old one.
	function newNumbers(items, format, where, rows) {
		const reference = new AscFormat.CNumRef();
		reference.setF(where);
		reference.setNumCache(cache(new AscFormat.CNumLit(), items, format, rows));
		return reference;
	}
	function newTexts(items, where) {
		const reference = new AscFormat.CStrRef(), texts = new AscFormat.CStrCache();
		reference.setF(where);
		items.forEach((text, row) => null !== text && "" !== text && texts.addStringPoint(row, text));
		texts.setPtCount(items.length);
		reference.setStrCache(texts);
		return reference;
	}
	function newCategories({ kind, items, format, levels }) {
		const cat = new AscFormat.CCat(), rows = items.length;
		if ("levels" === kind) {
			const copy = levels.createDuplicate();
			copy.setF(cells(0, copy.multiLvlStrCache.lvl.length - 1, rows));
			cat.setMultiLvlStrRef(copy);
		} else if ("number" === kind)
			cat.setNumRef(newNumbers(items, format || "General", cells(0, 0, rows), rows));
		else if ("text" === kind)
			cat.setStrRef(newTexts(items, cells(0, 0, rows)));
		return "none" === kind ? null : cat;
	}

	/** Points with a look of their own, and labels of theirs, go where their row has gone, or away with it. */
	function follow(points, rows, remove) {
		for (let i = points.length - 1; i >= 0; i--) {
			const now = rows.indexOf(points[i].idx);
			if (now < 0)
				remove(i);
			else if (now !== points[i].idx)
				points[i].setIdx(now);
		}
	}

	function newSeries(chart) {
		const last = seriesOf(chart).pop(), series = last.createDuplicate();
		if (series.removeAllDPts)
			series.removeAllDPts();
		chart.setNewSeriesIdxAndOrder(series);
		last.parent.addSer(series);
		if (chart.chartStyle && chart.chartColors)
			series.applyChartStyle(chart.chartStyle, chart.chartColors, AscFormat.g_oChartStyleCache.getAdditionalData(chart.getChartType(), chart.chartStyle.id), true);
		else
			series.resetFormatting();
		return series;
	}

	function write(chart, { rows, categories, series: table }) {
		const old = seriesOf(chart), before = read(chart), rowsStay = rows.length === before.rows.length && rows.every((row, i) => row === i);
		const now = table.map(({ from }) => null === from ? newSeries(chart) : old[from]);
		old.filter((one) => !now.includes(one)).forEach((one) => one.remove());
		if (now.some((one, i) => one.order !== i)) {
			now.forEach((one, i) => one.setOrder(i));
			chart.sortSeries();
		}
		const first = "levels" === categories.kind ? categories.levels.multiLvlStrCache.lvl.length : 1;
		now.forEach(function (series, i) {
			const { name, values, format } = table[i], tx = new AscFormat.CTx(), numbers = new AscFormat.CYVal(), at = first + i;
			tx.setStrRef(newTexts([name], SHEET + "!$" + column(at) + "$1"));
			series.setTx(name ? tx : null);
			numbers.setNumRef(newNumbers(values, format, cells(at, at, rows.length), rows.length));
			if (isScatter(series)) {
				series.setYVal(numbers);
				series.setXVal(newCategories(categories));
			} else {
				series.setVal(numbers);
				series.setCat(newCategories(categories));
			}
			if (rowsStay)
				return;
			follow(series.dPt || [], rows, (i) => series.removeDPt(i));
			if (series.dLbls)
				follow(series.dLbls.dLbl, rows, (i) => series.dLbls.removeDLbl(i));
		});
		Daftar["keepChartWords"](chart);
		if (chart.XLSX && chart.XLSX.length)
			chart.setXLSX(new Uint8Array(0));
		if (chart.externalReference)
			chart.setExternalReference(null);
	}

	// ---- what a person does ----

	/** A number or a date as it is typed. @returns {{number: number, format: string|null}|null} */
	function parse(text) {
		const parsed = AscCommon.g_oFormatParser.parse(text.trim(), AscCommon.g_oDefaultCultureInfo);
		return parsed ? { number: parsed.value, format: "General" === parsed.format ? null : parsed.format } : null;
	}

	const DO = {
		"value"(table, [i, row, number]) { table.series[i].values[row] = number; },
		"name"(table, [i, text]) { table.series[i].name = text; },
		"category"({ categories }, [row, text], isPlace) {
			const { items, kind, format } = categories, texts = items.map((item, i) => i === row ? text : textOf(item, categories));
			if ("number" === kind) {
				const item = text.trim() ? parse(text) : null, old = items[row];
				if (item)
					item.format = old && old.format || (format && "General" !== format ? null : item.format);
				if (item || isPlace)
					return !!item && !!(items[row] = item);
			}
			const typed = isPlace ? texts.map((text) => text.trim() ? parse(text) : null) : [null];
			Object.assign(categories, typed.every(Boolean) ? { kind: "number", items: typed, format: null } : { kind: "text", items: texts }); // only numbers are places
		},
		"addRow"({ rows, categories, series }, after) {
			rows.splice(after + 1, 0, -1);
			categories.items.splice(after + 1, 0, null);
			series.forEach(({ values }) => values.splice(after + 1, 0, null));
		},
		"removeRow"({ rows, categories, series }, row) {
			rows.splice(row, 1);
			categories.items.splice(row, 1);
			series.forEach(({ values }) => values.splice(row, 1));
		},
		"addSeries"({ rows, series }, [after, name]) { series.splice(after + 1, 0, { from: null, name, format: series[0].format, values: Array(rows.length).fill(null) }); },
		"removeSeries"({ series }, i) { series.splice(i, 1); },
		"moveSeries"({ series }, [i, by]) { series.splice(i + by, 0, ...series.splice(i, 1)); },
		"swap"(table) {
			const { categories, series } = table, names = categories.items.map((item) => textOf(item, categories));
			table.categories = { kind: "text", items: series.map(({ name }) => name), format: null };
			table.series = names.map((name, row) => ({ from: row < series.length ? row : null, name, format: series[0].format, values: series.map(({ values }) => values[row]) }));
			table.rows = series.map((_, i) => i);
		}
	};
	/**
	 * @param {string} what  a name of DO
	 * @returns {boolean} false: that cannot be, and nothing is changed
	 */
	Daftar["changeChartData"] = function (api, what, value) {
		const chart = Daftar["chosenChart"](api), table = read(chart);
		if (false === DO[what](table, value, isScatter(seriesOf(chart)[0])))
			return false;
		Daftar["changeChosenChart"](api, (chart) => write(chart, table));
		return true;
	};
})();
