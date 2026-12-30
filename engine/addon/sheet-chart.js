// The cells that the chosen chart of a sheet shows, in plain values. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const FINE = Asc.c_oAscError.ID.No, WRONG = Asc.c_oAscError.ID.DataRangeError;
	const GAPS = ["gap", "line", "zero"]; // the engine's numbers for what stands where a cell is empty

	/** In the order that they have in the chart. The engine gives them as they were made. */
	const seriesOf = (settings) => settings.getSeries().slice().sort((a, b) => a.order - b.order);

	/** 'Sheet1!$A$1' of '=Sheet1!$A$1', and other formulas as they are. */
	const withoutSign = (formula) => (formula || "").replace(/^=/, "");

	/**
	 * @returns {{cells: string, isScatter: boolean, categories: string, gaps: string, hasHidden: boolean, series: {name: string, isNameInCells: boolean, shown: string, values: string, places: string}[]}|null}
	 *   cells: '' if its series are not beside each other. categories: the names of its rows. places: where the points of a scatter chart are. null: no chart is chosen
	 */
	Daftar["chartSource"] = function (api) {
		const settings = api.asc_getChartSettings(true), {chartSpace} = settings;
		if (!chartSpace || chartSpace.isChartEx())
			return null;
		const {chart} = chartSpace, series = seriesOf(settings);
		return {
			"cells": withoutSign(settings.getRange()), "isScatter": series.length > 0 && series[0].asc_IsScatter(), "categories": withoutSign(settings.getCatFormula()),
			"gaps": GAPS[chart.dispBlanksAs || 0], "hasHidden": false === chart.plotVisOnly,
			"series": series.map(function (one) {
				const name = withoutSign(one.asc_getName()), written = name.match(/^"(.*)"$/), isScatter = one.asc_IsScatter();
				return {
					"name": written ? written[1].replace(/""/g, "\"") : name, "isNameInCells": Boolean(name) && !written, "shown": one.asc_getSeriesName(),
					"values": withoutSign(isScatter ? one.asc_getYValues() : one.asc_getValues()), "places": isScatter ? withoutSign(one.asc_getXValues()) : ""
				};
			})
		};
	};

	/** The names of its rows, as text. */
	Daftar["chartRowNames"] = (api) => api.asc_getChartSettings(true).getCatValues().map(String);

	/** Cells of this file, or numbers that are written out like {1,2,3}, as a formula. */
	function toFormula(api, text) {
		if (/^=?\{.*\}$/.test(text.trim()))
			return "=" + withoutSign(text.trim());
		const cells = Daftar["fullCells"](api, text);
		return cells && "=" + cells;
	}

	const CHANGES = {
		"cells": function (api, settings, text) {
			const cells = Daftar["fullCells"](api, text), code = cells ? settings.isValidRange("=" + cells) : WRONG;
			if (FINE === code)
				settings.setRange("=" + cells);
			return code;
		},
		"swap": (api, settings) => settings.switchRowCol(),
		"categories": function (api, settings, text) {
			const formula = text ? toFormula(api, text) : "", code = null === formula ? WRONG : settings.isValidCatFormula(formula);
			if (FINE === code)
				settings.setCatFormula(formula);
			return code;
		},
		"add": function (api, settings) {
			settings.addSeries();
			return FINE;
		},
		"gaps": function (api, settings, kind) {
			settings.chartSpace.chart.setDispBlanksAs(GAPS.indexOf(kind));
			return FINE;
		},
		"hasHidden": function (api, settings, value) {
			settings.chartSpace.chart.setPlotVisOnly(!value);
			return FINE;
		}
	};
	/** The same for one of its series. A name that begins with = is that of cells. */
	const CHANGES_OF_SERIES = {
		"name": function (api, one, text) {
			const formula = text.startsWith("=") ? toFormula(api, text) : text && "=\"" + text.replace(/"/g, "\"\"") + "\"", code = null === formula ? WRONG : one.asc_IsValidName(formula);
			if (FINE === code)
				one.asc_setName(formula);
			return code;
		},
		"values": function (api, one, text) {
			const formula = toFormula(api, text), isScatter = one.asc_IsScatter(), code = !formula ? WRONG : isScatter ? one.asc_IsValidYValues(formula) : one.asc_IsValidValues(formula);
			if (FINE !== code)
				return code;
			if (isScatter)
				one.asc_setYValues(formula);
			else
				one.asc_setValues(formula);
			return FINE;
		},
		"places": function (api, one, text) {
			const formula = toFormula(api, text), code = !formula ? WRONG : one.asc_IsValidXValues(formula);
			if (FINE === code)
				one.asc_setXValues(formula);
			return code;
		},
		"up": function (api, one) {
			one.asc_MoveUp();
			return FINE;
		},
		"down": function (api, one) {
			one.asc_MoveDown();
			return FINE;
		},
		"remove": function (api, one) {
			one.asc_Remove();
			return FINE;
		}
	};

	/**
	 * Changes one thing of the chosen chart in one step.
	 * @param {number|null} series  null: it is about the whole chart
	 * @returns {number} a code of Asc.c_oAscError.ID
	 */
	Daftar["changeChartSource"] = function (api, series, what, value) {
		const settings = api.asc_getChartSettings(true);
		if (!settings.chartSpace)
			return WRONG;
		settings.startEdit();
		const code = null === series ? CHANGES[what](api, settings, value) : CHANGES_OF_SERIES[what](api, seriesOf(settings)[series], value);
		if (FINE === code)
			settings.endEdit();
		else
			settings.cancelEdit();
		return code;
	};
})();
