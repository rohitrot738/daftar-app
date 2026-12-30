// Charts, for each editor.
(function () {
	// ---- the numbers of a new one ----

	// The engine gives them to all kinds of charts alike: three series, one number for each of six countries.
	const { pie, pie3d, doughnut, scatter, scatterSmoothMarker } = Asc.c_oAscChartTypeSettings;
	const controller = AscFormat.DrawingObjectsController.prototype, getSeriesDefault = controller.getSeriesDefault;
	controller.getSeriesDefault = function (type) {
		const all = getSeriesDefault.apply(this, arguments);
		if ([pie, pie3d, doughnut].includes(type))
			return all.slice(0, 1); // a pie shows no more than one
		if (scatter <= type && type <= scatterSmoothMarker)
			all[0].Cat.NumCache.forEach((item, i) => { item.val = i + 1; }); // each point stands at two numbers. All share this list
		return all;
	};

	// ---- undo ----

	// The history rounds whole numbers below zero up: -27 comes back as -26. These may be such numbers.
	const steps = () => { const { Points: points, Index: i } = AscCommon.History; return points[i] ? points[i].Items : []; };
	const numberOf = (value) => AscFormat.isRealNumber(value) ? value : undefined;
	/** @param set  makes one step in the history that changes a number from old to now */
	function exactly(set, old, now) {
		const count = steps().length;
		set();
		const step = steps()[count];
		if (step) {
			const change = step.Data || step.Class; // the second is so in a sheet
			change.Old = numberOf(old);
			change.New = numberOf(now);
		}
	}
	const bars = AscFormat.CBarChart.prototype, { setOverlap } = bars;
	bars.setOverlap = function (now) { exactly(() => setOverlap.call(this, now), this.overlap, now); };
	const views = AscFormat.CView3d.prototype, { setRotX, setRotY } = views;
	views.setRotX = function (now) { exactly(() => setRotX.call(this, now), this.rotX, now); };
	views.setRotY = function (now) { exactly(() => setRotY.call(this, now), this.rotY, now); };

	// ---- the phone view ----

	// It shows a chart smaller than it is on the page, with the words in it. The engine forgets those of the legend.
	AscFormat.CalcLegendEntry.prototype.GetParaDrawing = function () {
		const chart = this.getChartSpace();
		return chart ? chart.GetParaDrawing() : null;
	};

	// ---- lines between the lines ----

	// Those from each point down to the axis, and those from the highest to the lowest. The engine keeps them in the file,
	// but it does not draw them.
	const drawer = AscFormat.CChartsDrawer.prototype, recalculate = drawer.recalculate;
	drawer.recalculate = function (space) {
		recalculate.apply(this, arguments);
		if (3 === this.nDimensionCount || space.isChartEx())
			return;
		for (const its of Object.values(this.charts || {})) {
			if (!its || !its._getYVal || !its.catAx || !its.valAx || !(its.chart.dropLines || its.chart.hiLowLines) || its.chart instanceof AscFormat.CStockChart)
				continue;
			const draw = its.draw, { series, dropLines, hiLowLines } = its.chart;
			const count = Math.max(...series.map((one) => { const numbers = this.getNumCache(one.val); return numbers ? numbers.ptCount : 0; }));
			const lines = Array.from({ length: count }, (_, n) => {
				const all = series.map((_, i) => its._getYVal(n, i)).filter((value) => null !== value).map((value) => this.getYPosition(value, its.valAx));
				return all.length ? { x: this.getYPosition(n + 1, its.catAx), top: Math.min(...all), bottom: Math.max(...all) } : null;
			}).filter(Boolean);
			const paths = lines.flatMap(({ x, top, bottom }) => (dropLines ? [[dropLines, pathOf(this, x, top, its.catAx.posY)]] : []).concat(hiLowLines ? [[hiLowLines, pathOf(this, x, top, bottom)]] : []));
			const pens = new Map([dropLines, hiLowLines].filter(Boolean).map((look) => [look, penOf(space, look)]));
			its.draw = function () {
				paths.forEach(([look, path]) => this.cChartDrawer.drawPath(path, pens.get(look)));
				draw.apply(this, arguments);
			};
		}
	};
	function pathOf({ cChartSpace: space, calcProp: { pathW, pathH } }, x, from, to) {
		const id = space.AllocPath(), path = space.GetPath(id);
		path.moveTo(x * pathW, from * pathH);
		path.lnTo(x * pathW, to * pathH);
		return id;
	}
	function penOf(space, look) {
		const { theme, slide, layout, master } = space.getParentObjects(), pen = AscFormat.CreatePenFromParams(AscFormat.CreateUniFillSchemeColorWidthTint(15, 0), undefined, undefined, undefined, undefined, 9525 / 36000);
		if (look.ln)
			pen.merge(look.ln);
		pen.calculate(theme, slide, layout, master, { R: 0, G: 0, B: 0, A: 255 }, space.clrMapOvr);
		return pen;
	}

	// ---- box plots ----

	// The engine draws their lines darker than their colour is, darker again each time, and it stops with an error when
	// they have none.
	const createChartEx = drawer.createChartEx;

	drawer.createChartEx = function (series) {
		createChartEx.apply(this, arguments);
		if (AscFormat.SERIES_LAYOUT_BOX_WHISKER !== series.layoutId)
			return;
		const chart = this.charts.chartEx, draw = chart.draw;
		chart.draw = function () {
			const all = chart.cChartSpace.chart.plotArea.plotAreaRegion.series, pens = all.map((one) => one.compiledSeriesPen);
			all.forEach((one) => { one.compiledSeriesPen = getPen(one.compiledSeriesPen, one.compiledSeriesBrush); });
			draw.call(chart);
			all.forEach((one, i) => { one.compiledSeriesPen = pens[i]; });
		};
	};

	const hasColour = (fill) => !!(fill && fill.fill && fill.fill.color);

	/** A copy of the pen that the engine may change. It has the colour of the boxes when it has none of its own. */
	function getPen(pen, brush) {
		if (!pen || (pen.Fill && pen.Fill.fill instanceof AscFormat.CNoFill))
			return null;
		const copy = pen.createDuplicate();
		if (!hasColour(copy.Fill))
			copy.Fill = hasColour(brush) ? brush.createDuplicate() : null;
		return copy.Fill ? copy : null;
	}
})();
