// What a chart looks like, in plain values, and changes to it: its title, axes, legend, labels, lines, colours. It is
// the chart that is chosen. Each change is one step to undo.
(function () {
	const Daftar = window["Daftar"];
	const { c_oAscTickMark: TICKS, c_oAscTickLabelsPos: LABELS, c_oAscGridLinesSettings: GRID, c_oAscChartDataLabelsPos: PLACES, c_oAscChartLegendShowSettings: LEGEND, c_oAscValAxUnits: UNITS } = Asc;
	const isNumber = AscFormat.isRealNumber;

	/** The chart that is chosen, by itself or in a group. */
	function chosenChart(api) {
		const its = api.getGraphicController(), group = its && its.selection.groupSelection;
		return its && (group || its).selectedObjects.find((one) => one.isChart()) || null;
	}
	Daftar["chosenChart"] = chosenChart;

	/** Runs action(chart) as one step to undo, and draws the chart anew. */
	function change(api, action) {
		const chart = chosenChart(api), its = api.getGraphicController();
		if (!chart)
			return;
		its.checkSelectedObjectsAndCallback(function () {
			chart.resetSelection(true); // what is chosen in it may be gone afterwards
			if (its.selection.chartSelection === chart)
				its.selection.chartSelection = null;
			chart.setChart(chart.chart); // nothing new: with this in the history, all of it is drawn anew when the step is undone
			action(chart);
			chart.handleUpdateType();
			chart.onDataUpdate();
		}, [], false, AscDFH.historydescription_Document_ApplyImagePrWithUrl, []);
	}
	Daftar["changeChosenChart"] = change;

	const seriesOf = (chart) => chart.getAllSeries().slice().sort((a, b) => a.order - b.order);
	Daftar["seriesOfChart"] = seriesOf;
	const kindsOf = (chart) => chart.isChartEx() ? [] : chart.chart.plotArea.charts;
	const styled = (chart, part) => chart.chartStyle && chart.chartColors ? chart.checkElementChartStyle(part) : part.resetFormatting();
	Daftar["giveChartStyle"] = styled;

	// ---- words in it ----

	const textOf = (title) => title && title.getDocContent() ? title.getDocContent().GetText({}).trim() : "";

	/** Other words for a title. They look like those that were there. */
	function write(title, text) {
		const old = title.tx && title.tx.rich, look = title.txPr, words = new AscFormat.CChartText();
		const body = AscFormat.CreateTextBodyFromString(text, title.getDrawingDocument(), words), first = body.content.Content[0];
		if (old) {
			const paragraph = old.content.Content[0], run = paragraph.Content.find((one) => one.Content && one.Content.length && one.Pr) || paragraph.Content[0];
			body.setBodyPr(old.bodyPr.createDuplicate());
			first.Set_Pr(paragraph.Pr.Copy());
			for (const one of first.Content)
				if (one.Set_Pr && run.Pr)
					one.Set_Pr(run.Pr.Copy());
		} else if (look) {
			if (look.bodyPr)
				body.setBodyPr(look.bodyPr.createDuplicate());
			if (look.content && look.content.Content[0])
				first.Set_Pr(look.content.Content[0].Pr.Copy());
		}
		words.setRich(body);
		title.setTx(words);
	}
	/** The words of titles that come from a cell of the workbook are written into the chart: that cell may be gone. */
	Daftar["keepChartWords"] = function (chart) {
		const titles = [chart.chart.title].concat(axesOf(chart).map((axis) => axis.title));
		titles.filter((title) => title && title.tx && title.tx.strRef).forEach((title) => write(title, textOf(title)));
	};

	function putTitle(chart, now) {
		chart.chart.setAutoTitleDeleted(!now); // else Word writes the name of the only series there
		if (!now)
			return chart.chart.setTitle(null);
		if (!chart.chart.title) {
			chart.chart.setTitle(new AscFormat.CTitle());
			chart.chart.title.setOverlay(false);
			styled(chart, chart.chart.title);
		}
		if (now["overlay"] !== undefined)
			chart.chart.title.setOverlay(now["overlay"]);
		if (now["text"] !== undefined)
			write(chart.chart.title, now["text"]);
	}

	/** Words from the bottom up, or from left to right: said in the file, as programs do not agree on what is usual. */
	function turnTitle(title, isTurned) {
		for (const body of [title.tx && title.tx.rich, title.txPr]) {
			if (!body)
				continue;
			const look = body.bodyPr ? body.bodyPr.createDuplicate() : new AscFormat.CBodyPr();
			look.setRot(isTurned ? -5400000 : 0);
			look.setVert(AscFormat.nVertTThorz);
			body.setBodyPr(look);
		}
	}

	// ---- axes ----

	const KIND = { [AscDFH.historyitem_type_CatAx]: "category", [AscDFH.historyitem_type_DateAx]: "category", [AscDFH.historyitem_type_ValAx]: "value", [AscDFH.historyitem_type_SerAx]: "series" };
	const axesOf = (chart) => chart.isChartEx() ? [] : chart.chart.plotArea.axId;

	function readAxis(axis, i, all) {
		const scaling = axis.scaling || {}, isValue = "value" === KIND[axis.getObjectType()], units = isValue && axis.dispUnits, format = axis.numFmt;
		const across = axis.isHorizontal(), grid = axis.getGridlinesSetting();
		return {
			"index": i, "kind": KIND[axis.getObjectType()], "across": across, "second": all.slice(0, i).some((other) => KIND[other.getObjectType()] === KIND[axis.getObjectType()] && other.isHorizontal() === across),
			"shown": !axis.bDelete, "title": axis.title ? textOf(axis.title) : null, "turned": !!axis.title && !across && AscFormat.nVertTThorz !== axis.title.getBodyPr().vert,
			"major": GRID.major === grid || GRID.majorMinor === grid, "minor": GRID.minor === grid || GRID.majorMinor === grid,
			"least": isNumber(scaling.min) ? scaling.min : null, "most": isNumber(scaling.max) ? scaling.max : null, "step": isNumber(axis.majorUnit) ? axis.majorUnit : null, "smallStep": isNumber(axis.minorUnit) ? axis.minorUnit : null,
			"log": isNumber(scaling.logBase) ? scaling.logBase : null, "backwards": axis.isReversed(), "units": units && isNumber(units.builtInUnit) ? units.builtInUnit : UNITS.none,
			"labels": isNumber(axis.tickLblPos) ? axis.tickLblPos : LABELS.TICK_LABEL_POSITION_NEXT_TO, "ticks": isNumber(axis.majorTickMark) ? axis.majorTickMark : TICKS.TICK_MARK_NONE,
			"format": format && !format.sourceLinked ? format.formatCode : null
		};
	}

	const isNothing = (line) => !!line.Fill && line.Fill.fill instanceof AscFormat.CNoFill;
	function putAxis(chart, i, now) {
		const axis = axesOf(chart)[i];
		if (!axis.scaling)
			axis.setScaling(new AscFormat.CScaling());
		const its = {
			"shown"(shown) {
				axis.setDelete(!shown);
				if (shown && LABELS.TICK_LABEL_POSITION_NONE === axis.tickLblPos)
					axis.setTickLblPos(LABELS.TICK_LABEL_POSITION_NEXT_TO);
				if (shown)
					styled(chart, axis);
			},
			"title"(text) {
				if (!text)
					return axis.setTitle(null);
				const isNew = !axis.title;
				if (isNew) {
					axis.setTitle(new AscFormat.CTitle());
					axis.title.setOverlay(false);
					styled(chart, axis.title);
				}
				write(axis.title, text);
				if (isNew && !axis.isHorizontal())
					turnTitle(axis.title, true);
			},
			"turned": (turned) => turnTitle(axis.title, turned),
			"major": (on) => axis.setGridlinesSetting(on ? (axis.minorGridlines ? GRID.majorMinor : GRID.major) : axis.minorGridlines ? GRID.minor : GRID.none),
			"minor": (on) => axis.setGridlinesSetting(on ? (axis.majorGridlines ? GRID.majorMinor : GRID.minor) : axis.majorGridlines ? GRID.major : GRID.none),
			"least": (number) => axis.scaling.setMin(number), "most": (number) => axis.scaling.setMax(number), "step": (number) => axis.setMajorUnit(number), "smallStep": (number) => axis.setMinorUnit(number),
			"log": (base) => axis.scaling.setLogBase(base), "backwards": (on) => axis.scaling.setOrientation(on ? AscFormat.ORIENTATION_MAX_MIN : AscFormat.ORIENTATION_MIN_MAX),
			"units"(units) {
				axis.setDispUnits(UNITS.none === units ? null : new AscFormat.CDispUnits());
				if (axis.dispUnits) {
					axis.dispUnits.setBuiltInUnit(units);
					axis.dispUnits.setDispUnitsLbl(new AscFormat.CDLbl());
				}
			},
			"labels": (place) => axis.setTickLblPos(place), "ticks"(mark) {
				axis.setMajorTickMark(mark);
				const line = axis.spPr && axis.spPr.ln, other = axesOf(chart).find((one) => one !== axis && one.spPr && one.spPr.ln && !isNothing(one.spPr.ln));
				if (AscFormat.TICK_MARK_NONE !== mark && line && isNothing(line)) // they are drawn with it
					axis.spPr.setLn(other ? other.spPr.ln.createDuplicate() : null);
			},
			"format"(code) {
				const format = new AscFormat.CNumFmt();
				format.setFormatCode(code || axis.getSourceFormatCode());
				format.setSourceLinked(!code);
				axis.setNumFmt(format);
			}
		};
		for (const name of Object.keys(now))
			its[name](now[name]);
	}

	// ---- the numbers beside the bars, lines … ----

	const labelsOf = (chart) => {
		const kind = kindsOf(chart)[0], labels = kind && (kind.series[0] && kind.series[0].dLbls || kind.dLbls);
		return labels && !labels.bDelete && (labels.showVal || labels.showSerName || labels.showCatName || labels.showPercent) ? labels : null;
	};
	const placesOf = (chart) => {
		const places = chart.isChartEx() ? [] : chart.chart.plotArea.getPossibleDLblsPosition();
		return places.filter((place) => PLACES.show !== place);
	};

	function putLabels(chart, now) {
		for (const kind of kindsOf(chart)) {
			const places = kind.getPossibleDLblsPosition();
			if (!now)
				kind.setDLbls(null);
			for (const series of kind.series) {
				if (!now) {
					series.setDLbls(null);
					continue;
				}
				if (!series.dLbls) {
					series.setDLbls(new AscFormat.CDLbls());
					styled(chart, series.dLbls);
				}
				for (const labels of [series.dLbls].concat(series.dLbls.dLbl || [])) {
					labels.setDelete(null);
					labels.setShowLegendKey(false);
					labels.setShowVal(now["value"]);
					labels.setShowSerName(now["series"]);
					labels.setShowCatName(now["category"]);
					labels.setShowPercent(now["percent"]);
					labels.setShowBubbleSize(false);
					labels.setSeparator(now["separator"]);
					labels.setDLblPos(places.includes(now["place"]) ? now["place"] : places.length ? places[0] : null);
				}
			}
		}
	}

	// ---- lines and bars that show more ----

	const chosenSeries = (chart, i) => isNumber(i) ? [seriesOf(chart)[i]] : seriesOf(chart);

	function readTrend(series) {
		const line = series.getLastTrendline && series.getLastTrendline();
		return line ? { "kind": line.trendlineType, "order": isNumber(line.order) ? line.order : 2, "period": isNumber(line.period) ? line.period : 2, "forward": line.forward || 0, "backward": line.backward || 0, "equation": !!line.dispEq, "square": !!line.dispRSqr } : null;
	}
	function putTrend(series, now) {
		if (!series.supportsTrendlines())
			return;
		const chart = series.getChartSpace();
		series.removeAllTrendlines();
		if (!now)
			return;
		const { TRENDLINE_TYPE_MOVING_AVG: MOVING, TRENDLINE_TYPE_POLY: POLY } = AscFormat, line = new AscFormat.CTrendLine(), kind = now["kind"];
		line.setParent(series);
		line.setTrendlineType(kind);
		line.setDispEq(MOVING !== kind && !!now["equation"]);
		line.setDispRSqr(MOVING !== kind && !!now["square"]);
		if (POLY === kind)
			line.setOrder(now["order"] || 2);
		if (MOVING === kind)
			line.setPeriod(now["period"] || 2);
		if (MOVING !== kind && now["forward"])
			line.setForward(now["forward"]);
		if (MOVING !== kind && now["backward"])
			line.setBackward(now["backward"]);
		series.addTrendline(line);
		styled(chart, line);
	}

	const readErrors = (series) => series.errBars && series.errBars[0] ? { "kind": series.errBars[0].errValType, "value": series.errBars[0].val } : null;
	function putErrors(series, now) {
		if (!series.supportsErrorBars())
			return;
		series.removeAllErrBars();
		if (!now)
			return;
		series.createAllErrBars(now["kind"]);
		if (isNumber(now["value"]) && isNumber(series.errBars[0].val))
			series.errBars[0].setVal(now["value"]);
	}

	function putTable(chart, now) {
		const area = chart.chart.plotArea;
		if (!now)
			return area.setDTable(null);
		const table = area.dTable || new AscFormat.CDTable();
		if (!area.dTable) {
			table.setShowHorzBorder(true);
			table.setShowVertBorder(true);
			table.setShowOutline(true);
			area.setDTable(table);
			styled(chart, table);
		}
		table.setShowKeys(now["keys"]);
	}
	/** Which kinds of charts have room for a table beneath them. */
	const hasRoomForTable = (chart) => kindsOf(chart).length > 0 && kindsOf(chart).every((kind) => [AscDFH.historyitem_type_BarChart, AscDFH.historyitem_type_LineChart, AscDFH.historyitem_type_AreaChart, AscDFH.historyitem_type_StockChart].includes(kind.getObjectType()));

	const ofKind = (...kinds) => (chart) => kindsOf(chart).find((kind) => kinds.includes(kind.getObjectType()));
	const barsBetween = ofKind(AscDFH.historyitem_type_LineChart, AscDFH.historyitem_type_StockChart), withDropLines = ofKind(AscDFH.historyitem_type_LineChart, AscDFH.historyitem_type_StockChart, AscDFH.historyitem_type_AreaChart);

	// ---- colours ----

	/** An own look for a part that had none, or the look that it has. */
	function lookOf(part) {
		if (!part.spPr)
			part.setSpPr(new AscFormat.CSpPr());
		return part.spPr;
	}
	function pointOf(series, i) {
		const old = series.dPt && series.dPt.find((point) => point.idx === i);
		if (old)
			return old;
		const point = new AscFormat.CDPt();
		point.setIdx(i);
		series.addDPt(point);
		return point;
	}
	const drawnPoint = (series, i) => series.getNumPts().find((point) => point.idx === i);
	const canPaintPoints = (chart) => !chart.isChartEx() && 1 === kindsOf(chart).length && 1 <= kindsOf(chart)[0].series.length && !!kindsOf(chart)[0].series[0].addDPt && kindsOf(chart)[0].series[0].isVaryColors();

	/**
	 * A part of a chart that has a fill and a line of its own.
	 * @param {string} name  "area", "plot", "title", "legend", "series:0", or "point:0:3" for one of its points
	 * @returns {{target: () => object, brush, pen}|null}  target() is what gets another look. brush and pen are those it is drawn with
	 */
	function partOf(chart, name) {
		const [kind, i, point] = name.split(":"), series = i === undefined ? null : seriesOf(chart)[i], own = (part) => part && { target: () => part, brush: part.brush, pen: part.pen };
		if ("point" === kind) {
			const drawn = series && drawnPoint(series, Number(point));
			return drawn ? { target: () => pointOf(series, Number(point)), brush: drawn.brush, pen: drawn.pen } : null;
		}
		return { "area": () => own(chart), "plot": () => own(chart.chart.plotArea), "title": () => own(chart.chart.title), "legend": () => own(chart.chart.legend),
			"series": () => series && { target: () => series, brush: series.compiledSeriesBrush, pen: series.compiledSeriesPen } }[kind]();
	}

	/** {fill, line} of a part, as the engine describes those of a shape. */
	Daftar["chartPart"] = function (api, name) {
		const chart = chosenChart(api), part = chart && partOf(chart, name);
		return part ? { "fill": AscFormat.CreateAscFill(part.brush), "line": AscFormat.CreateAscStroke(part.pen) } : null;
	};

	/** @param {{fill: Asc.asc_CShapeFill, line: Asc.asc_CStroke}} now  one of them is enough */
	Daftar["changeChartPart"] = (api, name, now) => change(api, function (chart) {
		const part = partOf(chart, name), target = part.target(), look = lookOf(target), copy = (one) => one ? one.createDuplicate() : null;
		const put = function (look) {
			if (now["fill"])
				look.setFill(AscFormat.CorrectUniFill(now["fill"], copy(part.brush), 0));
			if (now["line"])
				look.setLn(AscFormat.CorrectUniStroke(now["line"], copy(part.pen), 0));
		};
		put(look);
		if (name.startsWith("series") && target.dPt)
			target.dPt.forEach((point) => point.spPr && put(point.spPr)); // else its points would keep their colours
	});

	// Four with different colours, and one for each colour of the theme, from dark to light.
	const PALETTES = [[0, 1, 2, 3, 4, 5], [0, 2, 4], [1, 3, 5], [5, 4, 3, 2, 1, 0], [0], [1], [2], [3], [4], [5]];
	const SHADES = [[60000, 40000], [80000, 20000], [80000, 0], [60000, 0], [50000, 0], [40000, 60000], [20000, 80000]].map(([lumMod, lumOff]) => [{ name: "lumMod", val: lumMod }].concat(lumOff ? [{ name: "lumOff", val: lumOff }] : []));
	/** Colour number `at` of a palette. After its last one they come again, darker or lighter. */
	function colourOf(palette, at) {
		const ids = PALETTES[palette], round = Math.floor(at / ids.length);
		return AscFormat.CreateSchemeUnicolorWithMods(ids[at % ids.length], round ? SHADES[(round - 1) % SHADES.length] : undefined);
	}
	const SHOWN = 6;
	Daftar["chartPalettes"] = function (api) {
		const chart = chosenChart(api), its = chart && chart.getParentObjects();
		return PALETTES.map((_, palette) => Array.from({ length: SHOWN }, function (_, at) {
			const colour = colourOf(palette, at);
			colour.Calculate(its.theme, its.slide, its.layout, its.master, { R: 0, G: 0, B: 0, A: 255 });
			return "#" + [colour.RGBA.R, colour.RGBA.G, colour.RGBA.B].map((part) => part.toString(16).padStart(2, "0")).join("").toUpperCase();
		}));
	};
	const hasLineOnly = (series) => [AscDFH.historyitem_type_LineSeries, AscDFH.historyitem_type_ScatterSer].includes(series.getObjectType()) || AscDFH.historyitem_type_RadarSeries === series.getObjectType() && AscFormat.RADAR_STYLE_FILLED !== series.parent.radarStyle;

	Daftar["paintChart"] = (api, palette) => change(api, function (chart) {
		const fill = (at) => AscFormat.CreateUniFillByUniColor(colourOf(palette, at));
		const paint = function (part, at, drawn, isLine) {
			const look = lookOf(part);
			if (!isLine)
				return look.setFill(fill(at));
			if (drawn && drawn.Fill && !(drawn.Fill.fill instanceof AscFormat.CNoFill)) {
				const line = drawn.createDuplicate();
				line.setFill(fill(at));
				look.setLn(line);
			}
			if (part.marker && AscFormat.SYMBOL_NONE !== part.marker.symbol) {
				const marker = lookOf(part.marker);
				marker.setFill(fill(at));
				marker.setLn(AscFormat.CreatePenFromParams(fill(at), undefined, undefined, undefined, undefined, 9525 / 36000));
			}
		};
		if (canPaintPoints(chart))
			for (const series of kindsOf(chart)[0].series)
				series.getNumPts().forEach((point) => paint(pointOf(series, point.idx), point.idx, point.pen, false));
		else
			seriesOf(chart).forEach(function (series, at) {
				if (series.removeAllDPts)
					series.removeAllDPts();
				paint(series, at, series.compiledSeriesPen, hasLineOnly(series));
			});
	});

	// ---- all of it ----

	const points = (series) => {
		const drawn = series.marker || (series.getNumPts().find((point) => point.compiledMarker) || {}).compiledMarker;
		return { "symbol": drawn && isNumber(drawn.symbol) ? drawn.symbol : AscFormat.SYMBOL_NONE, "size": drawn && isNumber(drawn.size) ? drawn.size : 5 };
	};

	Daftar["chart"] = function (api) {
		const chart = chosenChart(api);
		if (!chart)
			return null;
		const isNew = chart.isChartEx(), { title, legend } = chart.chart, all = seriesOf(chart), kinds = kindsOf(chart), labels = labelsOf(chart), view = chart.getView3d(), area = chart.chart.plotArea;
		const bars = kinds.find((kind) => kind.setOverlap), ring = kinds.find((kind) => kind.setHoleSize), round = kinds.find((kind) => kind.setFirstSliceAng), between = barsBetween(chart);
		return {
			"isNew": isNew, "type": chart.getChartType(), "style": chart.getChartStyleIdx(),
			"title": title ? { "text": textOf(title), "overlay": !!title.overlay } : null, "legend": legend ? legend.getPropsPos() : LEGEND.none,
			"labels": labels && { "place": isNumber(labels.dLblPos) ? labels.dLblPos : placesOf(chart)[0], "value": !!labels.showVal, "series": !!labels.showSerName, "category": !!labels.showCatName, "percent": !!labels.showPercent, "separator": labels.separator || ", " },
			"labelPlaces": placesOf(chart), "isRound": !!round, "axes": axesOf(chart).map(readAxis),
			"hasRoomForTable": hasRoomForTable(chart), "table": area.dTable ? { "keys": !!area.dTable.showKeys } : null,
			"barsBetween": between ? !!between.upDownBars : null, "dropLines": withDropLines(chart) ? !!withDropLines(chart).dropLines : null, "highLow": between ? !!between.hiLowLines : null,
			"gap": bars ? (isNumber(bars.gapWidth) ? bars.gapWidth : 150) : null, "overlap": bars && !bars.b3D ? (isNumber(bars.overlap) ? bars.overlap : 0) : null,
			"hole": ring ? (isNumber(ring.holeSize) ? ring.holeSize : 50) : null, "turn": round ? round.firstSliceAng || 0 : null,
			"view": view && chart.is3dChart() ? { "x": view.rotX || 0, "y": view.rotY || 0, "straight": !!view.asc_getRightAngleAxes() } : null,
			"paintsPoints": canPaintPoints(chart),
			"series": isNew ? [] : all.map((series, i) => ({
				"index": i, "name": series.asc_getSeriesName(), "type": series.asc_getChartType(), "second": series.asc_getIsSecondaryAxis(), "canBeSecond": series.asc_canChangeAxisType(),
				"trend": series.supportsTrendlines() ? readTrend(series) : undefined, "errors": series.supportsErrorBars() ? readErrors(series) : undefined,
				"smooth": series.setSmooth && !series.parent.b3D ? !!series.smooth : null, "points": series.setMarker && !series.parent.b3D ? points(series) : null, "apart": series.setExplosion ? series.explosion || 0 : null,
				"hasFill": !hasLineOnly(series), "count": series.getNumPts().length, "canCombine": all.length > 1 && COMBINED.includes(series.asc_getChartType()) && kinds.every((kind) => COMBINED.includes(kind.getChartType()))
			}))
		};
	};

	const { barNormal, barStacked, barStackedPer, lineNormal, lineNormalMarker, lineStacked, lineStackedMarker, lineStackedPer, lineStackedPerMarker, areaNormal, areaStacked, areaStackedPer } = Asc.c_oAscChartTypeSettings;
	const COMBINED = [barNormal, barStacked, barStackedPer, lineNormal, lineNormalMarker, lineStacked, lineStackedMarker, lineStackedPer, lineStackedPerMarker, areaNormal, areaStacked, areaStackedPer]; // may be together in a chart

	const CHANGES = {
		"title": putTitle, "labels": putLabels, "table": putTable,
		"legend"(chart, place) {
			const isOver = LEGEND.leftOverlay === place || LEGEND.rightOverlay === place;
			if (LEGEND.none === place)
				return chart.chart.setLegend(null);
			if (!chart.chart.legend) {
				chart.chart.setLegend(new AscFormat.CLegend());
				styled(chart, chart.chart.legend);
			}
			chart.chart.legend.setLegendPos(LEGEND.leftOverlay === place ? LEGEND.left : LEGEND.rightOverlay === place ? LEGEND.right : place);
			chart.chart.legend.setOverlay(isOver);
			chart.chart.legend.setLayout(new AscFormat.CLayout()); // else it would stay where it is
		},
		"axis": (chart, { "index": i, ...now }) => putAxis(chart, i, now),
		"trend": (chart, { "series": i, "now": now }) => chosenSeries(chart, i).forEach((series) => putTrend(series, now)),
		"errors": (chart, { "series": i, "now": now }) => chosenSeries(chart, i).forEach((series) => putErrors(series, now)),
		"barsBetween": (chart, on) => on ? barsBetween(chart).createUpDownBars() : barsBetween(chart).setUpDownBars(null),
		"dropLines": (chart, on) => withDropLines(chart).setDropLines(on ? new AscFormat.CSpPr() : null),
		"highLow": (chart, on) => barsBetween(chart).setHiLowLines(on ? new AscFormat.CSpPr() : null),
		"gap": (chart, percent) => kindsOf(chart).forEach((kind) => kind.setGapWidth && kind.setGapWidth(percent)),
		"overlap": (chart, percent) => kindsOf(chart).forEach((kind) => kind.setOverlap && kind.setOverlap(percent)),
		"hole": (chart, percent) => kindsOf(chart).forEach((kind) => kind.setHoleSize && kind.setHoleSize(percent)),
		"turn": (chart, degrees) => kindsOf(chart).forEach((kind) => kind.setFirstSliceAng && kind.setFirstSliceAng(degrees)),
		"view"(chart, now) {
			const view = chart.getView3d().createDuplicate();
			if (now["x"] !== undefined)
				view.rotX = now["x"];
			if (now["y"] !== undefined)
				view.rotY = now["y"];
			if (now["straight"] !== undefined)
				view.asc_setRightAngleAxes(now["straight"]);
			chart.changeView3d(view);
		},
		"smooth": (chart, { "series": i, "now": on }) => seriesOf(chart)[i].setSmooth(on),
		"apart": (chart, { "series": i, "now": percent }) => chosenSeries(chart, i).forEach((series) => { series.setExplosion(percent); (series.dPt || []).forEach((point) => point.setExplosion(percent)); }),
		"points"(chart, { "series": i, "now": now }) {
			const series = seriesOf(chart)[i], marker = series.marker ? series.marker.createDuplicate() : new AscFormat.CMarker(), old = points(series);
			marker.setSymbol(now["symbol"] === undefined ? old["symbol"] : now["symbol"]);
			marker.setSize(now["size"] === undefined ? old["size"] : now["size"]);
			if (AscFormat.SYMBOL_NONE === marker.symbol)
				marker.setSpPr(null);
			series.setMarker(marker);
			(series.dPt || []).forEach((point) => point.setMarker(null));
		},
		"second": (chart, { "series": i, "now": on }) => seriesOf(chart)[i].tryChangeSeriesAxisType(on),
		"kind": (chart, { "series": i, "now": type }) => seriesOf(chart)[i].tryChangeChartType(type)
	};
	/** @param {object} now  what is to be changed, with the names that chart() has. One step to undo */
	Daftar["changeChart"] = (api, now) => change(api, (chart) => Object.keys(now).forEach((name) => CHANGES[name](chart, now[name])));

	/** Another kind of chart. @returns {boolean} whether its numbers can be shown like that */
	Daftar["changeChartType"] = function (api, type) {
		const { stock, comboCustom, comboAreaBar, comboBarLine, comboBarLineSecondary } = Asc.c_oAscChartTypeSettings, chart = chosenChart(api);
		if (stock === type && !chart.canChangeToStockChart() || [comboCustom, comboAreaBar, comboBarLine, comboBarLineSecondary].includes(type) && !chart.canChangeToComboChart())
			return false;
		change(api, (chart) => chart.changeChartType(type));
		return true;
	};
	/** @param {number} style  as in the pictures of asc_getChartPreviews(): the first one is 1 */
	Daftar["changeChartStyle"] = (api, style) => change(api, (chart) => chart.applyChartStyleByIds(AscCommon.g_oChartStyles[chart.getChartType()][style - 1]));
})();
