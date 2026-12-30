// Looks of cells that depend on what is in them. The menus see each rule as plain data:
//   {id, kind, cells, isHere, isStopping, values, text, when, count, isPercent, how, look, points, bar, isValueShown, icons}
// kind: one of KINDS. cells: like "A1:B4". values, text: as the person types them. look: see lookOf. points: the limits of
// bars, colours and signs, {type, value, colour, isFrom}. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const {ECfOperator: IS, ECfvoType: LIMIT, ST_TimePeriod: WHEN, EDataBarAxisPosition: AXIS, EDataBarDirection: SIDE} = AscCommonExcel, {ECfType: TYPE, EIconSetType: SIGNS} = Asc;
	const KINDS = { // how the engine says it
		"greater": [TYPE.cellIs, IS.Operator_greaterThan], "less": [TYPE.cellIs, IS.Operator_lessThan], "between": [TYPE.cellIs, IS.Operator_between], "equal": [TYPE.cellIs, IS.Operator_equal],
		"greaterEqual": [TYPE.cellIs, IS.Operator_greaterThanOrEqual], "lessEqual": [TYPE.cellIs, IS.Operator_lessThanOrEqual], "notBetween": [TYPE.cellIs, IS.Operator_notBetween], "notEqual": [TYPE.cellIs, IS.Operator_notEqual],
		"contains": [TYPE.containsText, IS.Operator_containsText], "notContains": [TYPE.notContainsText, IS.Operator_notContains], "begins": [TYPE.beginsWith, IS.Operator_beginsWith], "ends": [TYPE.endsWith, IS.Operator_endsWith],
		"date": [TYPE.timePeriod], "duplicate": [TYPE.duplicateValues], "unique": [TYPE.uniqueValues], "top": [TYPE.top10], "bottom": [TYPE.top10], "average": [TYPE.aboveAverage],
		"blank": [TYPE.containsBlanks], "notBlank": [TYPE.notContainsBlanks], "error": [TYPE.containsErrors], "notError": [TYPE.notContainsErrors], "formula": [TYPE.expression],
		"bar": [TYPE.dataBar], "scale": [TYPE.colorScale], "signs": [TYPE.iconSet]
	};
	const LIMITS = {
		"number": LIMIT.Number, "percent": LIMIT.Percent, "percentile": LIMIT.Percentile, "formula": LIMIT.Formula,
		"lowest": LIMIT.Minimum, "highest": LIMIT.Maximum, "autoLow": LIMIT.AutoMin, "autoHigh": LIMIT.AutoMax
	};
	const WITH_VALUE = ["number", "percent", "percentile", "formula"];
	const AXES = {"automatic": AXIS.automatic, "middle": AXIS.middle, "none": AXIS.none}, SIDES = {"context": SIDE.context, "right": SIDE.leftToRight, "left": SIDE.rightToLeft};
	const nameIn = (values, value) => Object.keys(values).find((name) => values[name] === value);

	// What a rule asks about the first of its cells. Excel wants this beside the kind of the rule.
	const ofText = {
		"contains": (text, cell) => `NOT(ISERROR(SEARCH(${text},${cell})))`, "notContains": (text, cell) => `ISERROR(SEARCH(${text},${cell}))`,
		"begins": (text, cell) => `LEFT(${cell},LEN(${text}))=${text}`, "ends": (text, cell) => `RIGHT(${cell},LEN(${text}))=${text}`
	};
	const ofCell = {
		"blank": (cell) => `LEN(TRIM(${cell}))=0`, "notBlank": (cell) => `LEN(TRIM(${cell}))>0`, "error": (cell) => `ISERROR(${cell})`, "notError": (cell) => `NOT(ISERROR(${cell}))`
	};
	const month = (cell, day) => `AND(MONTH(${cell})=MONTH(${day}),YEAR(${cell})=YEAR(${day}))`;
	const ofDay = {
		"yesterday": (cell) => `FLOOR(${cell},1)=TODAY()-1`, "today": (cell) => `FLOOR(${cell},1)=TODAY()`, "tomorrow": (cell) => `FLOOR(${cell},1)=TODAY()+1`,
		"last7Days": (cell) => `AND(TODAY()-FLOOR(${cell},1)<=6,FLOOR(${cell},1)<=TODAY())`,
		"lastWeek": (cell) => `AND(TODAY()-ROUNDDOWN(${cell},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${cell},0)<(WEEKDAY(TODAY())+7))`,
		"thisWeek": (cell) => `AND(TODAY()-ROUNDDOWN(${cell},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${cell},0)-TODAY()<=7-WEEKDAY(TODAY()))`,
		"nextWeek": (cell) => `AND(ROUNDDOWN(${cell},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${cell},0)-TODAY()<(15-WEEKDAY(TODAY())))`,
		"lastMonth": (cell) => month(cell, "EDATE(TODAY(),0-1)"), "thisMonth": (cell) => month(cell, "TODAY()"), "nextMonth": (cell) => month(cell, "EDATE(TODAY(),0+1)")
	};
	const PERIODS = {
		"yesterday": WHEN.yesterday, "today": WHEN.today, "tomorrow": WHEN.tomorrow, "last7Days": WHEN.last7Days, "lastWeek": WHEN.lastWeek, "thisWeek": WHEN.thisWeek, "nextWeek": WHEN.nextWeek,
		"lastMonth": WHEN.lastMonth, "thisMonth": WHEN.thisMonth, "nextMonth": WHEN.nextMonth
	};

	// ---- cells and formulas ----

	const sheetOf = (api) => api.wbModel.getActiveWs();
	const inLetters = (act) => { let result; AscCommonExcel.executeInR1C1Mode(false, () => { result = act(); }); return result; };
	const namesOf = (ranges) => inLetters(() => (ranges || []).map((range) => range.getName()).join(", "));
	/** The upper left corner: the formulas of a rule are written for it. */
	const cornerOf = (ranges) => ({row: Math.min(...ranges.map(({r1}) => r1)), col: Math.min(...ranges.map(({c1}) => c1))});
	const nameOfCell = ({row, col}) => inLetters(() => new Asc.Range(col, row, col, row).getName());
	const inQuotes = (text) => `"${text.replace(/"/g, '""')}"`;
	const isNumber = (text) => "" !== text && isFinite(text);

	/** The formula of what a person has typed: a number, a day, a word, or a formula with "=" before it. */
	function toFormula(api, text) {
		if ("=" === text[0])
			return text.slice(1);
		if (/^(true|false)$/i.test(text))
			return text.toUpperCase();
		const plain = text.replace(/[\u0966-\u096f]/g, (digit) => String(digit.charCodeAt(0) - 0x0966)), {g_oFormatParser: reader} = AscCommon;
		if (reader.isLocaleNumber(plain))
			return String(reader.parseLocaleNumber(plain));
		const read = reader.parse(plain);
		return read ? String(read.value) : inQuotes(text);
	}
	/** The other way round. cell: a day is shown like the days in this cell */
	function toText(api, formula, cell) {
		if (null === formula || undefined === formula)
			return "";
		formula = String(formula);
		const [, word] = formula.match(/^"((?:[^"]|"")*)"$/) || [];
		if (undefined !== word)
			return word.replace(/""/g, '"');
		if (/^(TRUE|FALSE)$/.test(formula))
			return formula;
		if (!isNumber(formula))
			return "=" + formula;
		const format = cell && cell.getNumFormat();
		if (!format || !format.isDateTimeFormat())
			return formula;
		const shown = AscCommon.oNumFormatCache.get(format.sFormat).formatToChart(Number(formula)), read = AscCommon.g_oFormatParser.parse(shown);
		return read && read.value === Number(formula) ? shown : formula;
	}
	const parsed = (sheet, formula) => { const made = new AscCommonExcel.parserFormula(formula, null, sheet); made.parse(true, true); return made; };
	/** What is wrong with a formula: "formula", "single" for more than one cell, "absolute" for a cell without $ signs where that can't be, or null. */
	function faultOf(api, type, formula) {
		const [code] = api.asc_isValidDataRefCf(type, [["=" + formula, LIMIT.Formula]]) || [], {ID} = Asc.c_oAscError;
		if (undefined === code)
			return null;
		return ID.NotSingleReferenceCannotUsed === code ? "single" : ID.CannotUseRelativeReference === code ? "absolute" : "formula";
	}
	function formulaOf(text) {
		const formula = new AscCommonExcel.CFormulaCF();
		formula.Text = text;
		return formula;
	}
	/** The rule counts for other cells from now on. Its formulas go along as if they were copied. */
	function moveTo(sheet, rule, ranges) {
		const from = cornerOf(rule.ranges), to = cornerOf(ranges), offset = new AscCommon.CellBase(to.row - from.row, to.col - from.col);
		rule.ranges = ranges;
		if (!offset.row && !offset.col)
			return;
		rule.aRuleElements = rule.aRuleElements.map(function (element) {
			if (!(element instanceof AscCommonExcel.CFormulaCF))
				return element;
			const formula = parsed(sheet, element.Text);
			formula.changeOffset(offset);
			return formulaOf(formula.assembleLocale(AscCommonExcel.cFormulaFunctionToLocale, true));
		});
	}

	// ---- a rule as plain data ----

	const hexOf = (colour) => colour ? Daftar["hexOf"](colour) : null;
	const toColour = (hex) => hex ? new AscCommonExcel.RgbColor(parseInt(hex, 16)) : null;
	/** {fill, colour, line, bold, italic, underline, strike}. Colours like "FF0000", or null: that stays as it is in the cell. */
	function lookOf(rule) {
		const {dxf} = rule, font = dxf && dxf.font, line = dxf && dxf.border && [dxf.border.t, dxf.border.l].find((one) => one && !one.isEmpty());
		return {
			"fill": hexOf(dxf && dxf.fill && dxf.fill.getSolidFill()), "colour": hexOf(font && font.c), "line": line ? hexOf(line.c) || "000000" : null,
			"bold": Boolean(font && font.b), "italic": Boolean(font && font.i), "underline": Boolean(font && font.u && Asc.EUnderline.underlineNone !== font.u), "strike": Boolean(font && font.s)
		};
	}
	const signsOf = (set) => (AscCommonExcel.getCFIconsByType()[set] || []).map((number) => number - 1);
	/** The pictures of the signs from the smallest number to the largest: places in Daftar.rulePictures, null for none. */
	function iconsOf(element) {
		if (element.aIconSets && element.aIconSets.length)
			return element.aIconSets.map(({IconSet, IconId}) => SIGNS.NoIcons === IconSet ? null : signsOf(IconSet)[IconId]);
		const icons = signsOf(element.IconSet);
		return element.Reverse ? icons.reverse() : icons;
	}
	function barOf(element) {
		const isAxisHidden = AXIS.automatic === element.AxisPosition && !element.AxisColor, isSame = element.NegativeBarColorSameAsPositive || !element.NegativeColor;
		return {
			"colour": hexOf(element.Color), "isFaded": Boolean(element.Gradient), "line": hexOf(element.BorderColor), "negative": isSame ? null : hexOf(element.NegativeColor),
			"negativeLine": element.NegativeBarBorderColorSameAsPositive ? null : hexOf(element.NegativeBorderColor), "axisColour": hexOf(element.AxisColor),
			"axis": isAxisHidden ? "none" : nameIn(AXES, element.AxisPosition), "side": nameIn(SIDES, element.Direction)
		};
	}
	function kindOf(rule) {
		if (TYPE.top10 === rule.type)
			return rule.bottom ? "bottom" : "top";
		return Object.keys(KINDS).find((kind) => KINDS[kind][0] === rule.type && (TYPE.cellIs !== rule.type || KINDS[kind][1] === rule.operator)) || "formula";
	}
	function dataOf(api, rule) {
		const sheet = sheetOf(api), corner = cornerOf(rule.ranges), cell = sheet.getCell3(corner.row, corner.col), kind = kindOf(rule), [element, second] = rule.aRuleElements;
		const data = {
			"id": rule.id, "kind": kind, "cells": namesOf(rule.ranges), "first": nameOfCell(corner), "isStopping": Boolean(rule.stopIfTrue), "look": lookOf(rule),
			"values": ["", ""], "text": "", "when": nameIn(PERIODS, rule.timePeriod) || "today", "count": rule.rank ? String(rule.rank) : "10", "isPercent": Boolean(rule.percent), "how": "above"
		};
		if (TYPE.cellIs === rule.type || TYPE.expression === rule.type)
			data["values"] = [element, second].map((one) => one ? TYPE.expression === rule.type ? "=" + one.Text : toText(api, one.Text, cell) : "");
		else if (ofText[kind])
			data["text"] = null !== rule.text ? rule.text : second ? toText(api, second.Text) : "";
		else if (TYPE.aboveAverage === rule.type)
			data["how"] = (rule.aboveAverage ? "above" : "below") + (rule.stdDev || (rule.equalAverage ? "Equal" : ""));
		else if (["bar", "scale", "signs"].includes(kind)) {
			data["points"] = element.aCFVOs.map((point, i) => ({
				"type": nameIn(LIMITS, point.Type) || "number", "value": toText(api, point.Val), "isFrom": Boolean(point.Gte), "colour": element.aColors ? hexOf(element.aColors[i]) : null
			}));
			data["isValueShown"] = false !== element.ShowValue;
			if ("bar" === kind)
				data["bar"] = barOf(element);
			if ("signs" === kind)
				data["icons"] = iconsOf(element);
		}
		return data;
	}

	const allRules = (api) => api.wbModel.getRulesByType(Asc.c_oAscSelectionForCFType.worksheet) || [];
	const chosenRanges = (sheet) => sheet.selectionRange.ranges.map((range) => new Asc.Range(range.c1, range.r1, range.c2, range.r2));

	/** The rules of this sheet, the ones that win first. isHere: for one of the chosen cells. */
	Daftar["rules"] = function (api) {
		const chosen = chosenRanges(sheetOf(api));
		return allRules(api).filter(({ranges, pivot}) => ranges && ranges.length && !pivot).map((rule) => ({...dataOf(api, rule), "isHere": rule.ranges.some((range) => chosen.some((one) => one.isIntersect(range)))}));
	};
	/** The chosen cells, and the first of them, for which formulas are written. */
	Daftar["ruleCells"] = function (api) {
		const ranges = chosenRanges(sheetOf(api));
		return {"cells": namesOf(ranges), "first": nameOfCell(cornerOf(ranges))};
	};
	/** The signs: `pictures` holds the addresses of all of them, `sets` those that belong together, from the smallest number to the largest. */
	Daftar["ruleSigns"] = (api) => ({"pictures": AscCommonExcel.getFullCFIcons(), "sets": AscCommonExcel.getCFIconsByType().map((set) => set.map((number) => number - 1))});

	/** Excel's own bars and scales: {bars: [{colour, isFaded}], scales: [the colours of one, that of the smallest number first]}. */
	Daftar["rulePresets"] = function () {
		const all = AscCommonExcel.getFullCFPresets(), {dataBar, colorScale} = Asc.c_oAscCFRuleTypeSettings, hex = (number) => number.toString(16).padStart(6, "0").toUpperCase();
		return {"bars": all[dataBar].map(([, , colour, isFaded]) => ({"colour": hex(colour), "isFaded": isFaded})), "scales": all[colorScale].map((limits) => limits.map(([, , colour]) => hex(colour)))};
	};

	// ---- plain data as a rule ----

	const fail = (problem) => { throw {"problem": problem}; };
	/** What was typed as a formula that can be kept, or a word for what is wrong with it. */
	function checked(api, type, text) {
		text = text.trim();
		if (!text || "=" === text)
			fail("empty");
		const formula = toFormula(api, text), fault = "=" === text[0] ? faultOf(api, type, formula) : null;
		if (fault)
			fail(fault);
		return formula;
	}
	function putValues(api, rule, data, cell) {
		const {"kind": kind, "values": values} = data;
		if ("formula" === kind) {
			const [text] = values;
			rule.aRuleElements = [formulaOf(checked(api, TYPE.expression, !text.trim() || "=" === text.trim()[0] ? text : "=" + text.trim()))];
		} else if (TYPE.cellIs === rule.type)
			rule.aRuleElements = (IS.Operator_between === rule.operator || IS.Operator_notBetween === rule.operator ? values : values.slice(0, 1)).map((text) => formulaOf(checked(api, TYPE.cellIs, text)));
		else if (ofText[kind]) {
			const {"text": text} = data;
			if (!text)
				fail("empty");
			const isFormula = "=" === text[0] && text.length > 1, formula = isFormula ? checked(api, TYPE.expression, text) : inQuotes(text);
			rule.text = isFormula ? null : text;
			rule.aRuleElements = [formulaOf(ofText[kind](formula, cell)), ...(isFormula ? [formulaOf(formula)] : [])];
		} else if (ofCell[kind])
			rule.aRuleElements = [formulaOf(ofCell[kind](cell))];
		else if ("date" === kind) {
			rule.timePeriod = PERIODS[data["when"]];
			rule.aRuleElements = [formulaOf(ofDay[data["when"]](cell))];
		} else if (TYPE.top10 === rule.type) {
			const count = Number(toFormula(api, data["count"].trim() || "0")), {"isPercent": isPercent} = data;
			if (!Number.isInteger(count) || count < 1 || count > (isPercent ? 100 : 1000))
				fail(isPercent ? "countPercent" : "count");
			rule.rank = count;
			rule.percent = isPercent;
			rule.bottom = "bottom" === kind;
		} else if (TYPE.aboveAverage === rule.type) {
			const [, side, more] = data["how"].match(/^(above|below)(.*)$/);
			rule.aboveAverage = "above" === side;
			rule.equalAverage = "Equal" === more;
			rule.stdDev = isNumber(more) ? Number(more) : null;
		}
	}
	/** Only what is different changes: a rule from a file can have more in its look than the menus show. */
	function putLook(rule, look) {
		const old = lookOf(rule), isNew = (part) => look[part] !== old[part];
		if (!Object.keys(old).some(isNew))
			return;
		const dxf = rule.dxf ? rule.dxf.clone() : new AscCommonExcel.CellXfs(), toAsc = (hex) => Asc.colorObjToAscColor(toColour(hex));
		if (isNew("fill"))
			dxf.asc_setFillColor(look["fill"] ? toAsc(look["fill"]) : null);
		if (["colour", "bold", "italic", "underline", "strike"].some(isNew)) {
			const font = dxf.font ? dxf.font.clone() : new AscCommonExcel.Font();
			if (isNew("colour"))
				font.setColor(toColour(look["colour"]));
			if (isNew("bold"))
				font.setBold(look["bold"] || null);
			if (isNew("italic"))
				font.setItalic(look["italic"] || null);
			if (isNew("underline"))
				font.setUnderline(look["underline"] ? Asc.EUnderline.underlineSingle : null);
			if (isNew("strike"))
				font.setStrikeout(look["strike"] || null);
			dxf.font = font;
		}
		if (isNew("line")) {
			const {Top, Left, Bottom, Right} = Asc.c_oAscBorderOptions, lines = [];
			if (look["line"])
				for (const side of [Top, Left, Bottom, Right])
					lines[side] = new Asc.asc_CBorder(Asc.c_oAscBorderStyles.Thin, toAsc(look["line"]));
			dxf.asc_setBorder(lines);
			if (!look["line"])
				dxf.border = null;
		}
		rule.dxf = dxf;
	}
	/** The limits of bars, colours and signs. */
	function limitsOf(api, type, points) {
		let last = null;
		return points.map(function (point, i) {
			const {"type": kind, "value": text, "isFrom": isFrom} = point, limit = new AscCommonExcel.CConditionalFormatValueObject();
			limit.Type = LIMITS[kind];
			limit.Gte = isFrom;
			if (!WITH_VALUE.includes(kind)) {
				last = null;
				return limit;
			}
			limit.Val = checked(api, type, text);
			const isPart = "percent" === kind || "percentile" === kind, isFormula = !isNumber(limit.Val);
			if (isFormula && ("percentile" === kind || "=" !== text.trim()[0]))
				fail(isPart ? "percent" : "number");
			if (isPart && !isFormula && (Number(limit.Val) < 0 || Number(limit.Val) > 100))
				fail("percent");
			if (last && !isFormula && last.kind === kind && last.value > Number(limit.Val) && !(TYPE.iconSet === type && 1 === i))
				fail("order");
			last = isFormula ? null : {kind, value: Number(limit.Val)};
			return limit;
		});
	}
	function putBar(element, bar, old) {
		const isNew = (part) => bar[part] !== old[part];
		element.Gradient = bar["isFaded"];
		if (isNew("colour"))
			element.Color = toColour(bar["colour"]);
		if (isNew("line"))
			element.BorderColor = toColour(bar["line"]);
		if (isNew("negative")) {
			element.NegativeBarColorSameAsPositive = !bar["negative"];
			element.NegativeColor = toColour(bar["negative"]);
		}
		if (isNew("line") || isNew("negativeLine")) {
			element.NegativeBarBorderColorSameAsPositive = !bar["negativeLine"];
			element.NegativeBorderColor = bar["line"] ? toColour(bar["negativeLine"]) : null;
		}
		if (isNew("axisColour"))
			element.AxisColor = toColour(bar["axisColour"]);
		if (isNew("axis"))
			element.AxisPosition = AXES[bar["axis"]];
		if (isNew("side"))
			element.Direction = SIDES[bar["side"]];
	}
	const areSame = (a, b) => a.length === b.length && a.every((one, i) => one === b[i]);
	function putIcons(element, icons) {
		if (areSame(icons, iconsOf(element)))
			return;
		const sets = AscCommonExcel.getCFIconsByType().map((set, i) => signsOf(i)), as = (isTurned) => sets.findIndex((set) => areSame(isTurned ? set.slice().reverse() : set, icons));
		const [same, turned] = [as(false), as(true)];
		element.aIconSets = [];
		element.Reverse = same < 0 && turned >= 0;
		if (same >= 0 || turned >= 0) {
			element.IconSet = same >= 0 ? same : turned;
			return;
		}
		element.IconSet = sets.findIndex((set) => set.length === icons.length);
		element.aIconSets = icons.map(function (icon) {
			const made = new AscCommonExcel.CConditionalFormatIconSet(), set = null === icon ? -1 : sets.findIndex((set) => set.includes(icon));
			made.IconSet = set < 0 ? SIGNS.NoIcons : set;
			made.IconId = set < 0 ? 0 : sets[set].indexOf(icon);
			return made;
		});
	}
	function putPicture(api, rule, data, old) {
		const [now] = rule.aRuleElements, element = now.clone(), {"points": points} = data;
		if (JSON.stringify(points) !== JSON.stringify(old["points"]))
			element.aCFVOs = limitsOf(api, rule.type, points);
		if ("scale" === data["kind"])
			element.aColors = points.map(({"colour": hex}, i) => old["points"][i] && old["points"].length === points.length && hex === old["points"][i]["colour"] ? now.aColors[i] : toColour(hex));
		else
			element.ShowValue = data["isValueShown"];
		if ("bar" === data["kind"])
			putBar(element, data["bar"], old["bar"]);
		if ("signs" === data["kind"])
			putIcons(element, data["icons"]);
		rule.aRuleElements = [element];
	}

	function copyOf(rule) {
		const copy = rule.clone();
		copy.id = rule.id;
		return copy;
	}
	/** Puts changed rules in the place of those with the same id. */
	function replace(api, rules, gone) {
		const all = [];
		all[api.wbModel.nActive] = rules;
		api.asc_setCF(all, gone || null);
	}

	/**
	 * Makes a rule for the chosen cells, or changes the one with this id.
	 * @returns {string|null} what is wrong with it: "empty", "formula", "single", "absolute", "count", "countPercent", "number", "percent" or "order". Nothing has changed then.
	 */
	Daftar["putRule"] = function (api, data) {
		const sheet = sheetOf(api), known = data["id"] ? sheet.getCFRuleById(data["id"]) : null, old = known && dataOf(api, known), [type, operator] = KINDS[data["kind"]];
		const rule = known ? copyOf(known) : new AscCommonExcel.CConditionalFormattingRule();
		if (!known)
			rule.ranges = chosenRanges(sheet);
		rule.stopIfTrue = data["isStopping"];
		try {
			if (data["points"])
				putPicture(api, rule, data, old);
			else {
				if (!old || JSON.stringify({...old, "look": null, "isStopping": null}) !== JSON.stringify({...data, "look": null, "isStopping": null, "isHere": undefined})) {
					Object.assign(rule, new AscCommonExcel.CConditionalFormattingRule(), {id: rule.id, ranges: rule.ranges, priority: rule.priority, dxf: rule.dxf, stopIfTrue: rule.stopIfTrue});
					rule.type = type;
					rule.operator = undefined === operator ? null : operator;
					putValues(api, rule, data, nameOfCell(cornerOf(rule.ranges)));
				}
				putLook(rule, data["look"]);
			}
		} catch (fault) {
			if (!fault["problem"])
				throw fault;
			return fault["problem"];
		}
		if (known)
			replace(api, [rule]);
		else
			api.asc_setCF([rule]);
		return null;
	};
	/** The rules in a new order. @param {string[]} ids  all of them */
	Daftar["orderRules"] = function (api, ids) {
		const changed = allRules(api).map(copyOf).filter((rule) => { const place = ids.indexOf(rule.id) + 1, isNew = place > 0 && place !== rule.priority; rule.priority = place || rule.priority; return isNew; });
		if (changed.length)
			replace(api, changed);
	};
	Daftar["removeRule"] = (api, id) => api.asc_setCF(null, [id]);
	/** The rule counts for the chosen cells instead of its own. */
	Daftar["moveRule"] = function (api, id) {
		const sheet = sheetOf(api), rule = copyOf(sheet.getCFRuleById(id));
		moveTo(sheet, rule, chosenRanges(sheet));
		replace(api, [rule]);
	};
	/** Takes away the rules of the chosen cells, of their table or of the sheet. Other cells of the same rules keep them. @param {"cells"|"table"|"sheet"} where */
	Daftar["clearRules"] = function (api, where) {
		const sheet = sheetOf(api), table = "table" === where && Daftar["sheetTable"](api) && sheet.TableParts[sheet.autoFilters.searchRangeInTableParts(sheet.selectionRange.getLast())];
		const cleared = "cells" === where ? chosenRanges(sheet) : table ? [table.Ref] : null, gone = [], changed = [];
		for (const rule of allRules(api)) {
			const rest = cleared ? cleared.reduce((left, range) => left.flatMap((one) => range.isIntersect(one) ? range.difference(one) : [one]), rule.ranges) : [];
			if (!rest.length)
				gone.push(rule.id);
			else if (rest.length !== rule.ranges.length || rest.some((one, i) => one !== rule.ranges[i])) {
				const copy = copyOf(rule);
				moveTo(sheet, copy, rest);
				changed.push(copy);
			}
		}
		if (gone.length || changed.length)
			replace(api, changed, gone);
	};
	/** Bars, colours or signs as Excel offers them, for the chosen cells. @param {"bar"|"scale"|"signs"} kind  @param {number} number  which of them */
	Daftar["putRulePreset"] = function (api, kind, number) {
		const {dataBar, colorScale, icons} = Asc.c_oAscCFRuleTypeSettings;
		api.asc_setCF(null, null, ["bar" === kind ? dataBar : "scale" === kind ? colorScale : icons, number]);
	};
})();
