// What the fields of a form do by themselves: refuse what does not fit, show a number or a date in its own way, and count.
// PDFs say so in small scripts. The ready-made functions that nearly all of them call are in the engine; the few words around them
// are read by form-language.js. A script that is not understood does nothing, and the person learns that the form has one.
// Compiled together with the editor for documents, which the viewer of PDFs is a part of.
(function (window) {
	const Daftar = window["Daftar"];
	const Script = AscPDF.CActionRunScript.prototype;
	const KINDS = AscPDF.FIELD_TYPES, FORMATS = AscPDF.FormatType;
	const READY = [ // functions of the engine. Two more are here anew: AFSimple_Calculate and AFRange_Validate
		"AFNumber_Format", "AFNumber_Keystroke", "AFPercent_Format", "AFPercent_Keystroke", "AFDate_Format", "AFDate_Keystroke", "AFDate_FormatEx", "AFDate_KeystrokeEx",
		"AFTime_Format", "AFTime_Keystroke", "AFTime_FormatEx", "AFTime_KeystrokeEx", "AFSpecial_Format", "AFSpecial_Keystroke", "AFSpecial_KeystrokeEx"
	];
	const COLORS = ["black", "white", "red", "green", "blue", "cyan", "magenta", "yellow", "gray", "ltGray", "dkGray", "transparent"];

	const never = () => { throw new Error("not understood"); };

	let told = {};
	/**
	 * What the scripts had to tell since the last time this was asked.
	 * @returns {{said?: string, least?: number, most?: number, isStrange?: boolean}} said: a message of the form itself. least, most: the range that was not kept.
	 *   isStrange: a script was not understood
	 */
	Daftar["toldByScripts"] = function () {
		const now = told;
		told = {};
		return now;
	};

	// ---- numbers ----

	/** Digits as in English. */
	const inLatin = (text) => String(text).replace(/[\u0966-\u096F]/g, function (digit) { return String(digit.charCodeAt(0) - 0x0966); });
	Daftar["inLatin"] = inLatin;

	/** @returns {boolean|undefined} undefined: the field has no format for numbers */
	function isCommaDecimal(field) {
		const isNumber = field.GetFormatType && -1 !== [FORMATS.NUMBER, FORMATS.PERCENTAGE].indexOf(field.GetFormatType());
		return isNumber ? -1 !== [2, 3].indexOf(Number(field.GetFormatArgs()[1])) : undefined;
	}
	Daftar["isCommaDecimal"] = isCommaDecimal;

	/** The number in a text, with groups as in India or elsewhere. The one of the engine takes 1,234.50 for 1.234, and -5 for 5. */
	function numberIn(text, isComma) {
		const latin = inLatin(text);
		const isDecimal = undefined !== isComma ? isComma : /^[^.,]*,(?!\d{3}(?:\D|$))\d/.test(latin) || /\.\d{3}(?:\.\d{3})*,\d/.test(latin);
		const found = /-?(?:\d+\.?\d*|\.\d+)/.exec(latin.replace(isDecimal ? /[.'\s]/g : /[,'\s]/g, "").replace(",", "."));
		return found ? Number(found[0]) : 0;
	}
	/** @returns {string} as this field has it. A number that is none leaves it empty */
	function textOf(value, field) {
		if ("number" !== typeof value)
			return undefined === value || null === value ? "" : String(value);
		if (!isFinite(value))
			return "";
		const text = String(Number(value.toPrecision(14))); // 0.1 + 0.2 is not 0.30000000000000004 for people
		return (/e/.test(text) ? value.toFixed(10).replace(/\.?0+$/, "") : text).replace(".", isCommaDecimal(field) ? "," : ".");
	}

	// ---- fields as scripts see them ----

	/** @returns {CBaseField[]} one for each name. name: of a field, or of a group of them */
	function fieldsBy(doc, name) {
		const names = new Set();
		return doc.GetAllWidgets(String(name)).filter(function (field) {
			const isNew = !names.has(field.GetFullName());
			names.add(field.GetFullName());
			return isNew;
		});
	}
	function rawOf(doc, field) {
		if (-1 === [KINDS.checkbox, KINDS.radiobutton].indexOf(field.GetType()))
			return textOf(field.GetValue ? field.GetValue() : "", field);
		const chosen = doc.GetAllWidgets(field.GetFullName()).find(function (one) { return one.IsChecked(); });
		return chosen ? textOf(chosen.GetExportValue(), field) : "Off";
	}
	/** What is a number is one for a script too. */
	function valueOf(doc, field) {
		const raw = rawOf(doc, field), isComma = isCommaDecimal(field);
		const isNumber = undefined !== isComma ? "" !== raw : /^-?(?:(?:0|[1-9]\d*)(?:\.\d+)?|\.\d+|[1-9]\d{0,2}(?:,\d{2,3})*,\d{3}(?:\.\d+)?)$/.test(inLatin(raw));
		return isNumber ? numberIn(raw, isComma) : raw;
	}
	function forScript(doc, field) {
		const nothing = {"get": never, "set": function () {}}; // colours do not change what is in a form
		return new Map([
			["name", field.GetFullName()], ["value", {"get": function () { return valueOf(doc, field); }}], ["valueAsString", {"get": function () { return rawOf(doc, field); }}],
			["textColor", nothing], ["fillColor", nothing], ["strokeColor", nothing]
		]);
	}

	// ---- running them ----

	/** @returns {boolean} false: not understood. The form is as it was */
	function run(script, doc, event, field) {
		const name = event["name"], isCount = "Calculate" === name, isLook = "Format" === name;
		const later = [];
		let value = isCount || isLook ? valueOf(doc, field) : event["value"], isSet = false, said, range;

		const part = (key) => ({"get": function () { return event[key]; }, "set": function (now) { event[key] = now; }});
		const its = new Map([
			["value", {"get": function () { return value; }, "set": function (now) { value = now; isSet = true; }}],
			["rc", part("rc")], ["change", part("change")], ["selStart", part("selStart")], ["selEnd", part("selEnd")],
			["willCommit", !!event["willCommit"]], ["name", name], ["type", "Field"], ["target", forScript(doc, field)], ["targetName", field.GetFullName()]
		]);
		const getField = function (wanted) {
			const all = fieldsBy(doc, wanted);
			if (!all.length)
				never();
			const found = forScript(doc, all[0]);
			found.set("getArray", function () { return all.map(function (one) { return forScript(doc, one); }); });
			return found;
		};
		const makeNumber = (what) => "number" === typeof what ? what : null === what || undefined === what || "" === what ? null : numberIn(what);
		const names = new Map([
			["event", its], ["getField", getField],
			["app", new Map([["alert", function (text) { said = String(text); }]])],
			["color", new Map(COLORS.map(function (one) { return [one, one]; }))],
			["Number", Number], ["String", String], ["parseFloat", parseFloat], ["parseInt", parseInt], ["isNaN", isNaN],
			["Math", new Map(["abs", "ceil", "floor", "max", "min", "pow", "round", "sqrt"].map(function (one) { return [one, Math[one]]; }))],
			["AFMakeNumber", makeNumber],
			["AFMergeChange", function () { return String(event["value"]).slice(0, event["selStart"]) + event["change"] + String(event["value"]).slice(event["selEnd"]); }],
			["AFSimple_Calculate", function (what, given) {
				const all = (Array.isArray(given) ? given : String(given).split(",")).flatMap(function (one) { return fieldsBy(doc, String(one).trim()); });
				value = countUp(String(what), all.map(function (one) { return numberIn(rawOf(doc, one), isCommaDecimal(one)); }));
				isSet = true;
			}],
			["AFRange_Validate", function (hasLeast, least, hasMost, most) {
				if ("" === value || undefined === value || null === value)
					return;
				const number = numberIn(value, isCommaDecimal(field));
				range = {"least": hasLeast ? Number(least) : undefined, "most": hasMost ? Number(most) : undefined};
				if (hasLeast && number < Number(least) || hasMost && number > Number(most))
					event["rc"] = false;
			}]
		]);
		names.set("this", new Map([["getField", getField], ["resetForm", function (given) { later.push(function () { startAgain(doc, given); }); }]]));
		READY.forEach(function (one) {
			names.set(one, function () { return AscPDF.Api.Functions[one].apply(null, arguments); });
		});

		const before = doc.event;
		doc.event = event;
		try {
			Daftar["runScript"](script, names);
		} catch (error) {
			told["isStrange"] = true;
			event["rc"] = true;
			if (isLook)
				field.SetFormatValue(field.GetValue(true));
			return false;
		} finally {
			doc.event = before;
		}
		if (said)
			told["said"] = said;
		if (range && !event["rc"])
			Object.assign(told, range);
		if (isSet && isLook)
			doc.GetAllWidgets(field.GetFullName()).forEach(function (one) { one.SetFormatValue(textOf(value, field)); });
		else if (isSet && isCount)
			counted(doc, field, textOf(value, field));
		else if (isSet)
			event["value"] = textOf(value, field);
		later.forEach(function (fn) { fn(); });
		return true;
	}

	function countUp(what, numbers) {
		const sum = numbers.reduce(function (all, one) { return all + one; }, 0);
		switch (what) {
			case "SUM": return sum;
			case "AVG": return numbers.length ? sum / numbers.length : 0;
			case "PRD": return numbers.reduce(function (all, one) { return all * one; }, 1);
			case "MIN": return numbers.length ? Math.min.apply(null, numbers) : 0;
			case "MAX": return numbers.length ? Math.max.apply(null, numbers) : 0;
		}
		return never();
	}
	/** @param {string[]} [names]  of the fields that get back what they began with. Without it all of them */
	function startAgain(doc, names) {
		(names ? names.flatMap(function (name) { return fieldsBy(doc, name); }) : doc.GetAllWidgets().slice()).forEach(function (field) {
			field.Reset();
			doc.AddFieldToCommit(field);
		});
		doc.CommitFields();
		doc.DoCalculateFields();
	}
	/** A counted value goes into the field, unless the form itself refuses it. The engine then takes it over for all fields of this name. */
	function counted(doc, field, text) {
		if (!field.GetFormatType || text === rawOf(doc, field))
			return;
		const checked = Daftar["askField"](field, AscPDF.PDF_TRIGGERS_TYPES.Validate, {"value": text});
		if (checked && !checked["rc"])
			return;
		field.SetValue(checked ? String(checked["value"]) : text);
		field.SetNeedCommit(true);
	}

	/**
	 * Asks the script that a field has for something.
	 * @param {number} type  of AscPDF.PDF_TRIGGERS_TYPES
	 * @returns {object|null} the event as the script left it. null: there is no script
	 */
	Daftar["askField"] = function (field, type, given) {
		const trigger = field.GetTrigger(type), action = trigger && trigger.GetActions()[0];
		if (!action || !action.RunScript)
			return null;
		trigger.SetCallerField(field);
		return action.RunScript(Object.assign({"name": AscPDF.CPdfTrigger.GetName(type), "target": field.GetFormApi(), "rc": true}, given));
	};

	// ---- instead of the engine, which hands them to the browser ----

	Script.RunScript = function (given) {
		const field = this.GetCallerFiled(), doc = field.GetDocument();
		const event = doc.CreateEvent(given || {"name": this.GetTriggerName(), "target": field.GetFormApi(), "rc": true});
		run(this.GetScript(), doc, event, field);
		return event;
	};
	/** For a button. */
	Script.Do = function () {
		const queue = this.GetCallerFiled().GetDocument().GetActionsQueue();
		queue.SetCurAction(this);
		this.RunScript();
		queue.Continue();
	};
})(window);
