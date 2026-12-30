// The fields of a form in a PDF: which there are, and filling them in. The page asks for a text or a choice in its own way, for a
// phone's keyboard, and hands it over here. What the form itself does with it is in form-scripts.js.
// Compiled together with the editor for documents, which the viewer is a part of.
(function (window) {
	const Daftar = window["Daftar"];
	const KINDS = AscPDF.FIELD_TYPES, FORMATS = AscPDF.FormatType, EVENTS = AscPDF.PDF_TRIGGERS_TYPES;
	const NAMES = [["text", KINDS.text], ["tick", KINDS.checkbox], ["radio", KINDS.radiobutton], ["choice", KINDS.combobox], ["list", KINDS.listbox], ["button", KINDS.button], ["sign", KINDS.signature]];
	const NEAR = 10; // px: so far beside a field a finger still means it

	const docOf = (api) => api.DocumentRenderer.getPDFDoc();
	const kindOf = (field) => (NAMES.find(function (one) { return one[1] === field.GetType(); }) || ["other"])[0];
	const isWritten = (field) => KINDS.text === field.GetType() || KINDS.combobox === field.GetType();
	const find = (api, id) => docOf(api).widgets.find(function (field) { return id === field.GetId(); });
	const together = (doc, field) => doc.GetAllWidgets(field.GetFullName());
	const scriptOf = (field, type) => {
		const trigger = field.GetTrigger(type), action = trigger && trigger.GetActions()[0];
		return action && action.GetScript ? action.GetScript() : "";
	};

	// ---- the letters ----

	// The engine fetches a font in the middle of taking a text over, and goes on later. By then the change is no longer one that can
	// be undone, and it has cut signs apart that are longer than two bytes. Here the fonts are there before, see readyForPdfText().
	[AscPDF.CTextField, AscPDF.CComboBoxField].forEach(function (Field) {
		const its = Field.prototype, show = its.UpdateDisplayValue;
		its.UpdateDisplayValue = function (text) {
			const editor = Asc.editor, isLoaded = editor.isDocumentLoadComplete;
			editor.isDocumentLoadComplete = false;
			try {
				show.call(this, text);
			} finally {
				editor.isDocumentLoadComplete = isLoaded;
			}
		};
	});

	/** Fetches the fonts of all fields and that of new texts, with the letters of this text, and then calls done. */
	Daftar["readyForPdfText"] = function (api, text, done) {
		const doc = docOf(api), written = doc.widgets.filter(function (field) { return field.GetTextFontActual && field.GetTextFontActual(); });
		const letters = written.map(function (field) { return (isWritten(field) ? field.GetValue(true) : "") + scriptOf(field, EVENTS.Format); }); // a format has signs of its own, such as that of a currency
		AscFonts.FontPickerByCharacter.getFontsByString(letters.concat(text).join(""));
		if (doc.checkFonts(Array.from(new Set(written.map(function (field) { return field.GetTextFontActual(); }).concat(AscPDF.DEFAULT_FIELD_FONT))), done))
			done();
	};

	// ---- which fields there are ----

	const optionsOf = (field) => (field.GetOptions() || []).map(function (one) { return Array.isArray(one) ? String(one[0]) : String(one); });

	/** What the format of a field wants. @returns {{kind: string, pattern: string}} kind: "", "number", "percent", "date", "time", "special" or "own" */
	function formatOf(field) {
		const kind = {};
		kind[FORMATS.NONE] = "";
		kind[FORMATS.NUMBER] = "number";
		kind[FORMATS.PERCENTAGE] = "percent";
		kind[FORMATS.DATE] = "date";
		kind[FORMATS.TIME] = "time";
		kind[FORMATS.SPECIAL] = "special";
		const type = field.GetFormatType(), name = kind[type];
		return {"kind": undefined === name ? "own" : name, "pattern": FORMATS.DATE === type ? field.GetDateFormat() : ""};
	}

	function about(field) {
		const type = field.GetType(), kind = kindOf(field), name = field.GetFullName() || "";
		const info = {
			"id": field.GetId(), "page": field.GetPage(), "kind": kind, "name": name, "label": field.GetTooltip() || name.split(".").pop(),
			"isFixed": !!field.IsReadOnly(), "isNeeded": !!field.IsRequired()
		};
		if (KINDS.checkbox === type || KINDS.radiobutton === type)
			return Object.assign(info, {"isOn": !!field.IsChecked()});
		if (KINDS.listbox === type)
			return Object.assign(info, {"options": optionsOf(field), "chosen": field.GetCurIdxs(), "isMany": !!field.IsMultipleSelection()});
		if (!isWritten(field))
			return info;
		Object.assign(info, {"text": (field.GetValue(true) || "").replace(/\r\n?/g, "\n"), "format": formatOf(field), "isCounted": "" !== scriptOf(field, EVENTS.Calculate)});
		return Object.assign(info, KINDS.combobox === type
			? {"options": optionsOf(field), "chosen": field.GetCurIdxs().filter(function (i) { return undefined !== i; }), "isFree": !!field.IsEditable()}
			: {"most": field.GetCharLimit() || 0, "isLong": !!field.IsMultiline(), "isSecret": !!field.IsPassword()});
	}

	/**
	 * In the order of the pages, and there as in the file. Those that nobody can see are left out.
	 * @returns {object[]} page counts from 0. kind: "text", "tick", "radio", "choice" (one of several, perhaps also an own text), "list", "button", "sign" or "other"
	 */
	Daftar["fieldsInPdf"] = function (api) {
		const seen = docOf(api).widgets.filter(function (field) { return !field.IsHidden() && 0 <= field.GetPage(); }); // the fields of a page that was taken out are still there
		return seen.map(function (field, i) { return [field, i]; }).sort(function (one, other) { return one[0].GetPage() - other[0].GetPage() || one[1] - other[1]; })
			.map(function (one) { return about(one[0]); });
	};
	Daftar["pdfField"] = function (api, id) {
		const field = find(api, id);
		return field ? about(field) : null;
	};

	/** The field that a finger means. x, y: px in the window @returns {string|null} its id */
	Daftar["pdfFieldAt"] = function (api, x, y) {
		const at = Daftar["placeOnPdfPage"](api, x, y);
		if (!at)
			return null;
		let found = null, least = NEAR / at["scale"];
		docOf(api).widgets.forEach(function (field) {
			if (field.GetPage() !== at["page"] || field.IsHidden())
				return;
			const box = field.GetRect(), far = Math.hypot(Math.max(box[0] - at["x"], 0, at["x"] - box[2]), Math.max(box[1] - at["y"], 0, at["y"] - box[3]));
			if (far < least || !far) {
				least = far;
				found = field.GetId();
			}
		});
		return found;
	};
	const seenAt = function (api, id) {
		const field = find(api, id);
		return field ? Daftar["boxSeenInPdf"](api, field.GetPage(), field.GetRect()) : null;
	};
	Daftar["pdfFieldSeen"] = seenAt;
	Daftar["goToPdfField"] = function (api, id) { Daftar["goToInPdf"](api, function () { return seenAt(api, id); }); };

	// ---- what fits ----

	/** A number as people write it, with groups or the sign of the currency, as the scripts of a form want it. What is none stays as it is, and is refused. */
	function tidyNumber(field, text) {
		const isComma = Daftar["isCommaDecimal"](field), sign = String(field.GetFormatArgs()[4] || "").trim();
		let plain = Daftar["inLatin"](text).replace(/[\s']/g, "");
		if (sign)
			plain = plain.split(sign.replace(/\s/g, "")).join("");
		plain = plain.replace(/^(-?)(?:\u20B9|Rs\.?|INR)/i, "$1");
		if (isComma)
			plain = /^-?\d{1,3}(?:\.\d{3})+(?:,\d*)?$/.test(plain) ? plain.replace(/\./g, "") : -1 === plain.indexOf(",") ? plain.replace(".", ",") : plain;
		else if (/^-?\d{1,3}(?:,\d{2,3})*,\d{3}(?:\.\d*)?$/.test(plain)) // as in India or elsewhere
			plain = plain.replace(/,/g, "");
		const parts = /^(-?[\d.,]+)%$/.exec(plain);
		if (!parts || FORMATS.PERCENTAGE !== field.GetFormatType())
			return plain;
		const part = Number((Number(parts[1].replace(",", ".")) / 100).toPrecision(14));
		return isNaN(part) ? plain : isComma ? String(part).replace(".", ",") : String(part);
	}
	function tidy(field, text) {
		const type = field.GetFormatType(), most = KINDS.text === field.GetType() ? field.GetCharLimit() : 0;
		let value = text;
		if (-1 !== [FORMATS.NUMBER, FORMATS.PERCENTAGE].indexOf(type))
			value = tidyNumber(field, text);
		else if (-1 !== [FORMATS.DATE, FORMATS.TIME, FORMATS.SPECIAL].indexOf(type))
			value = Daftar["inLatin"](text).trim();
		value = KINDS.text === field.GetType() && field.IsMultiline() ? value.replace(/\r?\n/g, "\r") : value.replace(/[\r\n]+/g, " ");
		return most ? Array.from(value).slice(0, most).join("") : value;
	}

	/**
	 * Asks the scripts of a field about a new value. The field is as it was afterwards.
	 * @returns {{value: string, refused: object|null}} value: what they have made of it
	 */
	function asked(doc, field, text) {
		const shown = field.GetValue(true), history = AscCommon.History;
		let value = tidy(field, text);
		Daftar["toldByScripts"]();
		doc.SetWarningInfo(null);
		history.StartNoHistoryMode();
		try {
			const typing = scriptOf(field, EVENTS.Keystroke);
			if (value && typing && !/^\s*AF[A-Z]/.test(typing)) { // an own script may alter every letter that is typed
				const typed = Daftar["askField"](field, EVENTS.Keystroke, {"value": "", "change": value, "willCommit": false, "selStart": 0, "selEnd": 0});
				if (!typed["rc"])
					return {value: value, refused: why(field, null)};
				value = String(typed["change"]);
			}
			field.UpdateDisplayValue(value);
			const done = value ? Daftar["askField"](field, EVENTS.Keystroke, {"value": value, "change": "", "willCommit": true, "selStart": value.length, "selEnd": value.length}) : null;
			if (done && !done["rc"])
				return {value: value, refused: why(field, doc.GetWarningInfo())};
			const kept = Daftar["askField"](field, EVENTS.Validate, {"value": done ? String(done["value"]) : value});
			if (kept && !kept["rc"])
				return {value: value, refused: Object.assign({"kind": "own"}, Daftar["toldByScripts"]())};
			return {value: kept ? String(kept["value"]) : done ? String(done["value"]) : value, refused: null};
		} finally {
			field.UpdateDisplayValue(shown);
			history.EndNoHistoryMode();
		}
	}
	const why = (field, warning) => Object.assign(formatOf(field), warning && warning["format"] ? {"pattern": warning["format"]} : null, Daftar["toldByScripts"]());

	// ---- filling in ----

	/** The rest of the form learns of a new value: what is counted from it is counted again. */
	function countAgain(doc, field) {
		if (!doc.IsNeedDoCalculate())
			return;
		doc.DoCalculateFields(field);
		doc.CommitFields();
	}
	const outcome = (refused) => Object.assign({"refused": refused}, refused ? null : Daftar["toldByScripts"]());

	/**
	 * Writes into a field. The fonts have to be there, see readyForPdfText().
	 * @returns {{refused: object|null, said?: string, isStrange?: boolean}} refused: why the form does not take it, and then the field is as it was:
	 *   {kind, pattern} of the format that is wanted, {least, most} of the range, or {said}, a message of the form. isStrange: it has a script that was not understood
	 */
	Daftar["fillPdfField"] = function (api, id, text) {
		const field = find(api, id), doc = docOf(api), answer = asked(doc, field, text);
		if (!answer.refused && answer.value !== field.GetValue(true))
			Daftar["actInPdf"](api, function () {
				field.SetValue(answer.value);
				field.Commit();
				countAgain(doc, field);
			});
		return outcome(answer.refused);
	};

	/** What a button or a box does when it is touched. */
	function pressed(doc, field) {
		field.AddActionsToQueue(EVENTS.MouseUp);
		doc.CommitFields(); // a form that begins anew counts its sums, and leaves them there
	}

	/** Ticks a box, or takes the tick away. One of several that belong together stays when the form wants one. */
	Daftar["tickPdfField"] = function (api, id) {
		const field = find(api, id), doc = docOf(api);
		Daftar["toldByScripts"]();
		if (!field.IsChecked() || !field.IsNoToggleToOff())
			Daftar["actInPdf"](api, function () {
				field.SetChecked(!field.IsChecked());
				field.Commit();
				countAgain(doc, field);
				pressed(doc, field);
			});
		return outcome(null);
	};

	/** @param {number[]} chosen  places in its options */
	Daftar["choosePdfOptions"] = function (api, id, chosen) {
		const field = find(api, id), doc = docOf(api);
		if (isWritten(field)) {
			const option = field.GetOptions()[chosen[0]];
			return Daftar["fillPdfField"](api, id, undefined === option ? "" : Array.isArray(option) ? option[0] : option);
		}
		Daftar["toldByScripts"]();
		Daftar["actInPdf"](api, function () { // Commit() of the engine does not see that something is no longer chosen
			together(doc, field).forEach(function (one) {
				one.SetWasChanged(true);
				one.SetCurIdxs(chosen.slice());
				one.SetNeedRecalc(true);
			});
			field.SetParentValue(field.GetValue());
			field.SetParentCurIdxs(chosen.slice());
			countAgain(doc, field);
		});
		return outcome(null);
	};

	Daftar["pressPdfButton"] = function (api, id) {
		const field = find(api, id), doc = docOf(api);
		Daftar["toldByScripts"]();
		Daftar["actInPdf"](api, function () { pressed(doc, field); });
		return outcome(null);
	};

	// ---- is it in the file ----

	const inLines = (text) => String(text).replace(/\r\n?/g, "\n");

	/** What was written into fields since the file was opened, by their names. */
	Daftar["textsWritten"] = function (api) {
		const texts = {};
		docOf(api).widgets.forEach(function (field) {
			if (isWritten(field) && field.IsChanged() && 0 <= field.GetPage())
				texts[field.GetFullName()] = inLines(field.GetParentValue() || "");
		});
		return texts;
	};
	/** The texts of all fields that a file has, from what the engine reads of it. */
	Daftar["textsInPdf"] = function (info) {
		const groups = new Map((info["Parents"] || []).map(function (group) { return [group["i"], group]; })), texts = {};
		const above = (one) => (undefined === one["Parent"] || null === one["Parent"] ? undefined : groups.get(one["Parent"]));
		const inherited = (one, key) => { for (let now = one; now; now = above(now)) if (undefined !== now[key] && null !== now[key]) return now[key]; };
		const nameOf = (one) => { const names = []; for (let now = one; now; now = above(now)) if (now["name"]) names.unshift(now["name"]); return names.join("."); };
		(info["Fields"] || []).forEach(function (field) {
			const value = inherited(field, "value");
			if ("string" === typeof value)
				texts[nameOf(field)] = inLines(value);
		});
		return texts;
	};
})(window);
