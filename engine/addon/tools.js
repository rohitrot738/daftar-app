// What the menus need and the engine keeps to itself. Compiled together with documents and presentations.
(function () {
	const Daftar = window["Daftar"];

	/** Tells once more what is chosen and how it looks. After some changes the engine does not. */
	Daftar["refresh"] = function (api) {
		api.WordControl.m_oLogicDocument.Document_UpdateInterfaceState();
	};

	/** The names of all fonts that the file asks for. */
	Daftar["fontNames"] = function (api) {
		return Object.keys(api.WordControl.m_oLogicDocument.Document_Get_AllFontNames());
	};

	/**
	 * The styles for paragraphs that Office would show, in its order.
	 * @returns {{name: string, size: number, bold: boolean, italic: boolean, colour: string|null, own: boolean}[]}  own: made by a person
	 */
	Daftar["styles"] = function (api) {
		const styles = api.WordControl.m_oLogicDocument.GetStyles(), used = api.WordControl.m_oLogicDocument.Content.map((part) => part.IsParagraph() ? part.GetParagraphStyle() : null);
		const isShown = (style) => AscWord.styletype_Paragraph === style.Type && !style.hidden && (style.qFormat || style.Custom || used.includes(style.Id) || styles.Default.Paragraph === style.Id);
		const priority = (style) => styles.Default.Paragraph === style.Id ? -1 : style.uiPriority === null || style.uiPriority === undefined ? 99 : style.uiPriority;
		return Object.values(styles.Style).filter(isShown).sort((a, b) => priority(a) - priority(b) || a.Name.localeCompare(b.Name)).map(function (style) {
			const text = styles.Get_Pr(style.Id, AscWord.styletype_Paragraph).TextPr, colour = text.Unifill ? null : text.Color;
			return {
				"name": style.Name, "size": text.FontSize, "bold": Boolean(text.Bold), "italic": Boolean(text.Italic), "own": Boolean(style.Custom),
				"colour": colour && !colour.Auto ? "rgb(" + [colour.r, colour.g, colour.b].join() + ")" : null
			};
		});
	};

	/** Runs an action when the letters of these fonts are here. */
	Daftar["withFonts"] = function (api, names, action) {
		const rest = names.filter(Boolean), name = rest.shift();
		if (!name)
			return action();
		const next = () => Daftar["withFonts"](api, rest, action);
		const isFetched = !AscCommon.g_font_loader.LoadFont(AscFonts.g_fontApplication.GetFontInfo(name), function () {
			api.sync_EndAction(Asc.c_oAscAsyncActionType.Information, Asc.c_oAscAsyncAction.LoadFont);
			Promise.resolve().then(next); // the loader has not finished with this one before
		});
		if (isFetched)
			next();
	};

	// A font that is used for the first time has to be fetched before. The engine then writes the name of the font that
	// is shown instead into the file: Caladea, which no other computer has, and not Cambria.
	const putFont = Asc.asc_docs_api.prototype.put_TextPrFontName;
	Asc.asc_docs_api.prototype["put_TextPrFontName"] = Asc.asc_docs_api.prototype.put_TextPrFontName = function (name) {
		Daftar["withFonts"](this, [name], () => putFont.call(this, name));
	};

	// For text without a marker the engine tells of a black one. null: no marker, undefined: not all of the text has the same.
	if (window["AscCommonWord"].CDocument) {
		Asc.asc_docs_api.prototype.sync_TextHighLight = function (marker) {
			this.sendEvent("asc_onTextHighLight", marker && AscCommonWord.highlight_None !== marker ? new AscCommon.CColor(marker.r, marker.g, marker.b) : marker && null);
		};
	}

	/** Keeps the look of the chosen text, of the text at the caret, or of the chosen box with all of its text. */
	Daftar["copyLook"] = function (api) {
		const look = api.checkFormatPainterData(), box = look && look.Drawing, text = box && box.getDocContent && box.getDocContent();
		if (!text)
			return;
		// Of a box the engine kept only its colours and lines, and took the look of the text away from the other box.
		text.SetApplyToAll(true);
		look.TextPr = text.GetCalculatedTextPr();
		look.ParaPr = text.GetCalculatedParaPr();
		text.SetApplyToAll(false);
	};

	/** Gives the kept look to what is chosen now. */
	Daftar["pasteLook"] = function (api) {
		const document = api.WordControl.m_oLogicDocument;
		document.StartAction(AscDFH.historydescription_Document_FormatPasteHotKey);
		document.Document_Format_Paste();
		document.FinalizeAction();
	};
})();
