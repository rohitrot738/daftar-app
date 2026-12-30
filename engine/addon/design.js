// What the menu "design" of a document needs and the engine keeps to itself: the colours and fonts of its theme, the look
// of all its styles at once, watermarks and the border of a page. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const POINT = 25.4 / 72; // mm
	const ACCENTS = [0, 1, 2, 3, 4, 5]; // of a theme, by the engine's numbers
	const documentOf = (api) => api.WordControl.m_oLogicDocument;
	const inOneStep = (document, action) => Daftar["inOneStep"](document, action);

	const hex = (colour) => "#" + [colour.r, colour.g, colour.b].map((part) => part.toString(16).padStart(2, "0")).join("");

	// ---- the theme ----

	Daftar["themeColours"] = (api) => Daftar["coloursOf"](api, documentOf(api).theme);
	Daftar["themeFonts"] = (api) => Daftar["fontsOf"](documentOf(api).theme);

	/** @param {number|null} colours  their index  @param {object|null} fonts  like those of themeFonts() */
	Daftar["setTheme"] = function (api, colours, fonts) {
		const document = documentOf(api), {theme} = document;
		Daftar["withFonts"](api, fonts ? Object.values(fonts) : [], () => inOneStep(document, function () {
			if (null !== colours)
				api.asc_ChangeColorSchemeByIdx(colours);
			if (fonts) {
				Daftar["putFonts"](theme, fonts);
				document.Recalculate();
			}
			document.UpdateInterface();
		}));
	};

	/** All paragraphs forget how they looked. */
	function lookAnew() {
		AscCommon.History.Document.GetAllParagraphs({All: true}).forEach(function (paragraph) {
			paragraph.Recalc_CompiledPr();
			paragraph.Recalc_RunsCompiledPr();
		});
		AscCommon.History.RecalcData_Add({Type: AscDFH.historyitem_recalctype_FromStart});
	}

	// The engine does this only for other changes of a theme and of the styles. It comes here, too, when a change is undone.
	const Theme = AscFormat.CTheme.prototype, refreshTheme = Theme.Refresh_RecalcData;
	Theme.Refresh_RecalcData = function (change) {
		refreshTheme.apply(this, arguments);
		if (change && AscDFH.historyitem_ThemeSetFontScheme === change.Type)
			lookAnew();
	};
	const Styles = CStyles.prototype, refreshStyles = Styles.Refresh_RecalcData;
	Styles.Refresh_RecalcData = function (change) {
		refreshStyles.apply(this, arguments);
		if (AscDFH.historyitem_Styles_ChangeDefaultParaPr === change.Type)
			lookAnew();
	};

	// ---- the look of the styles ----

	/** The room around the paragraphs of the file that have none of their own: {before, after} in points, and line: how many heights of a line. */
	Daftar["usualSpacing"] = function (api) {
		const {Before, After, Line, LineRule} = documentOf(api).GetStyles().Get_DefaultParaPr().Spacing;
		return {"before": Before / POINT, "after": After / POINT, "line": Asc.linerule_Auto === LineRule ? Line : null};
	};
	function setUsualSpacing(document, spacing) {
		const styles = document.GetStyles(), before = styles.Get_DefaultParaPr(), after = before.Copy();
		after.Spacing.Before = spacing["before"] * POINT;
		after.Spacing.After = spacing["after"] * POINT;
		after.Spacing.Line = spacing["line"];
		after.Spacing.LineRule = Asc.linerule_Auto;
		AscCommon.History.Add(new AscDFH.changesFactory[AscDFH.historyitem_Styles_ChangeDefaultParaPr](styles, before, after));
		styles.Default.ParaPr = after;
	}
	Daftar["setUsualSpacing"] = function (api, spacing) {
		const document = documentOf(api);
		inOneStep(document, function () {
			setUsualSpacing(document, spacing);
			document.Recalculate();
			document.UpdateInterface();
		});
	};

	/** A colour of the theme. shade: how much of it stays, tint: how much of it is left beside white. Both up to 255. */
	function fillOf(colour) {
		const {"accent": accent, "shade": shade, "tint": tint} = colour, mods = [];
		if (shade)
			mods.push({name: "wordShade", val: shade});
		if (tint)
			mods.push({name: "wordTint", val: tint});
		return AscFormat.CreateUniFillByUniColor(AscFormat.CreateSchemeUnicolorWithMods("text" === accent ? 15 : "paper" === accent ? 6 : ACCENTS[accent], mods));
	}
	const lineOf = (line) => CDocumentBorder.FromObject({
		Color: {r: 0, g: 0, b: 0}, Unifill: fillOf(line["colour"]), Size: line["size"] * POINT, Space: line["space"] * POINT, Value: AscWord.BorderType.single
	});

	/** How letters look with this. The rest stays, like their language. */
	function lettersWith(old, look) {
		const letters = old.Copy(), size = look["size"] || undefined;
		letters.RFonts = new CRFonts();
		if (look["heading"])
			letters.RFonts.Set_FromObject({AsciiTheme: "majorHAnsi", HAnsiTheme: "majorHAnsi", EastAsiaTheme: "majorEastAsia", CSTheme: "majorBidi"});
		letters.FontSize = letters.FontSizeCS = size;
		letters.Bold = letters.BoldCS = look["bold"] || undefined;
		letters.Italic = letters.ItalicCS = look["italic"] || undefined;
		letters.Caps = look["caps"] || undefined;
		letters.Spacing = look["spread"] ? look["spread"] * POINT : undefined;
		letters.Color = letters.TextFill = undefined;
		letters.Unifill = look["colour"] ? fillOf(look["colour"]) : undefined;
		return letters;
	}
	function paragraphWith(old, look) {
		const paragraph = old.Copy();
		paragraph.Spacing = new AscWord.ParaSpacing();
		if (undefined !== look["before"])
			paragraph.Spacing.Before = look["before"] * POINT;
		if (undefined !== look["after"])
			paragraph.Spacing.After = look["after"] * POINT;
		if (undefined !== look["line"]) {
			paragraph.Spacing.Line = look["line"];
			paragraph.Spacing.LineRule = Asc.linerule_Auto;
		}
		paragraph.Jc = look["middle"] ? AscCommon.align_Center : undefined;
		const none = undefined, around = look["around"] && lineOf(look["around"]);
		paragraph.Brd = {
			First: none, Last: none, Between: none, Left: around, Right: around,
			Top: look["above"] ? lineOf(look["above"]) : around, Bottom: look["below"] ? lineOf(look["below"]) : around
		};
		paragraph.Shd = undefined;
		if (look["fill"]) {
			const fill = fillOf(look["fill"]);
			paragraph.Shd = new CDocumentShd();
			paragraph.Shd.Set_FromObject({Value: Asc.c_oAscShd.Clear, Color: {r: 0, g: 0, b: 0, Auto: true}, Fill: {r: 255, g: 255, b: 255, Auto: true}, ThemeFill: fill});
		}
		return paragraph;
	}

	/**
	 * Gives styles another look.
	 * @param {Object<string, object>} looks  by the names of the styles, see web/js/editor/menus/style-sets.js. Styles that the file has not are left out
	 * @param {object} spacing  as for setUsualSpacing()
	 */
	Daftar["setLooks"] = function (api, looks, spacing) {
		const document = documentOf(api), styles = document.GetStyles(), {majorFont} = document.theme.themeElements.fontScheme;
		Daftar["withFonts"](api, [majorFont.latin, majorFont.cs], () => inOneStep(document, function () {
			setUsualSpacing(document, spacing);
			Object.values(styles.Style).forEach(function (style) {
				const look = looks[(style.Name || "").toLowerCase()];
				if (!look || AscWord.styletype_Paragraph !== style.Type)
					return;
				style.SetTextPr(lettersWith(style.TextPr, look));
				style.SetParaPr(paragraphWith(style.ParaPr, look));
				const letters = style.Link && styles.Get(style.Link); // the same look for a few words
				if (letters)
					letters.SetTextPr(lettersWith(letters.TextPr, look));
			});
			document.Recalculate();
			document.UpdateInterface();
		}));
	};

	// ---- watermarks ----

	const TEXT = 1, PICTURE = 2; // Asc.c_oAscWatermarkType
	const FAINT = 127; // of 255

	/** The watermark of the file: {text, font, size, colour, slanted, faint}, {picture: true, slanted, faint}, or null. */
	Daftar["watermark"] = function (api) {
		const mark = api.asc_GetWatermarkProps(), kind = mark.get_Type();
		if (TEXT !== kind && PICTURE !== kind)
			return null;
		const result = {"picture": PICTURE === kind, "slanted": mark.get_IsDiagonal(), "faint": mark.get_Opacity() < 255};
		if (TEXT === kind) {
			const letters = mark.get_TextPr(), colour = letters.get_Color();
			Object.assign(result, {
				"text": mark.get_Text(), "font": letters.get_FontFamily().get_Name(), "size": letters.get_FontSize() > 0 ? letters.get_FontSize() : 0,
				"colour": hex(colour)
			});
		}
		return result;
	};

	function newMark(api, kind, {"slanted": slanted, "faint": faint}) {
		const mark = new Asc.CAscWatermarkProperties();
		mark.put_Api(api);
		mark.put_Type(kind);
		mark.put_IsDiagonal(slanted);
		mark.put_Opacity(faint ? FAINT : 255);
		return mark;
	}
	/** @param {{text, font, size, colour, slanted, faint}} look  size: 0 for as large as the page allows. colour: [r, g, b] */
	Daftar["setWatermark"] = function (api, look) {
		const letters = new Asc.CTextProp(), mark = newMark(api, TEXT, look);
		letters.put_FontFamily(new AscCommon.asc_CTextFontFamily({Name: look["font"], Index: -1}));
		letters.put_FontSize(look["size"] || -1);
		letters.put_Color(AscCommon.CreateAscColorCustom(...look["colour"]));
		mark.put_Text(look["text"]);
		mark.put_TextPr(letters);
		Daftar["withFonts"](api, [look["font"]], () => AscFonts.FontPickerByCharacter.checkText(look["text"], api, () => documentOf(api).SetWatermarkProps(mark)));
	};
	/** @param {Blob} picture */
	Daftar["setPictureMark"] = function (api, picture, look) {
		AscCommon.UploadImageFiles([picture], "", "", "", "", "", "", function (error, [url]) {
			const name = AscCommon.g_oDocumentUrls.getImageLocal(url), mark = newMark(api, PICTURE, look);
			mark.put_ImageUrl2(name);
			mark.put_Scale(-1); // as large as the page allows
			api.ImageLoader.LoadImagesWithCallback([AscCommon.getFullImageSrc2(name)], () => documentOf(api).SetWatermarkProps(mark));
		});
	};

	// ---- the border of a page ----

	const SIDES = ["top", "bottom", "left", "right"];
	const lineAt = (pages, side) => ({"top": pages.Borders.Top, "bottom": pages.Borders.Bottom, "left": pages.Borders.Left, "right": pages.Borders.Right})[side];

	/** The border of the pages at the caret: {sides, kind, size, space, colour, fromText, pages}. sides are none for no border; size and space in points. */
	Daftar["pageBorder"] = function (api) {
		const pages = documentOf(api).GetCurrentSectPr(), sides = SIDES.filter((side) => !lineAt(pages, side).IsNone());
		const line = sides.length ? lineAt(pages, sides[0]) : null;
		return {
			"sides": sides, "kind": line ? line.getValue() : null, "size": line ? line.Size / POINT : null, "space": line ? line.Space / POINT : null,
			"colour": line ? hex(line.Color) : null, "fromText": section_borders_OffsetFromText === pages.GetBordersOffsetFrom(), "pages": pages.Get_Borders_Display()
		};
	};

	/** @param {object} border  like that of pageBorder(), with colour as [r, g, b] */
	Daftar["setPageBorder"] = function (api, border) {
		const document = documentOf(api), pages = document.GetCurrentSectPr(), [r, g, b] = border["colour"];
		inOneStep(document, function () {
			const line = new CDocumentBorder();
			line.Color = new CDocumentColor(r, g, b);
			line.Size = border["size"] * POINT;
			line.Space = border["space"] * POINT;
			line.setValue(border["kind"]);
			const on = (side) => border["sides"].includes(side) ? line.Copy() : new CDocumentBorder();
			pages.Set_Borders_Top(on("top"));
			pages.Set_Borders_Bottom(on("bottom"));
			pages.Set_Borders_Left(on("left"));
			pages.Set_Borders_Right(on("right"));
			pages.SetBordersOffsetFrom(border["fromText"] ? section_borders_OffsetFromText : section_borders_OffsetFromPage);
			pages.Set_Borders_Display(border["pages"]);
			document.Recalculate();
			document.UpdateInterface();
		});
	};

	// The engine draws all kinds of lines around a page as a single one.
	const drawAround = CDocument.prototype.DrawPageBorders;
	CDocument.prototype.DrawPageBorders = function (graphics, pages, number) {
		const {Left, Right, Top, Bottom} = pages.Borders, width = pages.GetPageWidth(), height = pages.GetPageHeight();
		const pen = {
			p_color: (r, g, b, a) => graphics.p_color(r, g, b, a),
			drawVerLine: (align, x, y0, y1, size) => Daftar["drawLine"]((x < width / 2 ? Left : Right).getValue(), size, y0, y1,
				(shift, from, to) => graphics.drawVerLine(align, x + shift, from, to, size)),
			drawHorLineExt: (align, y, x0, x1, size, left, right) => Daftar["drawLine"]((y < height / 2 ? Top : Bottom).getValue(), size, x0, x1,
				(shift, from, to, isPiece) => isPiece ? graphics.drawHorLine(align, y + shift, from, to, size) :
					graphics.drawHorLineExt(align, y + shift, from, to, size, left, right))
		};
		return drawAround.call(this, pen, pages, number);
	};
})();
