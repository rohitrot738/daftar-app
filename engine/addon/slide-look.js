// What the menu "design" of a presentation needs and the engine keeps to itself: the theme of the app or of another
// presentation, its colours and fonts, slides of another size on which nothing gets out of shape, and what is behind them.
// Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"], {History} = AscCommon;
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;
	const inOneStep = (presentation, act) => Daftar["inOneStep"](presentation, act);
	const isOneToOne = (factor) => Math.abs(factor - 1) < 0.001;

	// ---- a theme from outside ----

	/**
	 * The first master of a file, with its theme and its layouts. The engine can read only themes of its own server, by their
	 * number. So this one looks like number 1, and its pictures get the names that they have here.
	 * @param {Record<string, string>} names  of its pictures → here
	 */
	function readMaster(api, bin, names) {
		const loader = new AscCommon.BinaryPPTYLoader(), themes = api.ThemeLoader, its = AscCommonSlide.CPresentation.prototype;
		const file = {
			setSldSz: function (size) { this.sldSz = size; }, GetWidthEMU: its.GetWidthEMU, GetHeightEMU: its.GetHeightEMU, GetWidthMM: its.GetWidthMM, GetHeightMM: its.GetHeightMM,
			slideMasters: [], DrawingDocument: api.WordControl.m_oDrawingDocument, CommentAuthors: {}
		};
		const Picture = AscFormat.CBlipFill.prototype, setName = Picture.setRasterImageId;
		Picture.setRasterImageId = function (name) {
			setName.call(this, name && names[name.split("/").pop()] || name);
		};
		loader.Api = api;
		loader.IsThemeLoader = true;
		themes.CurrentLoadThemeIndex = 0;
		History.MinorChanges = true;
		try {
			loader.Load(bin, file);
		} finally {
			History.MinorChanges = false;
			themes.CurrentLoadThemeIndex = -1;
			themes.themes_info_editor[0] = null;
			Picture.setRasterImageId = setName;
		}
		return file.slideMasters[0];
	}

	/**
	 * Gives slides the theme of another file.
	 * @param {Uint8Array} bin  in the engine's format
	 * @param {Record<string, Blob>} pictures
	 * @param {boolean} isAll  not only the chosen slides
	 * @returns {Promise<void>}
	 */
	Daftar["setDesign"] = function (api, bin, pictures, isAll) {
		const presentation = presentationOf(api), names = {}, fonts = {};
		const addresses = Object.keys(pictures).map(function (name) {
			const address = Daftar["pictureAddress"](pictures[name]);
			names[name] = AscCommon.g_oDocumentUrls.getImageLocal(address);
			return address;
		});
		AscFormat.ExecuteNoHistory(() => readMaster(api, bin, names), null, []).getAllFonts(fonts); // it is read again below, so that all of it can be undone
		return new Promise(function (resolve) {
			const put = () => Daftar["withFonts"](api, Object.keys(fonts).filter((name) => !name.startsWith("+")), function () {
				inOneStep(presentation, function () {
					History.Create_NewPoint(AscDFH.historydescription_Presentation_ChangeTheme);
					presentation.changeTheme({Master: readMaster(api, bin, names)}, isAll ? presentation.Slides.map((slide, i) => i) : api.WordControl.Thumbnails.GetSelectedArray());
				});
				resolve();
			});
			if (addresses.length)
				api.ImageLoader.LoadImagesWithCallback(addresses, put);
			else
				put();
		});
	};

	/** The theme of the open slide, or of the first master when there is none. */
	function themeOf(presentation) {
		const slide = presentation.GetCurrentSlide(); // or a master, or a layout, when these are open
		return (!slide ? presentation.slideMasters[0] : slide.isMaster() ? slide : slide.isLayout() ? slide.Master : slide.Layout.Master).Theme;
	}

	Daftar["designName"] = (api) => themeOf(presentationOf(api)).name || "";
	Daftar["themeColours"] = (api) => Daftar["coloursOf"](api, themeOf(presentationOf(api)));
	Daftar["themeFonts"] = (api) => Daftar["fontsOf"](themeOf(presentationOf(api)));

	/** All slides, layouts and masters show anew what their theme and their styles say. */
	function lookAnew(presentation) {
		presentation.slideMasters.forEach(function (master) {
			master.checkSlideTheme();
			master.sldLayoutLst.forEach((layout) => layout.checkSlideTheme());
		});
		presentation.Slides.forEach((slide) => slide.checkSlideTheme());
	}

	/** For all slides. @param {number|null} colours  their index  @param {object|null} fonts  like those of themeFonts() */
	Daftar["setTheme"] = function (api, colours, fonts) {
		const presentation = presentationOf(api);
		Daftar["withFonts"](api, fonts ? Object.values(fonts) : [], () => inOneStep(presentation, function () {
			if (null !== colours)
				api.asc_ChangeColorSchemeByIdx(colours);
			if (fonts) {
				History.Create_NewPoint(AscDFH.historydescription_Presentation_ChangeTheme);
				new Set(presentation.slideMasters.map((master) => master.Theme)).forEach((theme) => Daftar["putFonts"](theme, fonts));
				lookAnew(presentation);
			}
		}));
	};

	// ---- the size of the slides ----

	const readable = (size) => Math.max(1, Math.round(size * 10) / 10); // points

	/** Another size for letters that say themselves how large they are. isAll: for the others, too */
	function resizeLetters(text, factor, isAll) {
		text.GetAllParagraphs({All: true}).forEach(function (paragraph) {
			paragraph.CheckRunContent(function (run) {
				const size = run.Pr.FontSize || isAll && run.Get_CompiledPr(false).FontSize;
				if (size)
					run.SetFontSize(readable(size * factor));
			});
			const size = paragraph.TextPr.Value.FontSize;
			if (size)
				paragraph.TextPr.Set_FontSize(readable(size * factor));
		});
	}

	function resizeStyle(style, factor) {
		const copy = style.createDuplicate();
		copy.levels.forEach(function (level) {
			const look = level && level.DefaultRunPr;
			if (look && look.FontSize)
				look.FontSize = look.FontSizeCS = readable(look.FontSize * factor);
		});
		return copy;
	}

	/** The letters in a box of a slide, a layout or a master, and in all boxes of a group. */
	function resizeText(shape, factor) {
		if (shape.isGroup && shape.isGroup() && !(shape.isSmartArtObject && shape.isSmartArtObject())) // the engine fits the letters of SmartArt itself
			shape.spTree.forEach((inner) => resizeText(inner, factor));
		const body = shape.txBody;
		if (!body || !body.content)
			return;
		if (body.lstStyle)
			body.setLstStyle(resizeStyle(body.lstStyle, factor));
		resizeLetters(body.content, factor, !shape.isPlaceholder());
	}

	function resizeTable(table, factor) {
		table.SetTableGrid(table.TableGridCalc.map((width) => width * factor));
		table.Content.forEach(function (row) {
			const height = row.GetHeight();
			row.SetHeight(height.Value * factor, height.HRule);
			row.Content.forEach(function (cell) {
				const width = cell.GetW();
				if (width && width.IsMM())
					cell.SetW(new CTableMeasurement(tblwidth_Mm, width.W * factor));
			});
		});
		resizeLetters(table, factor, true);
	}

	Daftar["slideSize"] = function (api) {
		const presentation = presentationOf(api);
		return {"width": presentation.GetWidthEMU(), "height": presentation.GetHeightEMU()};
	};

	/**
	 * Slides of another size. The engine stretches all that lies on them. That is right for the boxes of a layout and for
	 * what is behind them. Pictures, tables and all others keep their shape here: they get as much smaller or larger as the
	 * slide, stay together, and are in the middle.
	 * @param {number} width  @param {number} height  like in a file: 36000 are a millimetre
	 * @param {number} type  one of c_oAscSlideSZType
	 * @param {boolean} isWhole  all of the old slide must have room on the new one. Else it may stand out on two sides
	 */
	Daftar["setSlideSize"] = function (api, width, height, type, isWhole) {
		const presentation = presentationOf(api), across = width / presentation.GetWidthEMU(), down = height / presentation.GetHeightEMU();
		if (isOneToOne(across) && isOneToOne(down))
			return;
		const factor = isWhole ? Math.min(across, down) : Math.max(across, down);
		const left = presentation.GetWidthMM() * (across - factor) / 2, top = presentation.GetHeightMM() * (down - factor) / 2;
		inOneStep(presentation, function () {
			api.changeSlideSize(width, height, type);
			presentation.Slides.forEach((slide) => slide.cSld.spTree.forEach(function (shape) {
				const place = shape.spPr && shape.spPr.xfrm, isBox = shape.isPlaceholder() && AscDFH.historyitem_type_Shape === shape.getObjectType();
				if (place && place.isNotNull() && !isBox) {
					shape.changeSize(factor / across, factor / down);
					place.setOffX(place.offX + left);
					place.setOffY(place.offY + top);
				}
				if (isOneToOne(factor))
					return;
				if (shape.isTable && shape.isTable())
					resizeTable(shape.graphicObject, factor);
				else
					resizeText(shape, factor);
			}));
			if (isOneToOne(factor))
				return;
			presentation.slideMasters.forEach(function (master) {
				if (master.txStyles) {
					const styles = master.txStyles.createDuplicate();
					styles.titleStyle = styles.titleStyle && resizeStyle(styles.titleStyle, factor);
					styles.bodyStyle = styles.bodyStyle && resizeStyle(styles.bodyStyle, factor);
					master.setTxStyles(styles);
				}
				[master, ...master.sldLayoutLst].forEach((page) => page.cSld.spTree.forEach((shape) => resizeText(shape, factor)));
			});
			lookAnew(presentation);
		});
	};

	// After "undo" the styles have their old letters, and the slides have to ask them again.
	const Presentation = AscCommonSlide.CPresentation.prototype, refresh = Presentation.Refresh_RecalcData2;
	Presentation.Refresh_RecalcData2 = function (change) {
		refresh.apply(this, arguments);
		if (change && AscDFH.historyitem_Presentation_SlideSize === change.Type)
			lookAnew(this);
	};

	// ---- what is behind the slides ----

	/**
	 * Of the open slide.
	 * @returns {{fill: object|null, isOwn: boolean, hasShapes: boolean}}  fill: as the engine tells pages. isOwn: it is not that of the layout. hasShapes: those of the layout are to be seen
	 */
	Daftar["background"] = function (api) {
		const slide = presentationOf(api).GetCurrentSlide();
		return {"fill": slide.backgroundFill ? AscFormat.CreateAscFill(slide.backgroundFill) : null, "isOwn": Boolean(slide.cSld.Bg), "hasShapes": false !== slide.showMasterSp};
	};
})();
