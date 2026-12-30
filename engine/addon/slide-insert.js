// What the menu "insert" of a presentation needs and the engine keeps to itself, or does another way. Compiled together
// with presentations.
(function () {
	const Daftar = window["Daftar"];
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;

	// ---- shapes and equations ----

	const SHAPE = 1 / 3, TEXT = 1 / 2; // of the shorter side of the slide, and of its width

	/** Adds a shape in the middle of the open slide, and chooses it. In a box for text the caret stands then. */
	Daftar["addShape"] = function (api, preset) {
		const presentation = presentationOf(api), its = presentation.GetCurrentSlideController();
		if (!its)
			return;
		const across = presentation.GetWidthMM(), down = presentation.GetHeightMM(), extents = AscFormat.fGetDefaultShapeExtents(preset);
		const isText = "textRect" === preset, scale = Math.min(across, down) * SHAPE / Math.max(extents.x, extents.y);
		const width = isText ? across * TEXT : extents.x * scale, height = isText ? extents.y : extents.y * scale;
		const X = (across - width) / 2, Y = (down - height) / 2;
		its.changeCurrentState(new AscFormat.StartAddNewShape(its, preset));
		presentation.OnMouseDown({}, X, Y, presentation.CurPage);
		presentation.OnMouseMove({IsLocked: true}, X + width, Y + height, presentation.CurPage);
		presentation.OnMouseUp({}, X, Y, presentation.CurPage);
		presentation.Document_UpdateInterfaceState();
		presentation.Document_UpdateSelectionState();
	};

	/** Adds a written equation, like a^2+b^2=c^2 or \frac{a}{b}, in the form that it has in books: at the caret, or in a box of its own. */
	Daftar["addEquation"] = (api, text) => Daftar["withMathFont"](api, function () {
		const presentation = presentationOf(api), its = presentation.GetCurrentSlideController(), before = api.getMathInputType();
		const isInText = Boolean(AscFormat.getTargetTextObject(its));
		Daftar["inOneStep"](presentation, function () {
			api.asc_SetMathInputType(text.includes("\\") ? Asc.c_oAscMathInputType.LaTeX : Asc.c_oAscMathInputType.Unicode);
			presentation.StartAction(AscDFH.historydescription_Document_AddMath);
			presentation.AddToParagraph(new AscCommonWord.MathMenu(c_oAscMathType.Default_Text, presentation.GetDirectTextPr()), false);
			presentation.FinalizeAction();
			presentation.AddTextWithPr(text);
			presentation.ConvertMathView(false);
			api.asc_SetMathInputType(before);
			const box = AscFormat.getTargetTextObject(its);
			if (isInText || !box)
				return;
			box.checkExtentsByDocContent();
			const {xfrm} = box.spPr;
			xfrm.setOffX((presentation.GetWidthMM() - xfrm.extX) / 2);
			xfrm.setOffY((presentation.GetHeightMM() - xfrm.extY) / 2);
		});
	});

	// ---- pictures as slides ----

	const FOOT = [AscFormat.phType_dt, AscFormat.phType_ftr, AscFormat.phType_sldNum];
	/** The layout with the fewest boxes among those that belong to the open slide's design. It is the empty one, if there is one. */
	function emptiestLayout(presentation) {
		const slide = presentation.GetCurrentSlide(), all = presentation.GetAllLayouts(), its = all.filter((layout) => !slide || layout.Master === slide.Layout.Master);
		const boxesIn = (layout) => layout.cSld.spTree.filter((shape) => shape.isPlaceholder() && !FOOT.includes(shape.getPlaceholderType())).length;
		return all.indexOf(its.reduce((best, layout) => (boxesIn(layout) < boxesIn(best) ? layout : best), its[0]));
	}

	/**
	 * Makes a slide of each picture behind the open one, with the picture as large as it can be. The first of them is open then.
	 * @param {string[]} addresses  as pictureAddress() gives them
	 */
	Daftar["addPictureSlides"] = function (api, addresses) {
		const presentation = presentationOf(api), names = addresses.map((address) => AscCommon.g_oDocumentUrls.getImageLocal(address));
		Daftar["withPictures"](api, [], function () {
			const first = presentation.Slides.length ? presentation.CurPage + 1 : 0, across = presentation.GetWidthMM(), down = presentation.GetHeightMM();
			Daftar["inOneStep"](presentation, function () {
				const layout = emptiestLayout(presentation);
				names.forEach(function (name) {
					presentation.addNextSlide(layout);
					const slide = presentation.GetCurrentSlide(), its = slide.graphicObjects, {Image: image} = api.ImageLoader.map_image_index[AscCommon.getFullImageSrc2(name)];
					const scale = Math.min(across / image.width, down / image.height), width = image.width * scale, height = image.height * scale;
					presentation.StartAction(AscDFH.historydescription_Presentation_AddFlowImage);
					const picture = its.createImage(name, (across - width) / 2, (down - height) / 2, width, height);
					picture.setParent(slide);
					picture.addToDrawingObjects();
					presentation.FinalizeAction();
				});
			});
			api.WordControl.GoToPage(first);
		}, names);
	};

	// ---- number, date and footer ----

	// The engine has the dates of India the way they are written in America.
	const INDIAN = [1081, 16393]; // Hindi, and English as in India
	const WAYS = {0: "dd-MM-yyyy", 1: "dddd, d MMMM yyyy", 2: "d MMMM, yyyy", 11: "dd-MM-yyyy h:mm AM/PM", 12: "dd-MM-yyyy h:mm:ss AM/PM"}; // the engine's places for them
	const dates = Asc.c_oAscDateTimeFormat;
	INDIAN.forEach((language) => { dates[language] = dates[1033].map((way, i) => WAYS[i] || way); });

	/** What the ways to write today's date come to, by the names that they have in the file. @returns {Object<string, string>} */
	Daftar["dateExamples"] = function (language) {
		const date = new AscCommonSlide.CAscDateTime();
		date.put_Lang(language);
		return date.get_DateTimeExamples();
	};
	/** @param {string} kind  '' for `fixed`, a text that stays as it is */
	function dateOf(kind, language, fixed) {
		const date = new AscCommonSlide.CAscDateTime();
		date.put_Lang(language);
		date.put_DateTime(kind);
		date.put_CustomDateTime(kind ? null : fixed);
		return date;
	}
	/** Writes the date of today at the caret. isFixed: tomorrow it is still the same */
	Daftar["addDate"] = (api, kind, language, isFixed) => api.asc_addDateTime(isFixed ? dateOf("", language, Daftar["dateExamples"](language)[kind]) : dateOf(kind, language));

	/**
	 * What stands at the foot of the open slide. What is not there now has the words of its layout. kind: how today's date is written,
	 * '' for one that stays as it is, which is `fixed` then.
	 * @returns {{hasNumber: boolean, hasFooter: boolean, footer: string, hasDate: boolean, kind: string, language: number, fixed: string, isOnTitle: boolean}}
	 */
	Daftar["slideWords"] = function (api) {
		const its = presentationOf(api).getHFProperties().get_Slide(), date = its.get_DateTime(), kind = date.get_DateTime() || "";
		return {
			"hasNumber": its.get_ShowSlideNum(), "hasFooter": its.get_ShowFooter(), "footer": (its.get_Footer() || "").trim(), "hasDate": its.get_ShowDateTime(),
			"kind": "datetime" === kind ? "" : kind, "language": date.get_Lang(), "fixed": kind ? "" : (date.get_CustomDateTime() || "").trim(), "isOnTitle": its.get_ShowOnTitleSlide()
		};
	};

	/**
	 * Puts that at the foot of the chosen slides, or of all and of the new ones to come.
	 * @returns {Promise<number>} how many slides have no place for some of it in their layouts
	 */
	Daftar["setSlideWords"] = function (api, words, isAll) {
		const presentation = presentationOf(api), all = new AscCommonSlide.CAscHF(), its = new AscCommonSlide.CAscHFProps();
		const date = dateOf(words["kind"], words["language"], words["fixed"]), wanted = [];
		its.put_ShowSlideNum(words["hasNumber"]);
		its.put_ShowFooter(words["hasFooter"]);
		its.put_Footer(words["footer"]);
		its.put_ShowDateTime(words["hasDate"]);
		its.put_DateTime(date);
		its.put_ShowHeader(false); // slides have none
		its.put_ShowOnTitleSlide(words["isOnTitle"]);
		all.put_Slide(its);
		if (words["hasNumber"]) wanted.push(AscFormat.phType_sldNum);
		if (words["hasFooter"]) wanted.push(AscFormat.phType_ftr);
		if (words["hasDate"]) wanted.push(AscFormat.phType_dt);
		return new Promise(function (resolve) {
			AscFonts.FontPickerByCharacter.checkText(words["footer"] + words["fixed"] + Object.values(Daftar["dateExamples"](words["language"])).join(""), api, function () {
				presentation.setHFProperties(all, isAll);
				const slides = isAll ? presentation.Slides : presentation.GetSelectedSlideObjects();
				resolve(slides.filter((slide) => (words["isOnTitle"] || AscFormat.nSldLtTTitle !== slide.Layout.type) && !wanted.every((type) => slide.getMatchingShape(type, null, false, {}))).length);
			});
		});
	};
})();
