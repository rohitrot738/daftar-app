// Sections: slides that follow each other, with a name for all of them. The engine carries none from a file to a file, web/js/converter/keep.js
// does. Here they are among the settings of the show, so that a change of them is undone like any other. Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;

	/** Each knows its slides by their ids in the engine. */
	const all = (api) => { const {showPr: its, sectionsOfFile} = presentationOf(api); return its && its.sections || sectionsOfFile || []; };
	const read = (api, list) => list.map((one) => ({id: one["id"], name: one["name"], slides: one["slides"].map((place) => presentationOf(api).Slides[place]).filter(Boolean).map((slide) => slide.Id)}));

	/** slides: their places now. One that is new is in none, see sectionsNow() in keep.js. @returns {{id: string, name: string, slides: number[]}[]} */
	Daftar["sections"] = (api) => all(api).map(({id, name, slides}) => ({
		"id": id, "name": name, "slides": slides.map((own) => presentationOf(api).Slides.findIndex((slide) => own === slide.Id)).filter((place) => place >= 0)
	}));
	/** Those that a file had when it was opened. */
	Daftar["openSections"] = function (api, list) { presentationOf(api).sectionsOfFile = read(api, list); };
	const put = function (api, list) {
		const its = read(api, list);
		Daftar["putShow"](api, function (settings) { settings.sections = its; });
	};
	Daftar["setSections"] = (api, list) => Daftar["inOneStep"](presentationOf(api), () => put(api, list));
	Daftar["newSectionId"] = () => AscCommon.CreateGUID();

	/**
	 * Slides go to another place, where they follow each other.
	 * @param {number[]} places
	 * @param {number} before  the slide that they stand before then, or how many there are for the end
	 * @param {object[]} [sections]  set in the same step, with the places that the slides have before it
	 */
	Daftar["moveSlides"] = function (api, places, before, sections) {
		const presentation = presentationOf(api), moving = places.slice().sort((a, b) => a - b), to = before - moving.filter((place) => place < before).length;
		Daftar["inOneStep"](presentation, function () {
			if (sections)
				put(api, sections);
			if (moving.every((place, i) => place === to + i))
				return;
			presentation.StartAction(AscDFH.historydescription_Presentation_ShiftSlides);
			presentation.moveSlides(moving, to);
			presentation.DrawingDocument.UpdateThumbnailsAttack();
			presentation.FinalizeAction();
		});
		api.WordControl.GoToPage(to);
		Daftar["chooseSlides"](api, moving.map((_, i) => to + i));
	};
	/** Slides go, and the sections become these. */
	Daftar["removeSlides"] = function (api, places, sections) {
		const presentation = presentationOf(api), slides = places.map((place) => presentation.Slides[place]);
		Daftar["inOneStep"](presentation, function () {
			put(api, sections);
			presentation.deleteSlides(slides);
		});
	};
})();
