// What is said to the slides: their notes. Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;

	/** The text of the notes of a slide, or null if it has no place for them. */
	function contentOf(slide) {
		const shape = slide.notes && slide.notes.getBodyShape();
		return shape && shape.getDocContent ? shape.getDocContent() : null;
	}

	/** What is written there for each slide. @returns {string[]} */
	Daftar["notes"] = (api) => presentationOf(api).Slides.map((slide) => Daftar["linesOf"](contentOf(slide)));

	Daftar["removeNotes"] = (api) => Daftar["inOneStep"](presentationOf(api), function () {
		for (const slide of presentationOf(api).Slides) {
			const content = contentOf(slide);
			if (Daftar["linesOf"](content))
				content.ClearContent(true);
		}
	});
})();
