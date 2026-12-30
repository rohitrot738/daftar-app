// How many sheets or slides have comments. The app asks when it saves: comments that a person has taken away are no loss.
// Compiled together with each editor.
(function () {
	const Daftar = window["Daftar"];

	Daftar["placesWithComments"] = function (api) {
		const file = api.WordControl && api.WordControl.m_oLogicDocument;
		if (!file)
			return [api.wbModel].concat(api.wbModel.aWorksheets).filter((place) => place.aComments.some(Boolean)).length;
		if (file.Slides)
			return [file.comments].concat(file.Slides.map((slide) => slide.slideComments)).filter((place) => place && place.comments.length).length;
		return Object.keys(file.Comments.GetAllComments()).length ? 1 : 0;
	};
})();
