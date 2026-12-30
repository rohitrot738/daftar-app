// The slides of a presentation in their order, which of them are chosen, and the layouts they can have. Compiled
// together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;
	const chosenIn = (api) => api.WordControl.Thumbnails.GetSelectedArray();

	/** All of them. @returns {{title: string, isChosen: boolean, isHidden: boolean}[]} */
	Daftar["slides"] = function (api) {
		const chosen = chosenIn(api);
		return presentationOf(api).Slides.map((slide, i) => ({"title": Daftar["slideTitle"](slide), "isChosen": chosen.includes(i), "isHidden": !slide.isVisible()}));
	};

	/**
	 * What the chosen ones have in common. layout: its place in layouts(), or -1 when they have several.
	 * @returns {{places: number[], areFirst: boolean, areLast: boolean, areHidden: boolean, layout: number}}
	 */
	Daftar["chosenSlides"] = function (api) {
		const presentation = presentationOf(api), all = presentation.Slides, chosen = chosenIn(api).filter((i) => all[i]), layouts = new Set(chosen.map((i) => all[i].Layout));
		return {
			"places": chosen, "areFirst": chosen.every((place, i) => place === i), "areLast": chosen.every((place, i) => place === all.length - chosen.length + i),
			"areHidden": chosen.length > 0 && chosen.every((i) => !all[i].isVisible()), "layout": 1 === layouts.size ? presentation.GetAllLayouts().indexOf([...layouts][0]) : -1
		};
	};

	/** Chooses these and no others. One of them is the open one then. @param {number[]} places */
	Daftar["chooseSlides"] = function (api, places) {
		const presentation = presentationOf(api), strip = api.WordControl.Thumbnails;
		if (!places.includes(presentation.CurPage))
			api.WordControl.GoToPage(places[0]);
		strip.SelectSlides(places);
		presentation.Document_UpdateInterfaceState();
	};

	/** The layouts of all masters. design: the name of the theme that its master has. @returns {{name: string, design: string, master: number}[]} */
	Daftar["layouts"] = function (api) {
		const presentation = presentationOf(api), masters = presentation.GetAllMasters();
		return presentation.GetAllLayouts().map((layout) => ({"name": layout.getName(), "design": layout.Master.Theme && layout.Master.Theme.name || "", "master": masters.indexOf(layout.Master)}));
	};

	const drawn = new WeakMap(); // layout → {point, picture}, for as long as nothing changes

	/** A small picture of a layout, as an address. */
	Daftar["layoutPicture"] = function (api, place) {
		const {History} = AscCommon, point = History.Points[History.Index], presentation = presentationOf(api), layout = presentation.GetAllLayouts()[place], known = drawn.get(layout);
		if (known && known.point === point)
			return known.picture;
		const drawer = api.WordControl.m_oLayoutDrawer;
		drawer.WidthMM = presentation.GetWidthMM();
		drawer.HeightMM = presentation.GetHeightMM();
		layout.recalculate();
		const picture = drawer.GetThumbnail(layout);
		drawn.set(layout, {point, picture});
		return picture;
	};
})();
