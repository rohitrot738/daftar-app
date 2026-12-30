// The show. The engine can only go through all slides in their order. Here also through some of them, in an own order: those from
// one number to another, or an own show, for which the engine has no place at all. What was drawn while showing becomes part
// of the slides, and the times that a rehearsal took too. Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const presentationOf = (api) => api.WordControl.m_oLogicDocument, managerOf = (api) => api.WordControl.DemonstrationManager;
	const TREMBLE = 10; // px that a finger may move and still only tap

	// ---- what the file says about the show ----

	const settingsOf = (api) => presentationOf(api).showPr;

	// The own shows go with these settings, so that a change of them is undone like any other.
	const {Copy: copy} = CShowPr.prototype;
	CShowPr.prototype.Copy = function () {
		const its = copy.apply(this, arguments);
		its.ownShows = this.ownShows;
		its.sections = this.sections; // see slide-sections.js
		return its;
	};
	const put = Daftar["putShow"] = function (api, act) {
		const presentation = presentationOf(api), settings = presentation.showPr ? presentation.showPr.Copy() : new CShowPr();
		presentation.StartAction(AscDFH.historydescription_Presentation_ApplyTransition);
		act(settings);
		presentation.setShowPr(settings);
		presentation.FinalizeAction();
	};
	const change = (api, act) => Daftar["inOneStep"](presentationOf(api), () => put(api, act));

	/** @returns {{kind: string, repeats: boolean, scope: string, first: number, last: number, own: number|null, hasEffects: boolean, hasTimes: boolean}} */
	const settings = Daftar["showSettings"] = function (api) {
		const now = settingsOf(api) || {}, which = now.show && !now.show.showAll ? now.show : {}, count = presentationOf(api).Slides.length;
		const isOwn = "number" === typeof which.custShow && shows(api).some(({id}) => id === which.custShow);
		return {
			"kind": now.kiosk ? "kiosk" : now.browse ? "browse" : "present", "repeats": true === now.loop || Boolean(now.kiosk),
			"scope": which.range ? "range" : isOwn ? "own" : "all", "own": isOwn ? which.custShow : null,
			"first": which.range ? Math.min(which.range.start, count) : 1, "last": which.range ? Math.min(which.range.end, count) : count,
			"hasEffects": false !== now.showAnimation, "hasTimes": false !== now.useTimings
		};
	};
	const PUT = {
		"kind": function (its, kind) {
			its.kiosk = "kiosk" === kind ? {restart: null} : undefined;
			its.browse = "browse" === kind ? true : undefined;
			its.present = "present" === kind;
		},
		"repeats": (its, is) => { its.loop = is; },
		"all": (its) => { its.show = {showAll: true, range: null, custShow: null}; },
		// Not false: the engine would write "all slides" beside them, and a file may have only one of the three.
		"range": (its, [first, last]) => { its.show = {showAll: null, range: {start: Math.min(first, last), end: Math.max(first, last)}, custShow: null}; },
		"own": (its, id) => { its.show = {showAll: null, range: null, custShow: id}; },
		"hasEffects": (its, is) => { its.showAnimation = is; },
		"hasTimes": (its, is) => { its.useTimings = is; }
	};
	/** @param {string} what  "kind", "repeats", "hasEffects", "hasTimes", or which slides: "all", "range" [first, last] from 1 on, "own" its id */
	Daftar["setShow"] = (api, what, value) => change(api, (its) => PUT[what](its, value));

	// ---- own shows ----

	/** Each knows its slides by their ids in the engine, and forgets those that are gone. @returns {{id: number, name: string, slides: string[]}[]} */
	const shows = (api) => settingsOf(api) && settingsOf(api).ownShows || presentationOf(api).ownShows || [];
	const placesOf = (api, show) => show.slides.map((id) => presentationOf(api).Slides.findIndex((slide) => id === slide.Id)).filter((place) => place >= 0);
	const idsOf = (api, places) => places.map((place) => presentationOf(api).Slides[place]).filter(Boolean).map((slide) => slide.Id);

	/** @returns {{id: number, name: string, slides: number[]}[]} slides: their places now, in the order of the show */
	Daftar["ownShows"] = (api) => shows(api).map((show) => ({"id": show.id, "name": show.name, "slides": placesOf(api, show)}));
	const read = (api, all) => all.map((show) => ({id: show["id"], name: show["name"], slides: idsOf(api, show["slides"])}));
	/** Those that a file had when it was opened. */
	Daftar["openOwnShows"] = function (api, all) { presentationOf(api).ownShows = read(api, all); };
	Daftar["setOwnShows"] = (api, all) => change(api, function (its) {
		its.ownShows = read(api, all);
		if (its.show && "number" === typeof its.show.custShow && !its.ownShows.some(({id}) => id === its.show.custShow))
			its.show = undefined;
	});

	// ---- the way through the slides ----

	let route = null; // {places: number[], at: number, back: {route, place}|null}. null: all slides that are not hidden. back: a link has begun it
	let isPlain = false; // without the effects of the slides
	let latest = -1; // the slide before
	let isTap = false, isFinger = false;

	/** Where the show is on the way, or -1 on a slide that is not part of it: a link has led there. */
	function here(manager) {
		const {places, at} = route, now = manager.SlideNum;
		if (places[at] === now)
			return at;
		if (now >= manager.GetSlidesCount())
			return places.length;
		if (at >= places.length && places[0] === now) // once more
			return route.at = 0;
		let best = -1;
		places.forEach(function (place, i) {
			if (place === now && (best < 0 || Math.abs(i - at) < Math.abs(best - at)))
				best = i;
		});
		if (best >= 0)
			route.at = best;
		return best;
	}
	function goTo(manager, at) {
		const place = route.places[at];
		route.at = at;
		if (place !== manager.SlideNum)
			return manager.GoToSlide(place);
		manager.StopAllAnimations(); // the same slide twice
		manager.StartSlide(true, false);
	}

	const taught = new WeakSet();
	function teach(api) {
		const manager = managerOf(api);
		if (taught.has(manager))
			return manager;
		taught.add(manager);
		const {
			GoToNextVisibleSlide: goNext, GetPrevVisibleSlide: before, GetNextVisibleSlide: after, GetFirstVisibleSlide: first, GetLastVisibleSlide: last, IsVisibleSlide: isVisible,
			PrevSlide: back, isLoop: isLoop, OnNextSlide: next, onMouseUp: up, End: end
		} = manager;
		manager.GoToNextVisibleSlide = function () {
			if (!route)
				return goNext.apply(this, arguments);
			const at = here(manager), count = manager.GetSlidesCount();
			if (at >= route.places.length) {
				manager.SlideNum = count + 1; // the engine ends the show then
				return;
			}
			route.at = (at < 0 ? route.at : at) + 1;
			if (route.at < route.places.length)
				manager.SlideNum = route.places[route.at];
			else if (route.back) {
				const {place} = route.back;
				route = route.back.route;
				manager.SlideNum = place;
			} else
				manager.SlideNum = count;
		};
		manager.PrevSlide = function () {
			if (!route || !manager.Mode)
				return back.apply(this, arguments);
			const at = here(manager);
			if (at < 0)
				goTo(manager, route.at);
			else if (at > 0 || manager.isLoop())
				goTo(manager, (at || route.places.length) - 1);
		};
		manager.GetPrevVisibleSlide = function (isNoUseLoop) {
			if (!route)
				return before.apply(this, arguments);
			const {places} = route, at = here(manager);
			return at > 0 ? places[at - 1] : at < 0 ? places[Math.min(route.at, places.length - 1)] : true === isNoUseLoop || !manager.isLoop() ? -1 : places[places.length - 1];
		};
		manager.GetNextVisibleSlide = function () {
			if (!route)
				return after.apply(this, arguments);
			const {places} = route, at = here(manager) + 1;
			return at < places.length ? places[at] : manager.isLoop() ? places[0] : manager.GetSlidesCount();
		};
		manager.GetFirstVisibleSlide = function () { return route ? route.places[0] : first.apply(this, arguments); };
		manager.GetLastVisibleSlide = function () { return route ? route.places[route.places.length - 1] : last.apply(this, arguments); };
		manager.IsVisibleSlide = function (place) { return route && route.places.includes(place) || isVisible.apply(this, arguments); };
		manager.isLoop = function () { return isLoop.apply(this, arguments) || settings(api)["repeats"]; };

		// A slide may say that no finger turns it, only its time. The effects on it still wait for the finger.
		manager.onMouseUp = function (e) {
			isFinger = true;
			isTap = Math.abs(e.pageX - manager.startPageX) <= TREMBLE && Math.abs(e.pageY - manager.startPageY) <= TREMBLE;
			try {
				return up.apply(this, arguments);
			} finally {
				isFinger = isTap = false;
			}
		};
		manager.OnNextSlide = function () {
			const slide = manager.GetCurrentSlide();
			const waits = slide && (isFinger && "kiosk" === settings(api)["kind"] || isTap && !slide.transition.SlideAdvanceOnMouseClick && slide.isAdvanceAfterTransition());
			if (!waits)
				return next.apply(this, arguments);
			manager.OnNextSlideAnimPlayer();
		};
		manager.End = function () {
			end.apply(this, arguments);
			if (manager.Mode)
				return;
			route = null;
			latest = -1;
			if (isPlain) {
				isPlain = false;
				refresh(api);
			}
		};
		return manager;
	}

	const Player = AscFormat.CAnimationPlayer.prototype, {updateTimingList: list} = Player;
	Player.updateTimingList = function () {
		list.apply(this, arguments);
		if (isPlain)
			this.timings.length = 0;
	};
	function refresh(api) {
		for (const {animationPlayer} of presentationOf(api).Slides)
			animationPlayer && animationPlayer.updateTimingList();
	}

	/** The places of the slides of an own show or of those that the file wants to be shown. null: all that are not hidden */
	function wayOf(api, own) {
		const {"scope": scope, "own": chosen, "first": first, "last": last} = settings(api), id = null === own ? chosen : own, {Slides} = presentationOf(api);
		const isShown = (place) => Slides[place].isVisible();
		if (null !== id)
			return placesOf(api, shows(api).find((show) => id === show.id)).filter(isShown);
		return "range" === scope ? Slides.map((slide, place) => place).slice(first - 1, last).filter(isShown) : null;
	}

	/**
	 * @param {string} holder  the id of an element
	 * @param {number|null} from  the place of the slide to begin with, or null for the first one
	 * @param {number|null} own  the id of an own show, or null for what the file wants
	 * @returns {boolean} whether there is something to show
	 */
	Daftar["startShow"] = function (api, holder, from, own) {
		const manager = teach(api), places = wayOf(api, own), at = null === from || !places ? 0 : places.indexOf(from);
		if (places && !places.length)
			return false;
		route = places && at >= 0 ? {places, at, back: null} : null; // a slide outside is shown with all the others
		if (isPlain = !settings(api)["hasEffects"])
			refresh(api);
		manager.StartSlideNum = -1; // that of the last show would count as one that is not hidden
		api.StartDemonstration(holder, route ? places[at] : null === from ? manager.GetFirstVisibleSlide() : from);
		return true;
	};

	/** The room for the slides has another size. */
	Daftar["fitShow"] = (api) => managerOf(api).Resize();
	/** The places of the slides in the order of the show. */
	const wayNow = Daftar["showPlaces"] = (api) => route ? route.places : presentationOf(api).Slides.map((slide, place) => place).filter((place) => managerOf(api).IsVisibleSlide(place));
	/** Goes on with one of them. @param {number} at  among showPlaces() */
	Daftar["goInShow"] = function (api, at) {
		const manager = managerOf(api);
		if (route)
			goTo(manager, at);
		else
			manager.GoToSlide(wayNow(api)[at]);
	};
	/** The slide that is shown: where it is on the screen and in the show. at: among showPlaces(). width of the slide in mm. null: the show is over */
	Daftar["slideInShow"] = function (api) {
		const manager = managerOf(api), slide = manager.Mode ? manager.GetCurrentSlide() : null;
		if (!slide)
			return null;
		const {Rect} = manager.Transition, px = (length) => AscCommon.AscBrowser.convertToRetinaValue(length);
		return {
			"place": manager.SlideNum, "id": slide.Id, "at": route ? here(manager) : wayNow(api).indexOf(manager.SlideNum), "isTurning": manager.Transition.IsPlaying(),
			"left": px(Rect.x), "top": px(Rect.y), "width": px(Rect.w), "height": px(Rect.h), "size": presentationOf(api).GetWidthMM()
		};
	};

	// ---- links that lead through the show ----

	const Api = Asc.asc_docs_api.prototype, follow = Api.sync_HyperlinkClickCallback, tell = Api.sync_DemonstrationSlideChanged;
	Api["sync_DemonstrationSlideChanged"] = Api.sync_DemonstrationSlideChanged = function (place, before) {
		if (before >= 0 && before < presentationOf(this).Slides.length)
			latest = before;
		tell.apply(this, arguments);
	};
	const OWN = /^ppaction:\/\/customshow\?id=(\d+)(&return=true)?/;
	Api["sync_HyperlinkClickCallback"] = Api.sync_HyperlinkClickCallback = function (link) {
		const manager = managerOf(this), own = OWN.exec(link);
		if (!manager.Mode)
			follow.call(this, link);
		else if ("ppaction://hlinkshowjump?jump=endshow" === link)
			this.EndDemonstration();
		else if ("ppaction://hlinkshowjump?jump=lastslideviewed" === link)
			latest >= 0 && manager.GoToSlide(latest);
		else if (own) {
			const id = Number(own[1]), places = shows(this).some((show) => id === show.id) ? wayOf(this, id) : [];
			if (places.length) {
				route = {places, at: 0, back: own[2] ? {route: route, place: manager.SlideNum} : null};
				goTo(manager, 0);
			}
		} else
			follow.call(this, link);
	};

	// ---- what comes of a show ----

	/**
	 * Lines that were drawn while showing become shapes on their slides.
	 * @param {{slide: string, points: number[][], colour: number[], width: number, faint: number}[]} lines  slide: its id. points and width in mm, faint in percent
	 */
	Daftar["keepLines"] = (api, lines) => Daftar["inOneStep"](presentationOf(api), function () {
		const presentation = presentationOf(api);
		presentation.StartAction(AscDFH.historydescription_Presentation_SaveAnnotations);
		for (const line of lines) {
			const slide = presentation.Slides.find((one) => line["slide"] === one.Id);
			if (slide)
				slide.addToSpTreeToPos(undefined, shapeOf(api, slide, line));
		}
		presentation.FinalizeAction();
	});
	function shapeOf(api, slide, line) {
		const [red, green, blue] = line["colour"], pen = new AscFormat.CLn(), join = new AscFormat.LineJoin();
		join.setType(AscFormat.LineJoinType.Round);
		pen.setFill(AscFormat.CreateSolidFillRGBA(red, green, blue, 255));
		if (line["faint"])
			pen.Fill.setTransparent(Math.round(255 * (1 - line["faint"] / 100)));
		pen.setW(line["width"] * 36000);
		pen.setJoin(join);
		pen.setCap(Asc["c_oAscLineCapType"]["Round"]);
		const arrPoint = curve(line["points"]), controller = slide.graphicObjects;
		const shape = AscFormat.PolyLine.prototype.getShape.call({arrPoint, continuousRanges: [[0, arrPoint.length - 1]], bInk: true, pen, drawingObjects: controller}, false, api.WordControl.m_oDrawingDocument, controller);
		shape.setParent(slide);
		return shape;
	}
	/** The points and between two of them the two that bend the line, so that it goes through all of them without a corner. */
	function curve(points) {
		const [first] = points, all = points.length > 1 ? points : [first, [first[0] + 0.01, first[1]]], last = all.length - 1, found = [];
		const add = ([x, y], [nextX, nextY], [beforeX, beforeY], side) => found.push({x: x + side * (nextX - beforeX) / 6, y: y + side * (nextY - beforeY) / 6});
		all.forEach(function (point, i) {
			const before = all[Math.max(0, i - 1)], after = all[Math.min(last, i + 1)];
			if (i > 0)
				add(point, after, before, -1);
			found.push({x: point[0], y: point[1]});
			if (i < last)
				add(point, after, before, 1);
		});
		return found;
	}

	const changeEnds = (api, act) => Daftar["inOneStep"](presentationOf(api), function () {
		const presentation = presentationOf(api);
		presentation.StartAction(AscDFH.historydescription_Presentation_ApplyTransition);
		presentation.Slides.forEach(function (slide, place) {
			const props = new Asc.CAscSlideTransition();
			if (act(props, place, slide.transition))
				slide.applyTransition(props);
		});
		presentation.FinalizeAction();
	});
	/** Each slide that is named here goes on by itself after its time. @param {number[]} times  ms, in the order of the slides, with holes */
	Daftar["setSlideTimes"] = function (api, times) {
		changeEnds(api, function (props, place) {
			props.SlideAdvanceAfter = true;
			props.SlideAdvanceDuration = times[place];
			return undefined !== times[place];
		});
	};
	/** No slide goes on by itself any more. */
	Daftar["removeSlideTimes"] = (api) => changeEnds(api, function (props, place, now) {
		props.SlideAdvanceAfter = false;
		props.SlideAdvanceOnMouseClick = true;
		return now.SlideAdvanceAfter;
	});
	/** ms, or null for a slide that waits for a finger. */
	Daftar["slideTimes"] = (api) => presentationOf(api).Slides.map(({transition}) => transition.SlideAdvanceAfter ? transition.SlideAdvanceDuration : null);

	// ---- a small picture of a slide ----

	const drawn = new WeakMap(); // slide → {point, width, picture}, for as long as nothing changes
	/** @param {number} width  px @returns {string} an address */
	Daftar["slidePicture"] = function (api, place, width) {
		const {History} = AscCommon, point = History.Points[History.Index], presentation = presentationOf(api), slide = presentation.Slides[place], known = drawn.get(slide);
		if (known && known.point === point && known.width === width)
			return known.picture;
		const canvas = document.createElement("canvas"), across = presentation.GetWidthMM(), down = presentation.GetHeightMM(), graphics = new AscCommon.CGraphics(), marks = api.ShowParaMarks;
		canvas.width = width;
		canvas.height = Math.round(width * down / across);
		graphics.IsNoDrawingEmptyPlaceholder = true;
		graphics.IsThumbnail = true;
		graphics.init(canvas.getContext("2d"), canvas.width, canvas.height, across, down);
		graphics.m_oFontManager = AscCommon.g_fontManager;
		graphics.transform(1, 0, 0, 1, 0, 0);
		api.ShowParaMarks = false;
		try {
			presentation.DrawPage(place, graphics);
		} finally {
			api.ShowParaMarks = marks;
		}
		const picture = canvas.toDataURL("image/png");
		drawn.set(slide, {point, width, picture});
		return picture;
	};
})();
