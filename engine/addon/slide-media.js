// Sound and video on slides. A file has them beside a picture, and the engine finds them by the name of that picture: with
// another picture they would be gone. Here each has a name of its own for as long as the file is open. And the engine
// leaves playing them to its own desktop program. Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const VIDEO = 7, SOUND = 8; // the engine's numbers for them
	const USUAL_VOLUME = 80, TREMBLE = 10; // percent as in PowerPoint, and px
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;
	let films = {}; // own name → Blob

	/** What the engine keeps about the sound or video of a drawing, or null. */
	function noted(one) {
		const its = one.getUniMedia ? one.getUniMedia() : null;
		return its && (VIDEO === its.type || SOUND === its.type) && "string" === typeof its.media ? its : null;
	}
	function filmOf(one) {
		const its = noted(one);
		return its && films[its.media] || null;
	}
	// Only beside a picture whose name says so does the converter look for sound and video. Any picture may be given to them.
	Daftar["pictureName"] = "display8image-added";
	const newName = (ending) => "maskFile-" + String(Math.random()).slice(2) + "." + ending; // the converter looks only at its ending

	/** @param {(one, its) => void} act  its: see noted() */
	function forAll(api, act) {
		const {Slides, slideMasters} = presentationOf(api);
		const look = (ones) => ones.forEach(function (one) {
			if (one.spTree)
				return look(one.spTree);
			const its = noted(one);
			if (its)
				act(one, its);
		});
		Slides.forEach((slide) => look(slide.cSld.spTree));
		slideMasters.forEach(function (master) {
			look(master.cSld.spTree);
			master.sldLayoutLst.forEach((layout) => look(layout.cSld.spTree));
		});
	}

	// ---- in the file ----

	/** The name that the converter gives it, and looks for: that of the picture, with another ending. */
	function nameInFile(one, its) {
		const picture = one.blipFill && one.blipFill.RasterImageId || "";
		return AscCommon.GetFileName(AscCommon.g_oDocumentUrls.getImageLocal(picture) || picture) + "." + AscCommon.GetFileExtension(its.media);
	}

	const kept = Daftar["getMedia"];
	const Api = Asc.asc_docs_api.prototype, openFile = Api.OpenDocumentFromBin;
	Api.OpenDocumentFromBin = function () {
		openFile.apply(this, arguments);
		films = {};
		const media = kept();
		forAll(this, function (one, its) {
			const film = media[nameInFile(one, its)];
			if (film) {
				its.media = newName(AscCommon.GetFileExtension(its.media));
				films[its.media] = film;
			}
		});
	};
	Daftar["getMedia"] = function () {
		const media = kept();
		forAll(Asc.editor, function (one, its) {
			if (films[its.media])
				media[nameInFile(one, its)] = films[its.media];
		});
		return media;
	};
	/** How many drawings have sound or video. */
	Daftar["countMedia"] = function (api) {
		let count = 0;
		forAll(api, () => { count++; });
		return count;
	};

	// What was copied may come into another file.
	const copy = Daftar["copy"], paste = Daftar["paste"];
	Daftar["copy"] = function (api, cut) {
		const all = {};
		forAll(api, function (one, its) {
			if (films[its.media])
				all[its.media] = films[its.media];
		});
		const copied = copy(api, cut);
		if (copied)
			Object.keys(all).forEach((name) => { copied["pictures"][name] = all[name]; });
		return copied;
	};
	Daftar["paste"] = function (api, text, html, pictures) {
		Object.keys(pictures || {}).filter((name) => 0 === name.indexOf("maskFile-")).forEach((name) => { films[name] = pictures[name]; });
		return paste(api, text, html, pictures);
	};

	/**
	 * Puts sound or a video in the middle of the open slide, and chooses it.
	 * @param {Blob} picture  what is seen of it as long as it does not play
	 * @param {number} width  in px, like the height. A slide that is smaller makes it smaller
	 */
	Daftar["addMedia"] = (api, picture, film, ending, isVideo, width, height) => new Promise(function (resolve) {
		const address = Daftar["pictureAddress"](picture), name = newName(ending);
		api.ImageLoader.LoadImagesWithCallback([address], function () {
			const presentation = presentationOf(api), its = presentation.GetCurrentSlideController();
			if (its) {
				const image = {src: address, Image: {width: width, height: height}};
				if (isVideo)
					image.videoUrl = name;
				else
					image.audioUrl = name;
				presentation.addImages([image]);
				films[name] = film;
				noted(its.getSelectedArray()[0]).media = name;
				presentation.Document_UpdateInterfaceState();
			}
			resolve();
		});
	});

	/** The one that is chosen, or null. @returns {{isVideo: boolean, film: Blob, ending: string}|null} */
	Daftar["chosenMedia"] = function (api) {
		const its = presentationOf(api).GetCurrentSlideController(), chosen = its ? its.getSelectedArray() : [];
		const film = 1 === chosen.length ? filmOf(chosen[0]) : null;
		return film && {"isVideo": VIDEO === noted(chosen[0]).type, "film": film, "ending": AscCommon.GetFileExtension(noted(chosen[0]).media)};
	};

	// ---- in the show ----

	AscFormat.CImageShape.prototype.getMediaFileName = function () { return filmOf(this) ? noted(this).media : null; };

	let tell = null;
	const managerOf = (api) => api.WordControl.DemonstrationManager;
	const slideOf = (api) => presentationOf(api).Slides[managerOf(api).SlideNum];

	/** What the file says about playing it. */
	function nodeOf(slide, one) {
		const root = slide.timing ? slide.timing.getTimingRootNode() : null;
		let node = null;
		if (root)
			root.traverseTimeNodes(function (other) {
				if ((other.isVideo() || other.isAudio()) && other.cMediaNode && one.Id === other.cMediaNode.getTargetObjectId())
					node = other;
				return null !== node;
			});
		return node;
	}

	/** hides: it is only seen while it plays. goesOn: it does not end with the slide. rewinds: at its end it is as before */
	function settingsOf(slide, one) {
		const node = nodeOf(slide, one), its = node ? node.cMediaNode : null, times = node ? node.getAttributesObject() : null;
		return {
			"volume": its && AscFormat.isRealNumber(its.vol) ? its.vol / 1000 : USUAL_VOLUME, "isMute": !!(its && its.mute),
			"fills": !!(node && node.fullScrn), "repeats": !!times && "indefinite" === times.repeatCount,
			"hides": !!its && false === its.showWhenStopped, "goesOn": !!its && its.numSld > 1, "rewinds": !!times && AscFormat.NODE_FILL_REMOVE === times.fill
		};
	}
	/** Where it is on the screen, in px, and how it plays. angle: in degrees. volume: in percent */
	function about(api, one) {
		const {Rect} = managerOf(api).Transition, px = (length) => AscCommon.AscBrowser.convertToRetinaValue(length);
		const scale = px(Rect.w) / presentationOf(api).GetWidthMM(), width = one.extX * scale, height = one.extY * scale;
		return Object.assign({
			"id": one.Id, "isVideo": VIDEO === noted(one).type, "film": filmOf(one),
			"left": px(Rect.x) + one.transform.TransformPointX(one.extX / 2, one.extY / 2) * scale - width / 2,
			"top": px(Rect.y) + one.transform.TransformPointY(one.extX / 2, one.extY / 2) * scale - height / 2,
			"width": width, "height": height, "angle": one.getFullRotate() * 180 / Math.PI
		}, settingsOf(slideOf(api), one));
	}
	const {checkHiddenInAnimation} = AscFormat.CImageShape.prototype; // it is only asked in the show
	AscFormat.CImageShape.prototype.checkHiddenInAnimation = function () {
		return checkHiddenInAnimation.call(this) || !!filmOf(this) && this.parent instanceof AscCommonSlide.Slide && this.parent.graphicObjects.isSlideShow() && settingsOf(this.parent, this)["hides"];
	};

	// ---- how it plays, for the menu ----

	const PLAY = 3, BEGIN = 1, TOGGLE = 2; // a kind of effect, and two of that kind
	const chosenOne = function (api) {
		const its = presentationOf(api).GetCurrentSlideController(), chosen = its ? its.getSelectedArray() : [];
		return 1 === chosen.length && filmOf(chosen[0]) ? chosen[0] : null;
	};
	const playsIt = (effect, one) => PLAY === effect.cTn.presetClass && one.Id === effect.getObjectId();

	/**
	 * How the chosen sound or video plays in the show, or null. See settingsOf().
	 * start: "tap": when it is tapped. "slide": by itself with the slide, or with what comes before it. "turn": in its turn, with a tap anywhere
	 */
	Daftar["mediaSettings"] = function (api) {
		const one = chosenOne(api), slide = presentationOf(api).GetCurrentSlide();
		if (!one)
			return null;
		const begin = slide.timing ? slide.timing.getAllAnimEffects().find((effect) => playsIt(effect, one) && BEGIN === effect.cTn.presetID && effect.isPartOfMainSequence()) : null;
		return Object.assign({"start": !begin ? "tap" : begin.isClickEffect() ? "turn" : "slide"}, settingsOf(slide, one));
	};

	const targetOf = function (one) {
		const target = new AscFormat.CTgtEl(), thing = new AscFormat.CSpTgt();
		thing.setSpid(one.Id);
		target.setSpTgt(thing);
		return target;
	};
	/** Where the file says how it plays. A new one stands there when nothing was said about it. */
	function nodeFor(timing, slide, one) {
		const known = nodeOf(slide, one);
		if (known)
			return known;
		if (!timing.getTimingRootNode())
			timing.createTimingRoot();
		const node = VIDEO === noted(one).type ? new AscFormat.CVideo() : new AscFormat.CAudio(), its = new AscFormat.CCMediaNode(), times = new AscFormat.CCTn();
		times.setFill(AscFormat.NODE_FILL_HOLD);
		times.setDisplay(false);
		times.createStCondLstWithDelay("indefinite");
		its.setVol(USUAL_VOLUME * 1000);
		its.setCTn(times);
		its.setTgtEl(targetOf(one));
		node.setCMediaNode(its);
		timing.getTimingRootNode().pushToChildTnLst(node);
		timing.updateNodesIDs();
		return node;
	}
	/** The effect that begins it, or that begins and ends it in turn. */
	function playEffect(one, start) {
		const doesToggle = "tap" === start, effect = new AscFormat.CPar(), times = new AscFormat.CCTn(), command = new AscFormat.CCmd(), how = new AscFormat.CCBhvr(), its = new AscFormat.CCTn();
		its.setDur("1");
		its.setFill(AscFormat.NODE_FILL_HOLD);
		how.setCTn(its);
		how.setTgtEl(targetOf(one));
		command.setCBhvr(how);
		command.setType(AscFormat.TLCommandTypeCall);
		command.setCmd(doesToggle ? "togglePause" : "playFrom(0.0)");
		times.setPresetID(doesToggle ? TOGGLE : BEGIN);
		times.setPresetClass(PLAY);
		times.setPresetSubtype(0);
		times.setFill(AscFormat.NODE_FILL_HOLD);
		times.setNodeType("slide" === start ? AscFormat.NODE_TYPE_WITHEFFECT : AscFormat.NODE_TYPE_CLICKEFFECT);
		times.createStCondLstWithDelay("0");
		times.setChildTnLst(new AscFormat.CChildTnLst());
		effect.setCTn(times);
		effect.pushToChildTnLst(command);
		return effect;
	}
	function setStart(timing, one, start) {
		const all = timing.getEffectsSequences().map(([trigger, ...effects]) => [trigger, ...effects.filter((effect) => !playsIt(effect, one))]).filter((sequence) => sequence.length > 1);
		const effect = playEffect(one, start);
		if ("tap" === start)
			all.push([one.Id, effect]);
		else {
			if (!all[0] || null !== all[0][0])
				all.unshift([null]);
			if ("slide" === start)
				all[0].splice(1, 0, effect);
			else
				all[0].push(effect);
		}
		timing.buildTree(all);
	}
	const SET = {
		"volume": (node, percent) => node.cMediaNode.setVol(Math.round(percent * 1000)),
		"isMute": (node, is) => node.cMediaNode.setMute(is),
		"hides": (node, does) => node.cMediaNode.setShowWhenStopped(!does),
		"goesOn": (node, does) => node.cMediaNode.setNumSld(does ? 999 : null), // all that come after it, as PowerPoint writes it
		"fills": (node, does) => node.setFullScrn(does),
		"repeats": (node, does) => node.cMediaNode.cTn.setRepeatCount(does ? "indefinite" : null),
		"rewinds": (node, does) => node.cMediaNode.cTn.setFill(does ? AscFormat.NODE_FILL_REMOVE : AscFormat.NODE_FILL_HOLD)
	};
	/** @param {string} what  one of the words of mediaSettings() */
	Daftar["setMedia"] = (api, what, value) => Daftar["changeTiming"](api, function (timing, slide) {
		const one = chosenOne(api), node = nodeFor(timing, slide, one);
		if ("start" === what)
			setStart(timing, one, value);
		else
			SET[what](node, value);
	});

	// ---- in the show, again ----

	// The engine tells this when the file lets something play by itself.
	const COMMAND = /^(play|pause|resume|stop|togglePause)/;
	Api.callMediaPlayerCommand = function (command, its) {
		this.mediaData = its;
		const one = its ? its.getDrawing() : null;
		if (tell && one && COMMAND.test(command) && filmOf(one))
			tell(command, about(this, one));
	};

	/** The uppermost thing at this place of a slide, if it is sound or video that can be seen. */
	function filmAt(api, place) {
		const its = slideOf(api).graphicObjects, player = its.getAnimationPlayer();
		const find = (ones) => ones.slice().reverse().reduce(function (found, one) {
			if (found || Daftar["isSwitchedOff"](one) || one.isEmptyPlaceholder && one.isEmptyPlaceholder() || player && player.isDrawingHidden(one.Id))
				return found;
			return one.spTree ? find(one.spTree) : one.hitInInnerArea && one.hitInInnerArea(place.x, place.y) ? one : null;
		}, null);
		const one = find(slideOf(api).cSld.spTree);
		return one && filmOf(one) ? one : null;
	}

	/**
	 * From now on `fn` runs when something shall play or stop, in every show.
	 * @param {(command: string, what: object) => void} fn  command: 'togglePause', 'playFrom(0.0)', 'pause', 'resume' or 'stop'.  what: see about()
	 */
	Daftar["playMedia"] = function (api, fn) {
		if (!tell)
			listen(api);
		tell = fn;
	};
	/** The same about something as it is now, or null when it is not on the slide that is shown. */
	Daftar["mediaInShow"] = function (api, id) {
		const slide = slideOf(api), one = slide ? AscCommon.g_oTableId.Get_ById(id) : null;
		return one && filmOf(one) ? about(api, one) : null;
	};

	function listen(api) {
		const manager = managerOf(api), down = manager.onMouseDown, up = manager.onMouseUp;
		const isNear = (e) => Math.abs(e.pageX - manager.startPageX) <= TREMBLE && Math.abs(e.pageY - manager.startPageY) <= TREMBLE;
		let film = null; // under the finger
		manager.onMouseDown = function (e) {
			const place = api.isDrawSlideshowAnnotations() ? null : manager.documentMouseInfo(e);
			film = place ? filmAt(api, place) : null;
			if (!film)
				return down.apply(this, arguments);
			manager.startPageX = e.pageX;
			manager.startPageY = e.pageY;
			manager.isMouseDown = true;
			AscCommon.stopEvent(e);
			return false;
		};
		manager.onMouseUp = function (e) {
			const one = film, isTap = manager.isMouseDown && isNear(e);
			film = null;
			if (isTap && "touch" === e.pointerType) { // for the engine it is only one when the finger has not trembled at all
				manager.startPageX = e.pageX;
				manager.startPageY = e.pageY;
			}
			if (!one || !isTap)
				return up.apply(this, arguments);
			manager.isMouseDown = false;
			tell("togglePause", about(api, one));
			AscCommon.stopEvent(e);
			return false;
		};
	}
})();
