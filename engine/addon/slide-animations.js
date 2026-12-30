// The effects with which things come onto a slide, move on it and go. The engine makes, orders and plays them; here a menu
// can ask it for that. With an effect stand here also its sound, of which the engine knows nothing, and its paragraph.
// Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"], {History} = AscCommon;
	const PATH = 4, RIGHT = 63, OWN = 0; // the effects that move something, the one to the right, and one with an own path
	const USUAL_DELTA = 10000, WHOLE = 100000, DEGREE = 60000; // as in a file: between letters, of a size, of a turn
	const MARK = "daftar/"; // before a sound: see web/js/converter/transitions.js
	const ACTIVE = 1; // what the engine calls an effect that begins to play
	const START = {};
	START[AscFormat.NODE_TYPE_CLICKEFFECT] = "tap";
	START[AscFormat.NODE_TYPE_WITHEFFECT] = "with";
	START[AscFormat.NODE_TYPE_AFTEREFFECT] = "after";
	const LETTERS = {"word": AscFormat.ITERATEDATA_TYPE_WORD, "letter": AscFormat.ITERATEDATA_TYPE_LETTER};
	const TIMING = AscFormat.CTiming.prototype;
	const presentationOf = (api) => api.WordControl.m_oLogicDocument, slideOf = (api) => presentationOf(api).GetCurrentSlide();
	const isA = (node, type) => node.getObjectType() === type;

	// ---- what the engine did wrong ----

	// With each change of an effect it threw away how loud a sound or a video is, and all else that is said about it.
	const buildTree = TIMING.buildTree;
	TIMING.buildTree = function (sequences) {
		const root = this.getTimingRootNode(), films = root ? root.getChildrenTimeNodes().filter((node) => node.isVideo() || node.isAudio()).map((node) => node.createDuplicate()) : [];
		const added = buildTree.call(this, sequences);
		if (films.length) {
			const now = this.getTimingRootNode();
			films.forEach((film) => now.pushToChildTnLst(film));
			this.updateNodesIDs();
		}
		return added;
	};
	// It played no effect that has a sound.
	const {isValid} = AscFormat.CTgtEl.prototype;
	AscFormat.CTgtEl.prototype.isValid = function () {
		const {parent} = this;
		return !!parent && (isA(parent, AscDFH.historyitem_type_CMediaNode) || isA(parent, AscDFH.historyitem_type_Cond)) || isValid.call(this);
	};

	// ---- what an effect says ----

	/** All parts of an effect of this kind, as in a file. */
	function partsOf(effect, type) {
		const found = [];
		effect.traverse(function (one) {
			if (isA(one, type))
				found.push(one);
			return false;
		});
		return found;
	}
	function paragraphOf(effect) {
		const target = partsOf(effect, AscDFH.historyitem_type_SpTgt).find((one) => one.txEl && one.txEl.pRg);
		return target ? target.txEl.pRg.st : null;
	}
	function setParagraph(effect, paragraph) {
		partsOf(effect, AscDFH.historyitem_type_SpTgt).forEach(function (one) {
			if (null === paragraph)
				return one.setTxEl(null);
			const text = new AscFormat.CTxEl(), range = new AscFormat.CIndexRg();
			range.setSt(paragraph);
			range.setEnd(paragraph);
			text.setPRg(range);
			one.setTxEl(text);
		});
	}
	const soundsIn = (effect) => (effect.cTn.subTnLst ? effect.cTn.subTnLst.list.filter((one) => one.isAudio()) : []);
	function soundOf(effect) {
		const [sound] = soundsIn(effect), mark = sound && sound.cMediaNode && sound.cMediaNode.cTn && sound.cMediaNode.cTn.evtFilter;
		return mark && 0 === mark.indexOf(MARK) ? mark.slice(MARK.length) : null;
	}
	const opacityIn = (effect) => partsOf(effect, AscDFH.historyitem_type_AnimEffect).find((one) => /opacity/.test(one.prLst || ""));
	/** How much larger, how far turned or how transparent it makes something: percent, degrees, percent. null: nothing of that */
	function amountOf(effect) {
		const [size] = partsOf(effect, AscDFH.historyitem_type_AnimScale), [turn] = partsOf(effect, AscDFH.historyitem_type_AnimRot), seen = opacityIn(effect);
		const {presetID} = effect.cTn;
		if (3 !== effect.cTn.presetClass && 0 !== effect.cTn.presetClass)
			return null;
		return 6 === presetID && size && size.by ? size.by.x / 1000 : 8 === presetID && turn && null !== turn.by ? turn.by / DEGREE : 9 === presetID && seen ? 100 - Math.round(parseFloat(seen.prLst.split(":")[1]) * 100) : null;
	}
	function setAmount(effect, amount) {
		const {presetID} = effect.cTn;
		if (null === amountOf(effect))
			return;
		if (6 === presetID)
			partsOf(effect, AscDFH.historyitem_type_AnimScale).forEach(function (one) {
				const by = new AscFormat.CTLPoint();
				by.setX(amount * 1000);
				by.setY(amount * 1000);
				one.setBy(by);
			});
		else if (8 === presetID)
			partsOf(effect, AscDFH.historyitem_type_AnimRot).forEach((one) => one.setBy(amount * DEGREE));
		else {
			const rest = String(Math.round(100 - amount) / 100);
			opacityIn(effect).setPrLst("opacity: " + rest);
			partsOf(effect, AscDFH.historyitem_type_Set).filter((one) => one.to && one.cBhvr && one.cBhvr.getAttributes().some((name) => "style.opacity" === name.text)).forEach((one) => one.to.setStrVal(rest));
		}
	}
	/** [red, green, blue], or null when it has none */
	function colourOf(timing, effect) {
		return AscFormat.ExecuteNoHistory(function () {
			const colour = timing.getPropertiesFromEffects([effect]).asc_getColor();
			return colour ? [colour.asc_getR(), colour.asc_getG(), colour.asc_getB()] : null;
		}, this, []);
	}

	const effectsOf = (slide) => (slide && slide.timing ? slide.timing.getAllAnimEffects() : []);
	/**
	 * All effects of the open slide, in the order in which they come.
	 * thing: the id of a drawing. kind, preset, way: the engine's numbers, see web/js/editor/effects.js. delay, duration: ms. repeat: how often, -1: until the next tap, -2: as long as the slide is there.
	 * trigger: the id of the drawing whose tap begins it, or null: in its turn. paragraph: from 0, or null: all of it. letters: "word", "letter" or null: together. isBackAtEnd: it is as before when it is over.
	 */
	Daftar["effects"] = function (api) {
		const slide = slideOf(api);
		return effectsOf(slide).map(function (effect) {
			const its = effect.cTn, repeat = effect.asc_getRepeatCount(), letters = its.iterate && Object.keys(LETTERS).find((name) => LETTERS[name] === its.iterate.type);
			return {
				"thing": effect.getObjectId(), "kind": its.presetClass, "preset": its.presetID, "way": its.presetSubtype || 0,
				"start": START[its.nodeType] || "tap", "delay": its.getDelay(), "duration": effect.asc_getDuration(), "repeat": repeat > 0 ? repeat / 1000 : repeat, "turnsBack": !!its.autoRev, "isBackAtEnd": !!effect.asc_getRewind(),
				"trigger": effect.isPartOfMainSequence() ? null : effect.isPartOfInteractiveSeq(), "paragraph": paragraphOf(effect), "letters": letters || null,
				"colour": colourOf(slide.timing, effect), "amount": amountOf(effect), "sound": soundOf(effect), "isChosen": !!effect.isSelected()
			};
		});
	};
	/** How many paragraphs with letters in them the drawing with this id has. */
	Daftar["countParagraphs"] = (api, id) => paragraphsOf(id).length;
	function paragraphsOf(id) {
		const thing = AscCommon.g_oTableId.Get_ById(id), content = thing && thing.getDocContent && thing.getDocContent();
		return content ? content.Content.map((paragraph, i) => (paragraph.IsEmpty() ? -1 : i)).filter((i) => i >= 0) : [];
	}

	// ---- choosing ----

	const redraw = (presentation) => presentation.DrawingDocument.OnRecalculateSlide(presentation.CurPage);
	/** Chooses these effects of the slide, and nothing else. What moves is chosen, too, unless none of them is given. @param {number[]} places  in effects() */
	Daftar["chooseEffects"] = function (api, places) {
		const presentation = presentationOf(api), all = effectsOf(slideOf(api)), chosen = places.map((place) => all[place]).filter(Boolean);
		if (chosen.length)
			Daftar["chooseDrawings"](api, chosen.map((effect) => effect.getObjectId()).filter((id, i, ids) => i === ids.indexOf(id)));
		all.forEach((effect) => effect.deselect());
		chosen.forEach((effect) => effect.select());
		presentation.Document_UpdateInterfaceState();
		redraw(presentation);
	};

	// ---- changing ----

	/** One step to undo. @param {(timing: object, slide: object) => void} act */
	function change(api, act) {
		const presentation = presentationOf(api), slide = presentation.GetCurrentSlide();
		if (!slide)
			return;
		presentation.StopAnimationPreview();
		Daftar["inOneStep"](presentation, function () {
			History.Create_NewPoint(AscDFH.historydescription_Presentation_ApplyTransition);
			if (!slide.timing)
				slide.setTiming(new AscFormat.CTiming());
			act(slide.timing, slide);
			sayParagraphs(slide.timing);
			const root = slide.timing.getTimingRootNode();
			if (!root || !root.getChildrenTimeNodes().length)
				slide.setTiming(null);
		});
		redraw(presentation);
	}
	Daftar["changeTiming"] = change; // for the other files here

	/** PowerPoint wants to be told of what comes paragraph by paragraph. */
	function sayParagraphs(timing) {
		const all = timing.getAllAnimEffects(), old = timing.bldLst ? timing.bldLst.list : [];
		const inParts = all.filter((effect) => null !== paragraphOf(effect)).map((effect) => effect.getObjectId()).filter((id, i, ids) => i === ids.indexOf(id));
		const isParts = (one) => isA(one, AscDFH.historyitem_type_BldP) && AscFormat.ParaBuildType_p === one.build;
		const stay = old.filter((one) => all.some((effect) => one.spid === effect.getObjectId()) && isParts(one) === inParts.includes(one.spid)), added = inParts.filter((id) => !stay.some((one) => id === one.spid));
		if (!added.length && stay.length === old.length)
			return;
		const list = new AscFormat.CBldLst();
		stay.forEach((one) => list.push(one.createDuplicate()));
		added.forEach(function (id) {
			const one = new AscFormat.CBldP();
			one.setSpid(id);
			one.setGrpId(0);
			one.setBuild(AscFormat.ParaBuildType_p);
			list.push(one);
		});
		timing.setBldLst(list.list.length ? list : null);
	}

	/** Runs act(effect) for the chosen ones, and puts what it gives in their places. */
	function putInstead(timing, act) {
		timing.buildTree(timing.getEffectsSequences().map(([trigger, ...effects]) => [trigger, ...effects.flatMap((effect) => (effect.isSelected() ? act(effect) : [effect]))]));
	}
	/** Another effect in the place of this one: when it begins, its paragraph and its sound stay. */
	function inPlaceOf(old, made) {
		const from = old.cTn, to = made.cTn;
		to.setNodeType(from.nodeType);
		to.changeDelay(from.getDelay());
		if (null !== from.grpId && undefined !== from.grpId)
			to.setGrpId(from.grpId);
		if (from.iterate)
			to.setIterate(from.iterate.createDuplicate());
		if (from.subTnLst)
			to.setSubTnLst(from.subTnLst.createDuplicate());
		setParagraph(made, paragraphOf(old));
		made.selected = true;
		return [made];
	}
	/** Puts it in the place of the chosen effects. If none is chosen, each chosen drawing gets one more: the first after a tap, the others together with it. @param {(id: string) => object} make */
	function put(api, make) {
		change(api, function (timing, slide) {
			if (timing.getSelectedEffects().length)
				return putInstead(timing, (effect) => inPlaceOf(effect, make(effect.getObjectId())));
			const things = slide.graphicObjects.selectedObjects.filter((one) => !(one instanceof AscFormat.MoveAnimationDrawObject));
			const made = things.map(function (one, i) {
				const effect = make(one.Get_Id());
				effect.cTn.setNodeType(i ? AscFormat.NODE_TYPE_WITHEFFECT : AscFormat.NODE_TYPE_CLICKEFFECT);
				effect.selected = true;
				return effect;
			});
			timing.addEffectsToMainSequence(made);
		});
	}
	/** @param {number} kind  @param {number} preset  @param {number} way  the engine's numbers, see effects() */
	Daftar["putEffect"] = (api, kind, preset, way) => put(api, (id) => TIMING.createEffect(id, kind, preset, way, null));
	/** An own path. @param {number[][]} points  how far it goes from where the thing is: [across, down], in parts of the width and the height of the slide */
	Daftar["putPath"] = function (api, points) {
		const short = (number) => String(Math.round(number * WHOLE) / WHOLE), path = "M 0 0 " + points.map(([x, y]) => "L " + short(x) + " " + short(y)).join(" ") + " E";
		put(api, function (id) {
			const effect = TIMING.createEffect(id, PATH, RIGHT, OWN, null);
			partsOf(effect, AscDFH.historyitem_type_AnimMotion).forEach(function (one) {
				one.setPath(path);
				one.setPtsTypes(null);
				one.setRCtr(null);
			});
			effect.cTn.setPresetID(OWN);
			return effect;
		});
	};
	Daftar["removeEffects"] = (api) => change(api, (timing) => timing.removeSelectedEffects());
	Daftar["canMoveEffects"] = function (api, isEarlier) {
		const slide = slideOf(api);
		return !!slide && !!slide.timing && !!slide.timing.canMoveAnimation(isEarlier, 1);
	};
	Daftar["moveEffects"] = (api, isEarlier) => change(api, (timing) => timing.moveAnimation(isEarlier, 1));

	const countMedia = Daftar["countMedia"];
	Daftar["countMedia"] = (api) => countMedia(api) + presentationOf(api).Slides.reduce((sum, slide) => sum + effectsOf(slide).filter(soundOf).length, 0);

	function setSound(effect, sound) {
		const its = effect.cTn, others = its.subTnLst ? its.subTnLst.list.filter((one) => !one.isAudio()) : [];
		if (!sound && !others.length)
			return its.setSubTnLst(null);
		const list = new AscFormat.CTnLst();
		others.forEach((one) => list.push(one.createDuplicate()));
		if (sound) { // as PowerPoint writes it
			const audio = new AscFormat.CAudio(), node = new AscFormat.CCMediaNode(), times = new AscFormat.CCTn(), start = new AscFormat.CCond(), end = new AscFormat.CCond();
			start.setEvt(AscFormat.COND_EVNT_BEGIN);
			start.setDelay("0");
			start.setTn(its.id);
			end.setEvt(AscFormat.COND_EVNT_ON_STOPAUDIO);
			end.setDelay("0");
			end.setTgtEl(new AscFormat.CTgtEl());
			times.setDisplay(false);
			times.setMasterRel(AscFormat.TLMasterRelationSameClick);
			times.setEvtFilter(MARK + sound);
			times.setStCondLst(new AscFormat.CCondLst());
			times.stCondLst.push(start);
			times.setEndCondLst(new AscFormat.CCondLst());
			times.endCondLst.push(end);
			node.setCTn(times);
			node.setTgtEl(new AscFormat.CTgtEl());
			audio.setCMediaNode(node);
			list.push(audio);
		}
		its.setSubTnLst(list);
	}

	const CHANGE = {
		"way": function (effect, way) {
			const paragraph = paragraphOf(effect);
			effect.cTn.changeSubtype(way);
			setParagraph(effect, paragraph);
		},
		"delay": (effect, ms) => effect.cTn.changeDelay(ms),
		"duration": (effect, ms) => effect.cTn.changeEffectDuration(ms),
		"repeat": (effect, times) => effect.cTn.changeRepeatCount(times > 0 ? Math.round(times * 1000) : times),
		"turnsBack": (effect, does) => effect.cTn.setAutoRev(does),
		"isBackAtEnd": (effect, is) => effect.cTn.changeRewind(is),
		"colour": (effect, colour) => effect.changeColor(colour), // an asc_CColor
		"amount": setAmount,
		"sound": setSound, // its name as in an address, and its name among the media, like "bell.wav/transition-1.wav", or null
		"letters": function (effect, letters) {
			if (!letters)
				return effect.cTn.setIterate(null);
			const each = new AscFormat.CIterateData();
			each.setType(LETTERS[letters]);
			each.setTmPct(USUAL_DELTA);
			effect.cTn.setIterate(each);
		}
	};
	/** Changes the chosen effects. @param {"way"|"delay"|"duration"|"repeat"|"turnsBack"|"isBackAtEnd"|"colour"|"amount"|"sound"|"letters"} what  @param value  as effects() gives it */
	Daftar["changeEffects"] = (api, what, value) => change(api, function (timing) {
		timing.getSelectedEffects().forEach((effect) => CHANGE[what](effect, value));
		timing.buildTree(timing.getEffectsSequences()); // what comes after them begins at another time
	});
	/** @param {"tap"|"with"|"after"} start */
	Daftar["setEffectStart"] = (api, start) => change(api, function (timing) {
		const sequences = timing.getEffectsSequences(), type = Number(Object.keys(START).find((one) => start === START[one]));
		timing.getSelectedEffects().forEach((effect) => effect.cTn.setNodeType(type));
		timing.buildTree(sequences);
	});
	/** @param {string|null} id  the drawing whose tap begins the chosen effects. null: they come in their turn */
	Daftar["setEffectTrigger"] = (api, id) => change(api, function (timing) {
		const all = timing.getEffectsSequences(), moved = [];
		const rest = all.map((sequence) => (id === sequence[0] ? sequence : sequence.filter(function (effect, i) {
			const goes = i > 0 && effect.isSelected();
			if (goes)
				moved.push(effect);
			return !goes;
		})));
		const place = rest.find((sequence) => id === sequence[0]) || [id];
		if (!rest.includes(place))
			rest.splice(id ? rest.length : 0, 0, place);
		if (1 === place.length && moved.length && id)
			moved[0].cTn.setNodeType(AscFormat.NODE_TYPE_CLICKEFFECT); // something has to begin
		place.push(...moved);
		timing.buildTree(rest);
	});

	/** The chosen effects come for each paragraph alone, or for all of a thing at once. */
	Daftar["setByParagraph"] = (api, isAlone) => change(api, function (timing) {
		const done = [];
		putInstead(timing, function (effect) {
			const id = effect.getObjectId(), {presetClass, presetID} = effect.cTn, name = [id, presetClass, presetID, effect.isPartOfInteractiveSeq()].join(" "), isIn = null !== paragraphOf(effect);
			if (isIn === isAlone)
				return [effect];
			const copy = function (paragraph) {
				const made = effect.createDuplicate();
				made.cTn.setGrpId(0);
				setParagraph(made, paragraph);
				made.selected = true;
				return made;
			};
			if (isAlone) {
				const all = paragraphsOf(id);
				return all.length ? all.map(copy) : [effect];
			}
			if (done.includes(name))
				return []; // the first of them stands for all
			done.push(name);
			return [copy(null)];
		});
	});

	// ---- playing ----

	let tell = null;
	const par = AscFormat.CPar.prototype, setState = par.setState;
	par.setState = function (state) {
		if (tell && ACTIVE === state && ACTIVE !== this.state && this.isAnimEffect()) {
			const sound = soundOf(this);
			if (sound)
				tell("once/" + sound);
		}
		return setState.apply(this, arguments);
	};
	/** @param {(sound: string) => void} fn  gets the sound of an effect that begins, in a show and when it is only looked at: like onTransitionSound() */
	Daftar["onEffectSound"] = function (fn) { tell = fn; };
	/** Where a place on the screen is on the open slide: [across, down], in parts of its width and its height. x, y: px in the window */
	Daftar["onSlideAt"] = function (api, x, y) {
		const presentation = presentationOf(api), {zoom} = AscCommon.AscBrowser, at = presentation.DrawingDocument.ConvertCoordsFromCursor2(x * zoom, y * zoom);
		return [at.X / presentation.GetWidthMM(), at.Y / presentation.GetHeightMM()];
	};
	/** The numbers of the effects stand beside the things, and paths are seen. */
	Daftar["showEffectNumbers"] = (api, isShown) => api.asc_onShowAnimTab(isShown);
	Daftar["areEffectNumbersShown"] = (api) => !!api.bIsShowAnimTab;
})();
