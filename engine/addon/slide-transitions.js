// How one slide gives way to the next. The engine shows ten kinds, and made a "fade" of all others: that was what the saved
// file had then. Here a transition remembers what the file says, and also its sound, of which the engine knows nothing.
// Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"], {History} = AscCommon, its = Asc.CAscSlideTransition.prototype;
	const SOUND = "daftar"; // an attribute that only web/js/converter/transitions.js knows
	const CUT = "p:cut", AT_ONCE = 10; // ms
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;

	// ---- what a transition remembers. own: {type, names, values}, or null. sound: like in the attribute, or null ----

	const parse = its.parseXmlParameters;
	its.parseXmlParameters = function (type, names, values) {
		const place = names.indexOf(SOUND), rest = (list) => list.filter((one, i) => i !== place);
		this.sound = place < 0 ? null : values[place];
		parse.call(this, type, rest(names), rest(values));
		this.own = "p:none" === type ? null : {type, names: rest(names), values: rest(values)};
		if (CUT === type)
			this.TransitionDuration = AT_ONCE;
	};

	const fill = its.fillXmlParams;
	its.fillXmlParams = function (names, values) {
		const {own, sound} = this;
		if (own) {
			names.push(...own.names);
			values.push(...own.values);
		}
		const type = own ? own.type : fill.call(this, names, values);
		if (type && sound) {
			names.push(SOUND);
			values.push(sound);
		}
		return type;
	};

	const copyTo = its.fillObject;
	its.fillObject = function (other) {
		copyTo.call(this, other);
		if (other) {
			other.own = this.own;
			other.sound = this.sound;
		}
	};

	const apply = its.applyProps;
	its.applyProps = function (props) {
		apply.call(this, props);
		if (undefined !== props.TransitionType && null !== props.TransitionType)
			this.own = props.own || null;
		if (undefined !== props.sound)
			this.sound = props.sound;
	};

	const reset = its.setDefaultParams;
	its.setDefaultParams = function () {
		reset.call(this);
		this.own = this.sound = null;
	};

	// ---- for the menu ----

	const isNone = (transition) => Asc.c_oAscSlideTransitionTypes.None === transition.TransitionType;

	/**
	 * Of the open slide.
	 * @returns {{type: string|null, params: Record<string, string>, duration: number, onTap: boolean, after: number|null, sound: string|null}}
	 *   type, params: as in the file, like p:push and {dir: "u"}. duration, after: ms. sound: see setTransitionSound()
	 */
	Daftar["transition"] = function (api) {
		const now = presentationOf(api).GetCurrentSlide().transition, names = [], values = [], params = {};
		const type = isNone(now) ? null : now.fillXmlParams(names, values);
		names.forEach(function (name, i) {
			if (SOUND !== name)
				params[name] = values[i];
		});
		return {"type": type, "params": params, "duration": now.TransitionDuration, "onTap": false !== now.SlideAdvanceOnMouseClick, "after": now.SlideAdvanceAfter ? now.SlideAdvanceDuration : null, "sound": type && now.sound || null};
	};

	// The sound of a slide is a part of the file, too, and may be taken away.
	const countMedia = Daftar["countMedia"];
	Daftar["countMedia"] = (api) => countMedia(api) + presentationOf(api).Slides.filter(({transition: {sound}}) => sound && "end" !== sound).length;

	/** Changes the chosen slides. @param {(change: object, now: object) => void} act  puts into the first what is to be other than in the second */
	function change(api, act) {
		const presentation = presentationOf(api);
		Daftar["inOneStep"](presentation, function () {
			History.Create_NewPoint(AscDFH.historydescription_Presentation_ApplyTransition);
			presentation.GetSelectedSlides().forEach(function (place) {
				const slide = presentation.Slides[place], props = new Asc.CAscSlideTransition();
				act(props, slide.transition);
				slide.applyTransition(props);
			});
		});
	}

	/** @param {string|null} type  @param {Record<string, string>} params  as transition() gives them  @param {number} duration  ms. The sound stays, but not without a transition */
	Daftar["setTransition"] = (api, type, params, duration) => change(api, function (props, now) {
		const names = Object.keys(params);
		props.parseXmlParameters(type || "p:none", names, names.map((name) => params[name]));
		if (!type)
			props.TransitionType = Asc.c_oAscSlideTransitionTypes.None; // the engine leaves out this one
		props.TransitionDuration = CUT === type ? AT_ONCE : duration;
		props.sound = type ? now.sound : null;
	});
	Daftar["setTransitionTime"] = (api, duration) => change(api, (props) => { props.TransitionDuration = duration; });
	/** When the next slide comes. @param {number|null} after  ms, or null: not by itself */
	Daftar["setTransitionEnd"] = (api, onTap, after) => change(api, function (props) {
		props.SlideAdvanceOnMouseClick = onTap;
		props.SlideAdvanceAfter = null !== after;
		if (null !== after)
			props.SlideAdvanceDuration = after;
	});

	/**
	 * A slide without a transition gets one that shows nothing: a sound cannot be alone.
	 * @param {string|null} sound  "end": the one before stops. Else once/ or loop/, its name as in an address, and its name among the media, like "once/bell.wav/transition-1.wav"
	 */
	Daftar["setTransitionSound"] = (api, sound) => change(api, function (props, now) {
		if (sound && isNone(now))
			props.parseXmlParameters(CUT, [], []);
		props.sound = sound;
	});
	/** Keeps a sound with the file. @returns {string} its name among the media */
	Daftar["addTransitionSound"] = function (sound, ending) {
		const media = Daftar["getMedia"]();
		let number = 1;
		while (Object.keys(media).some((name) => name.startsWith("transition-" + number + ".")))
			number++;
		const name = "transition-" + number + "." + ending;
		media[name] = sound;
		return name;
	};

	/** In the show. @param {(sound: string) => void} fn  gets it when its slide begins to come, and not on the way back */
	Daftar["onTransitionSound"] = function (api, fn) {
		const show = api.WordControl.DemonstrationManager, start = show.StartTransition;
		show.StartTransition = function (transition, isFirst, isBackward) {
			if (transition.sound && !isBackward)
				fn(transition.sound);
			return start.apply(this, arguments);
		};
	};
})();
