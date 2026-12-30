// Comments on slides, as the menus need them: those of all slides, one after the other. Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;

	/** [{comment, slide}] in the order of the slides. The engine can keep some for the whole file; those come first and have no slide. */
	function every(api) {
		const {comments: ofFile, Slides: slides} = presentationOf(api);
		return [...ofFile.comments.map((comment) => ({comment: comment, slide: null})), ...slides.flatMap((slide) => slide.slideComments.comments.map((comment) => ({comment: comment, slide: slide})))];
	}
	/** Milliseconds since 1970, see review.js. */
	function timeOf(data) {
		const time = Number(data.m_sOOTime), clock = Number(data.m_sTime);
		return time || (clock ? clock + new Date(clock).getTimezoneOffset() * 60000 : null);
	}
	const said = (data) => ({"by": data.m_sUserName, "time": timeOf(data), "text": data.m_sText});

	/** See review.js, which has the same for documents. about: the title of the slide. */
	Daftar["comments"] = (api) => every(api).map(function ({comment, slide}) {
		const data = comment.Data;
		return {"id": comment.Get_Id(), "about": slide ? Daftar["slideTitle"](slide) : "", "isDone": Boolean(data.m_bSolved), "said": [data, ...data.m_aReplies].map(said)};
	});

	/** How many there are before the open slide. */
	Daftar["commentsBefore"] = function (api) {
		const {CurPage: open, Slides: slides} = presentationOf(api);
		return every(api).filter(({slide}) => !slide || slides.indexOf(slide) < open).length;
	};

	function newData(api, text) {
		const data = new Asc["asc_CCommentDataSlide"](null), now = Date.now();
		data.asc_putText(text);
		data.asc_putTime(String(now - new Date(now).getTimezoneOffset() * 60000));
		data.asc_putOnlyOfficeTime(String(now));
		data.asc_putUserId(api.DocInfo.get_UserId());
		data.asc_putUserName(api.DocInfo.get_UserName());
		return data;
	}

	// The signs are smaller than a finger.
	const NEAR = 10; // px on each side
	const Sign = AscCommon.CComment.prototype, isHit = Sign.hit;
	Sign.hit = function (x, y) {
		const near = NEAR * g_dKoef_pix_to_mm * 100 / editor.WordControl.m_nZoomValue, sides = [0, -near, near];
		return sides.some((across) => sides.some((down) => isHit.call(this, x + across, y + down)));
	};

	let isOurs = false; // the engine tells of a comment also when the app has asked for it
	const quietly = function (act) {
		isOurs = true;
		try {
			return act();
		} finally {
			isOurs = false;
		}
	};
	/** tell(id): somebody has touched the sign of a comment on a slide. */
	Daftar["onComment"] = (api, tell) => api.asc_registerCallback("asc_onShowComment", function (ids) {
		if (!isOurs)
			tell(ids[0]);
	});

	/** On the open slide, beside what is chosen on it. */
	Daftar["addComment"] = (api, text) => quietly(() => api.asc_addComment(newData(api, text)));

	/** See review.js. */
	Daftar["changeComment"] = function (api, id, change) {
		const data = new Asc["asc_CCommentDataSlide"](every(api).find(({comment}) => id === comment.Get_Id()).comment.Data), answers = data.m_aReplies;
		const {"isDone": isDone, "answer": answer, "said": number, "text": text} = change;
		if (isDone !== undefined)
			data.asc_putSolved(isDone);
		if (answer)
			data.asc_addReply(newData(api, answer["text"]));
		if (number !== undefined) {
			if (text === null)
				answers.splice(number - 1, 1);
			else
				(number ? answers[number - 1] : data).asc_putText(text);
		}
		quietly(() => api.asc_changeComment(id, data));
	};

	/** Opens its slide. Its sign looks chosen there. */
	Daftar["goToComment"] = function (api, id) {
		const presentation = presentationOf(api), {slide} = every(api).find(({comment}) => id === comment.Get_Id()), place = presentation.Slides.indexOf(slide);
		every(api).forEach(({comment}) => { comment.selected = id === comment.Get_Id(); });
		if (place >= 0 && place !== presentation.CurPage)
			api.WordControl.GoToPage(place);
		presentation.RedrawCurSlide();
	};

	Daftar["removeComments"] = (api, ids) => Daftar["inOneStep"](presentationOf(api), function () {
		for (const {comment, slide} of every(api).filter(({comment}) => ids.includes(comment.Get_Id())))
			(slide ? slide.slideComments : presentationOf(api).comments).removeComment(comment.Get_Id(), true);
	});
})();
