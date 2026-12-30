// Comments, as the menu "review" needs them. The engine tells of them in events that a finger does not cause, so here
// they can be asked for. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;

	// Where a comment is, its colour takes the place of a marker's. On paper there is only the marker.
	const highlights = AscWord.ParagraphHighlightDrawState.prototype, begin = highlights.init;
	highlights.init = function (paragraph, graphics) {
		begin.apply(this, arguments);
		if (graphics.isPdf())
			this.DrawComments = false;
	};

	/** Milliseconds since 1970. The engine keeps them as text, and older files know the time only by the clock of the writer. */
	function timeOf(data) {
		const time = Number(data.m_sOOTime), clock = Number(data.m_sTime);
		return time || (clock ? clock + new Date(clock).getTimezoneOffset() * 60000 : null);
	}
	const said = (data) => ({ "by": data.m_sUserName, "time": timeOf(data), "text": data.m_sText });

	/** In the order of the text. The first one that is said is the comment itself, the others are answers. */
	Daftar["comments"] = function (api) {
		const place = (comment) => comment.GetPosition() < 0 ? Infinity : comment.GetPosition();
		return Object.values(documentOf(api).Comments.GetAllComments())
			.sort((a, b) => place(a) - place(b) || 0)
			.map((comment) => {
				const data = comment.GetData();
				return { "id": comment.GetId(), "about": (data.m_sQuoteText || "").trim(), "isDone": data.m_bSolved, "said": [data, ...data.m_aReplies].map(said) };
			});
	};

	/** The one at the caret or at what is chosen, or null. */
	Daftar["commentHere"] = (api) => documentOf(api).GetAllComments(false, true).at(-1) ?? null;

	/** How many comments begin before the caret. */
	Daftar["commentsBefore"] = function (api) {
		const document = documentOf(api), caret = document.GetContentPosition(document.IsSelectionUse(), false);
		return Object.values(document.Comments.GetAllComments()).filter((comment) => {
			const start = comment.GetDocumentPosition();
			return start && AscWord.CompareDocumentPositions(start, caret) < 0;
		}).length;
	};

	/** @param {string} short  the first letters of the writer */
	function newData(api, text, short) {
		const data = new Asc["asc_CCommentDataWord"](null), now = Date.now();
		data.asc_putText(text);
		data.asc_putTime(String(now - new Date(now).getTimezoneOffset() * 60000));
		data.asc_putOnlyOfficeTime(String(now));
		data.asc_putUserId(api.DocInfo.get_UserId());
		data.asc_putUserName(api.DocInfo.get_UserName());
		data.asc_putInitials(short);
		return data;
	}

	/** On what is chosen, or on the word at the caret. */
	Daftar["addComment"] = (api, text, short) => api.asc_addComment(newData(api, text, short));

	/**
	 * @param {object} change  isDone, or answer: {text, short}, or said: a number and text: its new words, or null to take that answer away
	 */
	Daftar["changeComment"] = function (api, id, change) {
		const data = new Asc["asc_CCommentDataWord"](documentOf(api).Comments.Get_ById(id).GetData()), answers = data.m_aReplies;
		const { "isDone": isDone, "answer": answer, "said": number, "text": text } = change;
		if (isDone !== undefined)
			data.asc_putSolved(isDone);
		if (answer)
			data.asc_addReply(newData(api, answer["text"], answer["short"]));
		if (number !== undefined) {
			if (text === null)
				answers.splice(number - 1, 1);
			else
				(number ? answers[number - 1] : data).asc_putText(text);
		}
		api.asc_changeComment(id, data);
	};
})();
