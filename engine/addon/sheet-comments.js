// Comments on cells, as the menu "review" needs them: those of all sheets, one after the other. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"], {History, parserHelp} = AscCommon;

	const nameOf = (comment) => new Asc.Range(comment.nCol, comment.nRow, comment.nCol, comment.nRow).getName();
	const isBefore = (comment, row, column) => comment.nRow - row || comment.nCol - column;
	/** [{comment, sheet}] in the order of the sheets and of their rows. The engine can keep some for the whole file; those come first and have no sheet. */
	function every(api) {
		const {aComments: ofFile, aWorksheets: sheets} = api.wbModel;
		return [...ofFile.filter(Boolean).map((comment) => ({comment: comment, sheet: null})), ...sheets.flatMap((sheet) => sheet.aComments.filter(Boolean)
			.sort((one, other) => isBefore(one, other.nRow, other.nCol)).map((comment) => ({comment: comment, sheet: sheet})))];
	}
	const find = (api, id) => every(api).find(({comment}) => comment.nId === id);
	const keeperOf = (api, sheet) => (sheet ? api.wb.getWorksheetById(sheet.getId()) : api.wb).cellCommentator;
	const said = (comment) => ({"by": comment.sUserName, "time": Number(comment.sOOTime) || Number(comment.sTime) || null, "text": comment.sText});

	Daftar["comments"] = function (api) {
		const open = api.wbModel.getActiveWs();
		return every(api).map(function ({comment, sheet}) {
			let about = "";
			if (sheet) {
				const cell = nameOf(comment), text = sheet.getCell3(comment.nRow, comment.nCol).getValueWithFormat().trim();
				about = (sheet === open ? cell : parserHelp.get3DRef(sheet.getName(), cell)) + (text ? ": " + text : "");
			}
			return {"id": comment.nId, "about": about, "isDone": Boolean(comment.bSolved), "said": [comment, ...comment.aReplies].map(said)};
		});
	};

	/** The one of the chosen cell, or null. */
	Daftar["commentHere"] = function (api) {
		const sheet = api.wbModel.getActiveWs(), {row, col} = sheet.selectionRange.activeCell, joined = sheet.getMergedByCell(row, col) || new Asc.Range(col, row, col, row);
		const here = sheet.aComments.find((comment) => comment && joined.contains(comment.nCol, comment.nRow));
		return here ? here.nId : null;
	};
	/** How many stand before the chosen cell. */
	Daftar["commentsBefore"] = function (api) {
		const open = api.wbModel.getActiveWs(), {row, col} = open.selectionRange.activeCell;
		return every(api).filter(({comment, sheet}) => !sheet || sheet.getIndex() < open.getIndex() || (sheet === open && isBefore(comment, row, col) < 0)).length;
	};
	Daftar["goToComment"] = function (api, id) {
		const {comment, sheet} = find(api, id);
		if (sheet && !sheet.getHidden())
			api.asc_findCell(parserHelp.get3DRef(sheet.getName(), nameOf(comment)));
	};

	function newData(api, text, short) {
		const data = new Asc.asc_CCommentData(null), now = Date.now();
		data.asc_putText(text);
		data.asc_putTime(String(now - new Date(now).getTimezoneOffset() * 60000));
		data.asc_putOnlyOfficeTime(String(now));
		data.asc_putUserId(api.DocInfo.get_UserId());
		data.asc_putUserName(api.DocInfo.get_UserName());
		data.asc_putDocumentFlag(false);
		return data;
	}
	Daftar["addComment"] = (api, text, short) => api.asc_addComment(newData(api, text, short));

	/** See review.js, which has the same for documents. */
	Daftar["changeComment"] = function (api, id, change) {
		const {comment, sheet} = find(api, id), data = comment.clone(), {"isDone": isDone, "answer": answer, "said": number, "text": text} = change;
		if (isDone !== undefined)
			data.asc_putSolved(isDone);
		if (answer)
			data.asc_addReply(newData(api, answer["text"], answer["short"]));
		if (number !== undefined) {
			if (text === null)
				data.aReplies.splice(number - 1, 1);
			else
				(number ? data.aReplies[number - 1] : data).asc_putText(text);
		}
		keeperOf(api, sheet).changeComment(id, data);
	};

	function inOneStep(act) {
		History.Create_NewPoint();
		History.StartTransaction();
		try {
			act();
		} finally {
			History.EndTransaction();
		}
	}
	Daftar["removeComments"] = (api, ids) => inOneStep(function () {
		for (const id of ids)
			keeperOf(api, find(api, id).sheet).removeComment(id);
	});
	Daftar["finishComments"] = (api, ids) => inOneStep(function () {
		for (const id of ids)
			Daftar["changeComment"](api, id, {"isDone": true});
	});
})();
