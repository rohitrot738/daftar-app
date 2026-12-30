// Puts paragraphs in order: those that are chosen, or the whole list at the caret. For the menu "home", compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;

	/** The paragraphs around one that belong to the same list. */
	function listAround(paragraph) {
		const number = (other) => { const its = other && other.IsParagraph() && other.GetNumPr(); return its ? its.NumId : null; };
		const id = number(paragraph), all = [paragraph];
		if (null === id)
			return all;
		for (let before = paragraph.Get_DocumentPrev(); id === number(before); before = before.Get_DocumentPrev())
			all.unshift(before);
		for (let after = paragraph.Get_DocumentNext(); id === number(after); after = after.Get_DocumentNext())
			all.push(after);
		return all;
	}

	/** None if they don't follow each other in one text, or if a section ends in them. */
	function toOrder(api) {
		const document = documentOf(api), current = document.GetCurrentParagraph();
		if (!current)
			return [];
		const chosen = document.IsSelectionUse() ? document.GetSelectedParagraphs() : [], all = chosen.length > 1 ? chosen : listAround(chosen[0] || current);
		const content = all[0].GetParent(), first = all[0].GetIndex();
		return all.every((one, i) => one.GetParent() === content && one.GetIndex() === first + i && !one.Get_SectionPr()) ? all : [];
	}

	/** @returns {string[]} */
	Daftar["paragraphTexts"] = (api) => toOrder(api).map(Daftar["textOfParagraph"]);

	/** @param {number[]} order  the places that they have now */
	Daftar["orderParagraphs"] = function (api, order) {
		const document = documentOf(api), all = toOrder(api);
		if (!all.length)
			return;
		const content = all[0].GetParent(), first = all[0].GetIndex(), isChosen = document.IsSelectionUse(), current = document.GetCurrentParagraph();
		document.StartAction(AscDFH.historydescription_Document_PasteHotKey);
		order.forEach(function (place, i) {
			if (all[place].GetIndex() === first + i)
				return;
			content.RemoveFromContent(all[place].GetIndex(), 1, false);
			content.AddToContent(first + i, all[place], false);
		});
		if (isChosen) {
			all.forEach((one) => one.SelectAll(1));
			Object.assign(content.Selection, {Use: true, Start: false, Flag: selectionflag_Common, StartPos: first, EndPos: first + all.length - 1});
		}
		content.CurPos.ContentPos = isChosen ? first + all.length - 1 : current.GetIndex();
		document.Recalculate();
		document.UpdateInterface();
		document.UpdateSelection();
		document.FinalizeAction();
	};
})();
