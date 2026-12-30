// What the menu "layout" needs and the engine keeps to itself. Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];

	let isInOneStep = false;
	/** Runs an action that consists of others. It is one step to undo. */
	Daftar["inOneStep"] = function (document, action) {
		if (isInOneStep)
			return action(); // it is a part of such an action itself
		document.StartAction(AscDFH.historydescription_Document_SetSectionProps);
		document.IsMultiplePointAction = () => false;
		isInOneStep = true;
		try {
			action();
		} finally {
			isInOneStep = false;
			delete document.IsMultiplePointAction;
			document.FinalizeAction();
		}
	};

	/** Does with the pages of every section what the engine does with those at the caret. */
	Daftar["forAllPages"] = function (api, action) {
		const document = api.WordControl.m_oLogicDocument, sections = document.SectionsInfo;
		Daftar["inOneStep"](document, function () {
			try {
				document.IsSelectionUse = () => false; // else the chosen text would get columns of its own
				for (let i = 0; i < sections.GetSectionsCount(); ++i) {
					document.GetCurrentSectPr = () => sections.GetSectPrByIndex(i);
					action();
				}
			} finally {
				delete document.GetCurrentSectPr;
				delete document.IsSelectionUse;
			}
		});
	};

	// The engine asks the layout on the screen, and that of the phone view has no numbers.
	CDocument.prototype.GetLineNumbersProps = function () {
		const pages = this.GetCurrentSectPr();
		return pages && pages.HaveLineNumbers() ? pages.GetLineNumbers().Copy() : null;
	};

	/** A new line that begins below the pictures beside the text. */
	Daftar["addLineBelowPictures"] = function (api) {
		const document = api.WordControl.m_oLogicDocument;
		document.StartAction(AscDFH.historydescription_Document_AddPageBreak, null, AscWord.ACTION_FLAGS.UPDATEALL_RECALCULATE);
		document.AddToParagraph(new AscWord.CRunBreak(AscWord.break_Line, AscWord.break_Clear_All));
		document.FinalizeAction();
	};
})();
