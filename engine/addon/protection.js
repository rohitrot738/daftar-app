// What may be done with a document, and the parts that stay open for everybody, as the menu "review" needs them. Compiled
// together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;
	const WAYS = Asc.c_oAscEDocProtect, LIMITS = Asc.c_oAscRestrictionType;
	const KINDS = new Map([[WAYS.ReadOnly, "readOnly"], [WAYS.Comments, "comments"], [WAYS.TrackedChanges, "tracking"], [WAYS.Forms, "forms"]]);
	const LIMIT = new Map([["readOnly", LIMITS.View], ["comments", LIMITS.OnlyComments], ["forms", LIMITS.OnlyForms]]);

	// ---- who may do what ----

	/** The settings in the file. They can be there without being in force. */
	const settingsOf = (document) => document.Settings.DocumentProtection;
	function kindOf(document) {
		const settings = settingsOf(document);
		return settings && settings.enforcement ? KINDS.get(settings.edit) ?? null : null;
	}

	// The engine leaves out what it does not write itself, and with that keeps the name of an algorithm that is not used any more.
	AscCommonWord.CDocProtect.prototype.setFromInterface = function (settings) {
		settings.copyTo(this);
	};

	/** @returns {{kind: "readOnly"|"comments"|"tracking"|"forms"|null, hasPassword: boolean}} */
	Daftar["protection"] = function (api) {
		const settings = settingsOf(documentOf(api)), kind = kindOf(documentOf(api));
		return {"kind": kind, "hasPassword": Boolean(kind && settings.hashValue)};
	};

	let isReading = false;
	Daftar["isReading"] = () => isReading;
	/** For the person who wants to touch the text without changing it. Nothing of that is in the file. */
	Daftar["setReading"] = function (api, value) {
		isReading = value;
		Daftar["obeyProtection"](api);
	};

	/** The engine only keeps the settings. What they forbid has to be told to it, also after "undo". */
	Daftar["obeyProtection"] = function (api) {
		const kind = kindOf(documentOf(api)), limit = isReading || Daftar["isMailShown"]() ? LIMITS.View : LIMIT.get(kind) ?? LIMITS.None;
		if (api.restrictions !== limit)
			api.asc_setRestriction(limit);
		if (kind === "tracking" && !api.asc_IsTrackRevisions())
			api.asc_SetLocalTrackRevisions(true); // Word does that, whatever else the file says
	};

	const SHA_512 = AscCommon.c_oSerCryptAlgorithmSid.SHA_512;

	/** Word takes one byte of each letter. The engine does so only with Latin ones. */
	function digitsOf(password) {
		const {Utf8: letters} = AscCommon, encode = letters.encode;
		letters.encode = (text) => Array.from({length: text.length}, (_, i) => text.charCodeAt(i) & 0xFF || text.charCodeAt(i) >> 8);
		try {
			return AscCommon.prepareWordPassword(password);
		} finally {
			letters.encode = encode;
		}
	}
	/** @returns {Promise<string[]>} the hash as Word makes it, and as the engine and other programs do */
	const hashesOf = (password, salt, count, algorithm) => new Promise(function (resolve) {
		const ways = [digitsOf(password), AscCommon.prepareWordPassword(password), password];
		AscCommon.calculateProtectHash(ways.map((way) => ({password: way, salt: salt, spinCount: count, alg: algorithm})), resolve);
	});
	const plain = (text) => (text ?? "").replace(/\s/g, "");

	/**
	 * Puts the file under a protection, or takes that away.
	 * @param {"readOnly"|"comments"|"tracking"|"forms"|null} kind
	 * @param {string} [password]  the new one, or to take it away the one it has
	 * @returns {Promise<boolean>} false: that is not its password
	 */
	Daftar["protect"] = async function (api, kind, password) {
		const document = documentOf(api), now = settingsOf(document);
		if (!kind && now.hashValue) {
			const hashes = await hashesOf(password, plain(now.saltValue), now.spinCount, now.getAlgorithmNameForCheck());
			if (!hashes.includes(plain(now.hashValue)))
				return false;
		}
		const next = new Asc.DocProtect();
		next.formatting = now ? now.formatting : null;
		next.edit = [...KINDS.keys()].find((way) => KINDS.get(way) === kind) ?? WAYS.None;
		next.enforcement = kind !== null;
		if (kind && password) {
			const {saltValue: salt, spinCount: count} = AscCommon.generateHashParams();
			next.saltValue = salt;
			next.spinCount = count;
			next.cryptAlgorithmSid = SHA_512;
			next.cryptAlgorithmClass = 1; // "hash"
			next.cryptAlgorithmType = 1; // "typeAny"
			next.cryptProviderType = 1; // "rsaAES"
			[next.hashValue] = await hashesOf(password, salt, count, AscCommon.fromModelCryptAlgorithmSid(SHA_512));
		}
		if (!now)
			document.Settings.DocumentProtection = AscFormat.ExecuteNoHistory(() => new AscCommonWord.CDocProtect(), this, []);
		Daftar["inOneStep"](document, function () {
			if (kind === "tracking" && !document.IsTrackRevisions())
				document.SetGlobalTrackRevisions(true);
			document.SetProtection(next);
		});
		document.UpdateInterface();
		api.asc_OnProtectionUpdate();
		return true;
	};

	// ---- the parts that stay open ----

	Daftar["canType"] = (api) => api.canEnterText();

	/** All of them in the order of the text: [the mark at the start, the mark at the end]. */
	function openParts(document) {
		const manager = document.PermRangesManager;
		manager.updateMarks();
		const parts = Object.keys(manager.ranges).filter((id) => manager._isValidRange(id)).map((id) => [manager.getStartMark(id), manager.getEndMark(id)]);
		const place = ([start]) => start.getPositionInDocument();
		return parts.sort((one, other) => AscWord.CompareDocumentPositions(place(one), place(other)));
	}
	const topOf = (mark) => mark.getParagraph().GetTopDocumentContent();
	/** The ends of what is chosen, or the caret twice. */
	const endsOf = (document) => (document.IsSelectionUse() ? [document.GetContentPosition(true, true), document.GetContentPosition(true, false)] : [document.GetContentPosition(false), document.GetContentPosition(false)]);

	/** Those with something of what is chosen in them. A part that only touches it is not one of them. */
	function chosenParts(document) {
		const [from, to] = endsOf(document);
		return openParts(document).filter(function ([start, end]) {
			if (AscWord.CompareDocumentPositions(end.getPositionInDocument(), from) <= 0 || AscWord.CompareDocumentPositions(start.getPositionInDocument(), to) >= 0)
				return false;
			return true;
		});
	}

	Daftar["countOpenParts"] = (api) => openParts(documentOf(api)).length;
	Daftar["isOpenPart"] = (api) => chosenParts(documentOf(api)).length > 0;

	/** Everybody may change what is chosen, also when the file is protected; or not any more. */
	Daftar["openPart"] = function (api, isOpen) {
		const document = documentOf(api), manager = document.PermRangesManager;
		if (document.Document_Is_SelectionLocked(AscCommon.changestype_Paragraph_Content))
			return;
		const paragraphs = document.GetCurrentParagraph(false, true), {everyone: everybody} = Asc.ST_EdGrp;
		Daftar["inOneStep"](document, function () {
			if (!isOpen) {
				chosenParts(document).forEach(([start]) => manager.removeRange(start.getRangeId()));
				return;
			}
			let id = Math.max(0, ...openParts(document).map(([start]) => Number(start.getRangeId()) || 0));
			const isForward = document.GetSelectDirection() >= 0, isCells = Boolean(chosenTable(document)); // in those all of a paragraph is chosen
			for (const [first, last] of stretchesOf(document, paragraphs)) {
				id += 1;
				const start = new AscWord.ParagraphPermStart(id, undefined, undefined, undefined, undefined, everybody), end = new AscWord.ParagraphPermEnd(id);
				last.IsSelectionUse() && !isCells ? last.AddBookmarkChar(end, true, !isForward) : last.Add_ToContent(last.Content.length - 1, end);
				first.IsSelectionUse() && !isCells ? first.AddBookmarkChar(start, true, isForward) : first.Add_ToContent(0, start);
			}
			document.Recalculate();
		});
		document.UpdateInterface();
	};
	const chosenTable = (document) => document.GetCurrentTablesStack().find((table) => table.IsCellSelection());
	/** Chosen text is one stretch. Each of the chosen cells is one of its own. */
	function stretchesOf(document, paragraphs) {
		if (!chosenTable(document))
			return [[paragraphs[0], paragraphs.at(-1)]];
		const cells = new Map();
		for (const paragraph of paragraphs)
			cells.set(paragraph.GetParent(), [...(cells.get(paragraph.GetParent()) ?? []), paragraph]);
		return [...cells.values()].map((inside) => [inside[0], inside.at(-1)]);
	}

	/** Chooses the one at the caret or the next one after it, or the next one after what is chosen. After the last one comes the first. */
	Daftar["goToOpenPart"] = function (api) {
		const document = documentOf(api), parts = openParts(document), [from] = endsOf(document), isChosen = document.IsSelectionUse();
		const isAfter = (mark) => AscWord.CompareDocumentPositions(mark.getPositionInDocument(), from) > 0;
		const [start, end] = parts.find(([first, last]) => isAfter(isChosen ? first : last)) ?? parts[0];
		start.getParagraph().Document_SetThisElementCurrent(false);
		topOf(start).SetSelectionByContentPositions(start.getPositionInDocument(), end.getPositionInDocument());
		document.UpdateSelection();
		document.UpdateInterface(true);
	};
})();
