// A document beside another one: what differs becomes recorded changes in it, or the changes of both come together.
// For the menu "review", compiled together with documents.
(function () {
	const Daftar = window["Daftar"];

	// Who has made the changes: the one who has saved the other file last, else the person here. The engine calls
	// everybody "Author" whose name is not in the file. The time is that of a clock, see changes.js.
	const comparison = AscCommonWord.CDocumentComparison.prototype, infoOf = comparison.getReviewInfo;
	comparison.getReviewInfo = function () {
		const info = infoOf.call(this), {Core: core} = this.revisedDocument;
		if (!core || !core.lastModifiedBy)
			info.UserName = this.api.DocInfo.get_UserName();
		info.DateTime -= new Date(info.DateTime).getTimezoneOffset() * 60000;
		return info;
	};

	/** @returns {{document: object, hasChanges: boolean}|null} */
	function read(api, bytes, addresses, isCombining) {
		const document = api.WordControl.m_oLogicDocument, isTracking = document.GetLocalTrackRevisions(), limit = api.restrictions;
		document.SetTrackRevisions(false);
		api.insertDocumentUrlsData = {imageMap: addresses, documents: [], convertCallback: function () {}, endCallback: function () {}};
		try {
			return AscFormat.ExecuteNoHistory(function () {
				const other = new AscWord.CDocument(api.WordControl.m_oDrawingDocument, false);
				const reader = new AscCommonWord.BinaryFileReader(other, {disableRevisions: !isCombining, noSendComments: true, noGenerateSmartArts: true});
				AscCommon.pptx_content_loader.Start_UseFullUrl(api.insertDocumentUrlsData);
				return reader.Read(bytes) ? {document: other, hasChanges: Boolean(reader.oReadResult && reader.oReadResult.hasRevisions)} : null;
			}, this, []);
		} finally {
			api.insertDocumentUrlsData = null;
			document.SetTrackRevisions(isTracking);
			api.asc_setRestriction(limit); // the engine applies the protection of the other file to this one
		}
	}

	/**
	 * @param {Uint8Array} bytes, {Object<string, Blob>} media  of the other file, as the engine takes them
	 * @param {Object<string, boolean>} what  what is compared, see the options of the engine
	 * @param {boolean} isCombining  keep the changes that are recorded in both
	 * @param {function(): Promise<boolean>} mayAccept  asked when recorded changes would be accepted before the comparison
	 * @returns {Promise<boolean>} false: the person did not want that
	 */
	Daftar["compare"] = async function (api, bytes, media, what, isCombining, mayAccept) {
		const document = api.WordControl.m_oLogicDocument, loader = AscCommon.pptx_content_loader;
		const addresses = {};
		for (const [name, blob] of Object.entries(media))
			addresses[`media/${name}`] = window.URL.createObjectURL(blob);
		Daftar["keepFilesOf"](media, addresses);
		try {
			const other = read(api, bytes, addresses, isCombining);
			if (!other)
				throw new Error("the engine can't read the other file");
			document.TrackRevisionsManager.ContinueTrackRevisions(true);
			if (!isCombining && (other.hasChanges || document.TrackRevisionsManager.Have_Changes()) && !await mayAccept()) {
				loader.End_UseFullUrl();
				return false;
			}
			const options = new AscCommonWord.ComparisonOptions();
			options.putComments(what["comments"]);
			options.putFormatting(what["formatting"]);
			options.putCaseChanges(what["caseChanges"]);
			options.putWhiteSpace(what["whiteSpace"]);
			options.putTables(what["tables"]);
			options.putHeadersAndFooters(what["headersAndFooters"]);
			options.putFootNotes(what["footNotes"]);
			options.putTextBoxes(what["textBoxes"]);
			options.putWords(!what["letters"]);
			await run(api, document, other.document, options, isCombining);
			return true;
		} finally {
			Object.values(addresses).forEach((address) => window.URL.revokeObjectURL(address));
		}
	};

	/** The engine brings the pictures, and goes on then. A fault that comes only there would be lost. */
	function run(api, document, other, options, isCombining) {
		const send = AscCommon.sendImgUrls;
		let sent = null;
		AscCommon.sendImgUrls = function (...values) { return sent = send.apply(this, values); };
		api.sync_StartAction(Asc.c_oAscAsyncActionType.BlockInteraction, Asc.c_oAscAsyncAction.SlowOperation);
		try {
			return new Promise(function (resolve, reject) {
				if (isCombining) {
					const merge = new AscCommonWord.CDocumentMerge(document, other, options), finish = merge.applyLastMergeCallback;
					merge.applyLastMergeCallback = function () {
						finish.call(this);
						resolve();
					};
					merge.merge();
				} else {
					new AscCommonWord.CDocumentComparison(document, other, options).compare(resolve);
				}
				sent.catch(reject);
			});
		} finally {
			AscCommon.sendImgUrls = send;
		}
	}
})();
