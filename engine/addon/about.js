// What a file says of itself, for the menu "file". Compiled together with the engine.
(function () {
	const Daftar = window["Daftar"];

	/** Where the engine keeps it: with the workbook or with the document. A new file has none. */
	const holderOf = (api) => api.wbModel || api.WordControl.m_oLogicDocument;

	const NAMES = ["title", "subject", "author", "keywords", "category", "status", "words"];
	const GET = {"title": "asc_getTitle", "subject": "asc_getSubject", "author": "asc_getCreator", "keywords": "asc_getKeywords", "category": "asc_getCategory", "status": "asc_getContentStatus", "words": "asc_getDescription"};
	const PUT = {"title": "asc_putTitle", "subject": "asc_putSubject", "author": "asc_putCreator", "keywords": "asc_putKeywords", "category": "asc_putCategory", "status": "asc_putContentStatus", "words": "asc_putDescription", "by": "asc_putLastModifiedBy"};

	// The engine writes who saves it now. Not when the person has taken that name out.
	const write = AscCommon.CCore.prototype.toStream;
	AscCommon.CCore.prototype.toStream = function (stream, api) {
		write.call(this, stream, this.lastModifiedBy === "" ? null : api);
	};

	/** @returns {{title: string, …, words: string, by: string, saves: string, created: number|null, changed: number|null}} by: who saved it last. saves: how often it was saved */
	Daftar["about"] = function (api) {
		const its = holderOf(api).Core || new AscCommon.CCore();
		const time = (date) => (date ? date.getTime() : null);
		const about = {"by": its.lastModifiedBy || "", "saves": its.revision || "", "created": time(its.created), "changed": time(its.modified)};
		for (const name of NAMES)
			about[name] = its[GET[name]]() || "";
		return about;
	};

	/** @param {Record<string, string>} texts  some of those that about() gives. by: only "" */
	Daftar["setAbout"] = function (api, texts) {
		const holder = holderOf(api);
		holder.Core = holder.Core || new AscCommon.CCore();
		const its = holder.Core.copy();
		for (const name of Object.keys(texts))
			its[PUT[name]](texts[name]);
		api.asc_setCoreProps(its);
	};
})();
