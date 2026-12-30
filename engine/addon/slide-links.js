// Links in a presentation. The engine kept a link to a slide as the number that the slide had, so that it led to another
// one as soon as slides came, went or moved. Here each slide has a number for good, by which links know it. The engine also
// dropped the links that it does not know: to a macro, a program, a show of some of the slides, a sound. Those stay as the
// file had them. Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const TO_SLIDE = "ppaction://hlinksldjump", GONE = "ppaction://noaction", LINK = /^ppaction:\/\/hlinksldjumpslide(\d+)$/, COPIED = /^slide(\d+)\.xml#(.*)$/;
	const PLACE = /^ppaction:\/\/hlinksldjump\?slide=(\d+)$/; // web/js/converter/prepare.js writes it
	const KNOWN = /^$|^ppaction:\/\/(hlinkshowjump\?jump=(first|last|next|previous)slide|hlinkfile)$/; // what the engine reads well
	const BETWEEN = "|"; // an action and its address, which are one text here. No address has this sign in it

	// ---- the number of a slide ----

	let isFile = false, next = 0; // is a file being read or written, or something copied?
	let session = ""; // says of what was copied that it comes from this file as it is open now
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;
	function numberOf(slide) {
		if (undefined === slide.linkNumber)
			slide.linkNumber = next++;
		return slide.linkNumber;
	}
	const placeOf = (number) => presentationOf(Asc.editor).Slides.findIndex((slide) => number === slide.linkNumber);
	/** The number of the slide in a link, or null for another link. */
	const numberIn = (link) => LINK.test(link) ? Number(LINK.exec(link)[1]) : null;

	const Api = Asc.asc_docs_api.prototype, openFile = Api.OpenDocumentFromBin;
	Api.OpenDocumentFromBin = function () {
		isFile = true;
		try {
			openFile.apply(this, arguments);
		} finally {
			isFile = false;
		}
		const {Slides} = presentationOf(this);
		Slides.forEach((slide, i) => { slide.linkNumber = i; });
		next = Slides.length;
		session = String(Math.random()).slice(2);
	};

	/** A link to the slide at this place. */
	Daftar["linkToSlide"] = (api, index) => `${TO_SLIDE}slide${numberOf(presentationOf(api).Slides[index])}`;
	/** The place of the slide to which a link leads now, -1 when it is gone, undefined for another link. */
	Daftar["slideOfLink"] = (api, link) => {
		const number = numberIn(link);
		return null === number ? undefined : placeOf(number);
	};

	// ---- to follow a link ----

	const follow = Api.sync_HyperlinkClickCallback;
	Api["sync_HyperlinkClickCallback"] = Api.sync_HyperlinkClickCallback = function (link) {
		const number = numberIn(link);
		if (null === number)
			follow.call(this, link);
		else if (placeOf(number) >= 0)
			follow.call(this, `${TO_SLIDE}slide${placeOf(number)}`);
	};

	// ---- the reader and the writer ----

	/** The one text for a link of a file or of something copied, or null when it leads nowhere. */
	function textOf({action, id}) {
		const place = PLACE.exec(action), copied = COPIED.exec(id || "");
		if (place)
			return isFile ? `${TO_SLIDE}slide${place[1]}` : null;
		if (TO_SLIDE === action)
			return copied && session === copied[2] ? `${TO_SLIDE}slide${copied[1]}` : null;
		return action + (id ? BETWEEN + id : "");
	}
	function teachReader(reader) {
		const correct = reader.CorrectHyperlink;
		reader.CorrectHyperlink = function (link) {
			if (KNOWN.test(link.action || ""))
				correct.apply(this, arguments);
			else
				link.id = textOf(link);
		};
	}

	/** {action, address} for a link that the engine would write wrong. */
	function partsOf(link) {
		const number = numberIn(link);
		if (null !== number) {
			const place = placeOf(number);
			if (!isFile)
				return {action: TO_SLIDE, address: `slide${number}.xml#${session}`};
			return place < 0 ? {action: GONE, address: ""} : {action: TO_SLIDE, address: `slide${place + 1}.xml`};
		}
		if (0 !== String(link).indexOf("ppaction://") || KNOWN.test(link) || 0 === link.indexOf("ppaction://hlinkfile"))
			return null;
		const at = link.indexOf(BETWEEN);
		return at < 0 ? {action: link, address: ""} : {action: link.slice(0, at), address: link.slice(at + 1)};
	}
	function teachWriter(writer) {
		const writeInText = writer.WriteHyperlink, writeOnDrawing = writer.Write_Hyperlink2;
		writer.WriteHyperlink = function (link) {
			const parts = partsOf(link.Value);
			link.tooltip = link.tooltip || null;
			if (!parts)
				return writeInText.apply(this, arguments);
			writer.WriteUChar(AscCommon.g_nodeAttributeStart);
			writer._WriteString1(0, parts.address);
			writer._WriteString2(2, parts.action);
			writer._WriteString2(4, link.tooltip);
			writer.WriteUChar(AscCommon.g_nodeAttributeEnd);
		};
		writer.Write_Hyperlink2 = function (link) {
			const parts = partsOf(link.id);
			if (!parts)
				return writeOnDrawing.apply(this, arguments);
			const {id, action} = link;
			link.id = parts.address;
			link.action = parts.action;
			try {
				writeOnDrawing.apply(this, arguments);
			} finally {
				link.id = id;
				link.action = action;
			}
		};
		const writeFile = writer.WriteDocument2;
		writer.WriteDocument2 = function () {
			isFile = true;
			try {
				return writeFile.apply(this, arguments);
			} finally {
				isFile = false;
			}
		};
	}
	const Writer = AscCommon.CBinaryFileWriter;
	AscCommon.CBinaryFileWriter = function () {
		Writer.call(this);
		teachWriter(this);
	};
	AscCommon.CBinaryFileWriter.prototype = Writer.prototype;
	teachWriter(AscCommon.pptx_content_writer.BinaryFileWriter);
	const Reader = AscCommon.BinaryPPTYLoader;
	AscCommon.BinaryPPTYLoader = function () {
		Reader.call(this);
		teachReader(this);
	};
	AscCommon.BinaryPPTYLoader.prototype = Reader.prototype;
	teachReader(AscCommon.pptx_content_loader.Reader);
})();
