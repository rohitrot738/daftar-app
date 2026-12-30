// What web/js/editor/engine.js needs from inside the engine: a document from memory instead
// of a server, its bytes back, pictures without an upload, and the phone's clipboard.
// Compiled together with each editor (engine/build.sh). Names in quotes survive the
// compilation, so everything in window.Daftar must be written in quotes.
(function (window) {
	let document = null;
	let media = {}; // name → Blob, all pictures of the open document
	let buttons = null;

	// ---- document ----

	AscCommon.baseEditorsApi.prototype._openEmptyDocument = function () {
		this.asc_openDocumentFromBytes(document);
	};

	function setDocument(bytes, images) {
		document = bytes;
		media = {};
		for (let name in images)
			register(name, images[name]);
		// Loads the Hindi font with the document. Else the first Hindi letter would wait for
		// it, and the engine ignores the keyboard while it waits.
		AscFonts.FontPickerByCharacter.getFontsByString("अ");
	}

	// The engine hands over a buffer that is longer than the content and tells the length to "native".
	function getContent(write) {
		const before = window["native"];
		let length = 0, data;
		window["native"] = {"Save_End": function (header, size) { length = size; }};
		try {
			data = write();
		} finally {
			if (undefined === before)
				delete window["native"];
			else
				window["native"] = before;
		}
		return new Uint8Array(data.buffer || data, data.byteOffset || 0, length).slice();
	}

	function getDocument(api) {
		return getContent(function () { return api["asc_nativeGetFileData"](); });
	}

	// ---- pictures ----

	const EXTENSIONS = {"image/png": "png", "image/jpeg": "jpg", "image/gif": "gif", "image/bmp": "bmp", "image/webp": "webp", "image/svg+xml": "svg"};

	// A picture may stand for a file inside the file, see web/js/converter/embedded.js: image3.png for image3.bin.
	const FILE = "#file"; // after the address of the picture: the file, among what is copied
	const files = {}; // address → Blob, for pictures that come with their file from elsewhere
	const fileOf = (name) => name.replace(/(\.\w*)?$/, ".bin");

	function register(name, blob) {
		const url = window.URL.createObjectURL(blob);
		const urls = {};
		urls["media/" + name] = url;
		media[name] = blob;
		AscCommon.g_oDocumentUrls.addUrls(urls);
		return url;
	}

	// Every picture gets a number of its own: the engine takes added1.png for another version of added1.jpg.
	function add(blob) {
		const names = Object.keys(media), begin = window["Daftar"]["pictureName"] || "added";
		let number = 1;
		while (names.some(function (name) { return 0 === name.indexOf(begin + number + "."); }))
			number++;
		const name = begin + number + "." + (EXTENSIONS[blob.type] || "png");
		return {path: "media/" + name, url: register(name, blob)};
	}

	// Without a server the engine would look for the document's pictures next to the page.
	const addImageUrl = AscCommon.g_oDocumentUrls.addImageUrl;
	AscCommon.g_oDocumentUrls.addImageUrl = function (name, url) {
		if (!media[name])
			addImageUrl.call(this, name, url);
	};

	// Nothing comes from a folder with themes: without the name of one the engine finds every address in it.
	AscCommon.g_oDocumentUrls.getLocal = function (url) { return this.urlsReverse[url]; };

	// Some files have pictures without a name. A saved one needs a picture: web/js/converter/core.js has it.
	const getImageLocal = AscCommon.g_oDocumentUrls.getImageLocal;
	AscCommon.g_oDocumentUrls.getImageLocal = function (url) {
		return "" === url ? "image-1.png" : getImageLocal.call(this, url);
	};

	AscCommon.UploadImageFiles = function (files, documentId, documentUserId, jwt, shardKey, wopiSrc, userSessionId, callback) {
		callback(Asc.c_oAscError.ID.No, Array.prototype.map.call(files, function (file) { return add(file).url; }));
	};

	function read(address) {
		return window.fetch(address).then(function (response) { return response.blob(); });
	}

	// Every Office program knows these. Their first bytes tell what they are, whatever a web page says.
	const SIGNS = {"image/png": [0x89, 0x50, 0x4e, 0x47], "image/jpeg": [0xff, 0xd8, 0xff], "image/gif": [0x47, 0x49, 0x46, 0x38]};

	// A picture from outside. It is only one if it can be shown, and an unusual one becomes a PNG:
	// what the converter doesn't know would keep the whole document from being saved.
	// The answer is {blob, width, height}.
	function check(blob) {
		const url = window.URL.createObjectURL(blob);
		const picture = new window.Image();
		picture.src = url;
		const forget = function () { window.URL.revokeObjectURL(url); };
		const shown = picture["decode"]();
		shown.then(forget, forget);
		return Promise.all([blob.slice(0, 4)["arrayBuffer"](), shown]).then(function (results) {
			const start = new Uint8Array(results[0]);
			for (let type in SIGNS)
				if (SIGNS[type].every(function (byte, i) { return byte === start[i]; }))
					return new window.Blob([blob], {"type": type});
			const paper = new window["OffscreenCanvas"](picture.naturalWidth, picture.naturalHeight);
			paper["getContext"]("2d").drawImage(picture, 0, 0);
			return paper["convertToBlob"]({"type": "image/png"});
		}).then(function (usual) {
			return {blob: usual, width: picture.naturalWidth, height: picture.naturalHeight};
		});
	}

	// Pictures inside something that was copied in this app. For one that can't be had there is a
	// transparent dot: without any the file would be damaged.
	const NOTHING = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";
	let brought = {}; // address → Blob, what came with the last paste
	const added = {}; // address → the answer of add(), so that nothing is added twice
	AscCommon.sendImgUrls = function (api, images, callback) {
		return Promise.all(images.map(function (address) {
			const path = AscCommon.g_oDocumentUrls.getLocal(address);
			if (path)
				return {path: path, url: address};
			if (!added[address])
				added[address] = (brought[address] ? Promise.resolve(brought[address]) : read(address)).then(check)
					.then(function (checked) {
						const picture = add(checked.blob), file = brought[address + FILE] || files[address];
						if (file)
							register(fileOf(picture.path.slice("media/".length)), file);
						return picture;
					});
			return added[address].then(null, function () {
				delete added[address];
				return read(NOTHING).then(add);
			});
		})).then(callback);
	};

	// An embedded file stays with its object when somebody gives that another picture.
	const {setBlipFill} = AscFormat.CImageShape.prototype;
	AscFormat.CImageShape.prototype.setBlipFill = function (fill) {
		const pictures = [this.blipFill, fill].map(function (one) {
			const id = one && one.RasterImageId;
			return id ? (AscCommon.g_oDocumentUrls.getImageLocal(id) || id).replace(/^media\//, "") : "";
		});
		setBlipFill.apply(this, arguments);
		const file = AscDFH.historyitem_type_OleObject === this.getObjectType() && pictures[0] && media[fileOf(pictures[0])];
		if (file && pictures[1] && !media[fileOf(pictures[1])])
			register(fileOf(pictures[1]), file);
	};

	// ---- clipboard ----

	let asked = null; // address → Blob, while something is copied: the pictures in it
	const getImageUrl = AscCommon.g_oDocumentUrls.getImageUrl;
	AscCommon.g_oDocumentUrls.getImageUrl = function (name) {
		const url = getImageUrl.call(this, name);
		const own = url ? name : this.getImageLocal(name); // what was cut and pasted here goes by its address
		if (asked && media[own]) {
			asked[url || name] = media[own];
			if (media[fileOf(own)])
				asked[(url || name) + FILE] = media[fileOf(own)];
		}
		return url;
	};

	// The engine puts everything it knows about the content into the page, as the name of a class.
	const OWN = / class="(?:doc|ppt|xsl)Data;[^"]*"/;

	function copy(api, cut) {
		const formats = AscCommon.c_oAscClipboardDataFormat;
		const clipboard = AscCommon.g_clipboardBase;
		const pictures = asked = {};
		let text = "", html = "";
		clipboard.LastCopyBinary = null;
		clipboard.bCut = !!cut;
		api.asc_CheckCopy({pushData: function (format, value) {
			clipboard.lastCopyPush(format, value);
			if (formats.Text === format)
				text = (value || "").replace(/\r\n?/g, "\n"); // as other apps on a phone have it
			else if (formats.Html === format)
				html = value || "";
		}}, formats.Text | formats.Html | formats.Internal);
		if (cut)
			api.asc_SelectionCut();
		clipboard.bCut = false;
		asked = null;
		return text || html ? {"text": text, "html": html, "page": html.replace(OWN, ""), "pictures": pictures} : null;
	}

	// The engine takes a page without any style, class or link for plain text, bold words included.
	// And what a page says nothing about gets the browser's font instead of the one at the caret.
	function preparePage(api, html) {
		const page = new window.DOMParser().parseFromString(html, "text/html");
		const formatted = page.body.querySelector("b, strong, i, em, u, ins, s, strike, del, sub, sup, font, big, small, mark");
		if (formatted)
			formatted.classList.add("formatted");
		const textPr = api.wb ? null : api.WordControl.m_oLogicDocument.GetCalculatedTextPr();
		const font = textPr ? textPr.FontFamily && textPr.FontFamily.Name : api.getDefaultFontFamily();
		const size = textPr ? textPr.FontSize : api.getDefaultFontSize();
		const style = page.createElement("style");
		style.textContent = "body {" + (font ? "font-family: '" + font + "';" : "") + (size ? "font-size: " + size + "pt" : "") + "}";
		page.head.insertBefore(style, page.head.firstChild);
		const isOwn = OWN.test(html);
		if (isOwn) // then the pictures are in `brought`. Addresses of a page that is gone would only be asked for in vain
			Array.prototype.forEach.call(page.images, function (picture) {
				const address = picture.getAttribute("src") || "";
				if (0 === address.indexOf("blob:") && !AscCommon.g_oDocumentUrls.getLocal(address))
					picture.setAttribute("src", NOTHING);
			});
		return (isOwn ? Promise.resolve(0) : bringPictures(page)).then(function (missing) {
			return {html: page.documentElement.outerHTML, missing: missing};
		});
	}

	// The engine would take "100%" for 100 pixels, and make a square of a picture without a size.
	function giveSize(picture, width, height) {
		const pixels = function (side) {
			const size = [picture.getAttribute(side), picture.style[side]].filter(function (value) { return /^[\d.]+(px)?$/.test(value); })[0];
			return parseFloat(size) || 0;
		};
		const ownWidth = pixels("width"), ownHeight = pixels("height");
		picture.setAttribute("width", ownWidth || (ownHeight || height) * width / height);
		picture.setAttribute("height", ownHeight || (ownWidth || width) * height / width);
	}

	// The pictures of a web page come into the document. Those that are broken, or not in the page
	// but only on the web, leave it. The answer is how many.
	function bringPictures(page) {
		let missing = 0;
		return Promise.all(Array.prototype.map.call(page.images, function (picture) {
			const address = picture.getAttribute("src") || "";
			return (0 === address.indexOf("data:") ? read(address).then(check) : Promise.reject()).then(function (checked) {
				picture.setAttribute("src", add(checked.blob).url);
				giveSize(picture, checked.width, checked.height);
			}, function () {
				missing++;
				picture.parentNode.removeChild(picture);
			});
		})).then(function () { return missing; });
	}

	// Hindi has its own switches for bold and italic, and its own size.
	const readTextPr = AscCommon.PasteProcessor.prototype._read_rPr;
	AscCommon.PasteProcessor.prototype._read_rPr = function () {
		const textPr = readTextPr.apply(this, arguments);
		textPr.BoldCS = textPr.Bold;
		textPr.ItalicCS = textPr.Italic;
		textPr.FontSizeCS = textPr.FontSize;
		return textPr;
	};

	/**
	 * @param {Object<string, Blob>} [pictures]  what copy() gave with the page
	 * @returns {Promise<number>|null}  how many pictures are missing. null: the engine is busy
	 */
	function paste(api, text, html, pictures) {
		const clipboard = AscCommon.g_clipboardBase;
		if (api.isLongAction() || (!text && !html))
			return null;
		clipboard.PasteFlag = true;
		api.incrementCounterLongAction();
		clipboard.pastedFrom = null;
		AscCommon.g_specialPasteHelper.specialPasteData.images = null;
		brought = pictures || {};
		if (html)
			return preparePage(api, html).then(function (page) {
				clipboard.CommonIframe_PasteStart(page.html, text); // also ends it
				return page.missing;
			}).catch(function (fault) {
				if (clipboard.PasteFlag)
					clipboard.Paste_End(); // else the engine takes no letter any more
				throw fault;
			});
		api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Text, text);
		clipboard.Paste_End();
		return Promise.resolve(0);
	}

	// ---- editing ----

	// The word that the keyboard still underlines is finished, and the keyboard forgets what was typed: a button may be
	// about to change it.
	function finishWord() {
		AscCommon.g_inputContext && AscCommon.g_inputContext.clear(true);
	}

	/** The word at the caret, if there is one. */
	function selectWord(api) {
		if (api.wb && api.wb.cellEditor.isOpened)
			return api.wb.cellEditor.selectWord();
		const document = api.wb ? null : api.WordControl.m_oLogicDocument;
		const shapes = api.wb ? api.wb.getWorksheet().objectRender.controller : null;
		const content = document || shapes.getTargetDocContent();
		const paragraph = content && content.GetCurrentParagraph();
		if (!paragraph)
			return;
		paragraph.SelectCurrentWord();
		if (shapes)
			return shapes.updateSelectionState();
		document.Document_UpdateInterfaceState();
		document.Document_UpdateSelectionState();
	}

	// The page got another size. The caret or the chosen cell is brought back into view.
	function resize(api) {
		if (api.wb) {
			api.asc_Resize();
			const sheet = api.wb.getWorksheet();
			if (sheet && sheet.isSelectOnShape) {
				sheet.objectRender.controller.checkMobileCursorPosition(); // brings the caret in its text into view
				window["Daftar"]["bringDrawing"](api);
			} else if (sheet && sheet.model.selectionRange) {
				const cell = sheet.model.selectionRange.activeCell;
				sheet._scrollToRange(new Asc.Range(cell.col, cell.row, cell.col, cell.row));
				api.wb.cellEditor.move();
			}
		} else {
			api.Resize();
			if (api.WordControl.m_oLogicDocument) {
				api.WordControl.m_oDrawingDocument.isScrollToTargetAttack = true;
				api.WordControl.m_oLogicDocument.RecalculateCurPos();
			}
		}
	}

	// An empty box on a slide offers a button for each thing the engine can put there.
	// Only those are shown that our own phone interface answers.
	const createPlaceholder = AscCommon.CreateDrawingPlaceholder;
	AscCommon.CreateDrawingPlaceholder = function (id, types, page, rect, transform, isDisabled) {
		const shown = buttons ? types.filter(function (type) { return -1 !== buttons.indexOf(type); }) : types;
		return createPlaceholder(id, shown, page, rect, transform, isDisabled);
	};

	/** The line above the cells, while the person writes the open cell there and not in its place. */
	function openLine() {
		const {wb} = AscCommon.g_inputContext ? AscCommon.g_inputContext.Api : {};
		return wb && wb.isCellEditMode && wb.cellEditor.isTopLineActive ? wb.cellEditor.input : null;
	}

	/**
	 * Keeps an answer that takes a while, until something in the document changes.
	 * @returns {(about: string, find: () => T) => T}  about: what the answer is about. One is kept, the last
	 */
	function createKeeper() {
		let kept = null;
		return function (about, find) {
			// Not the number of the step: after one is taken back, another one gets the same.
			const {Points: steps, Index: i} = AscCommon.History, step = steps[i], count = step ? step.Items.length : 0;
			if (!kept || kept.about !== about || kept.step !== step || kept.count !== count)
				kept = {about, step, count, answer: find()};
			return kept.answer;
		};
	}

	window["Daftar"] = {
		"createKeeper": createKeeper,
		// Takes a picture into the file, where nothing shows it yet. Answers its address.
		"pictureAddress": (blob) => add(blob).url,
		"setDocument": setDocument,
		"getContent": getContent,
		"getDocument": getDocument,
		"getMedia": function () { return media; },
		// Pictures of another file: its media, and the address of each here. What belongs to them comes along.
		"keepFilesOf": function (others, addresses) {
			for (const name in others)
				if (others[fileOf(name)] && name !== fileOf(name))
					files[addresses["media/" + name]] = others[fileOf(name)];
		},
		"isModified": function () { return AscCommon.History.Have_Changes(); },
		"markSaved": function (api) {
			AscCommon.History.Reset_SavedIndex(true);
			api.CheckChangedDocument();
		},
		"markUnsaved": function (api) {
			AscCommon.History.ForceSave = true;
			api.CheckChangedDocument();
		},
		"copy": copy,
		"paste": paste,
		"addPicture": function (api, blob, place) { api._uploadCallback(Asc.c_oAscError.ID.No, [blob], place); },
		"finishWord": finishWord,
		"selectWord": selectWord,
		"showKeyboard": function () {
			const line = openLine();
			if (line)
				line.focus();
			else if (AscCommon.g_inputContext)
				AscCommon.g_inputContext.showKeyboard();
		},
		"hasKeyboard": function () {
			const {activeElement} = window.document;
			return Boolean(AscCommon.g_inputContext) && (activeElement === AscCommon.g_inputContext.HtmlArea || activeElement === openLine());
		},
		"hideKeyboard": function () {
			const line = openLine();
			if (line)
				line.blur();
			if (AscCommon.g_inputContext)
				AscCommon.g_inputContext.HtmlArea.blur();
		},
		"resize": resize,
		"setPlaceholderButtons": function (types) { buttons = types; }
	};
})(window);
