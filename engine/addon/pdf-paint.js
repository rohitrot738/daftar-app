// The engine draws the pages of a PDF, and reads the text of all of them, in the same place that moves what is on the screen, so
// the screen stood still meanwhile. Here both come from web/js/pdf/pictures.js. Until a page is there, it is white, or
// stretched when only its size has changed.
(function (window) {
	const Daftar = window["Daftar"];
	const REST = 200; // ms without a move, before the engine looks for the links and the text of what is seen
	const Api = AscCommon.PDFEditorApi.prototype;
	let pictures = null, painting = false;

	/** @param {object} given  what createPictures() makes. Before the file is opened */
	Daftar["showPdfWith"] = function (given) { pictures = given; };

	/** @returns {boolean} whether what is on the screen is there as sharp as it can be */
	Daftar["isPdfDrawn"] = function (api) { return !!api.DocumentRenderer.initPaintDone && (!pictures || pictures["isDone"]()); };

	const make = Api.initDocumentRenderer;
	Api.initDocumentRenderer = function () {
		const isNew = !this.DocumentRenderer;
		make.call(this);
		if (isNew && pictures)
			paintWith(this.DocumentRenderer);
	};

	function paintWith(viewer) {
		let place = "", moved = 0, last = 0, isDown = true;
		const early = {}; // texts that came before the engine had the file open

		const paint = viewer._paint;
		viewer._paint = function () {
			if (this.file && !this.file.isBeside) {
				standBeside(this.file);
				this.file.pages.forEach(function (page) { page.text = early[page.originIndex] || page.text; });
			}
			const now = [this.scrollX, this.scrollY, this.zoom].join();
			if (now !== place) {
				if (this.scrollY !== last)
					isDown = this.scrollY > last;
				last = this.scrollY;
				place = now;
				moved = Date.now();
			}
			painting = true;
			let done;
			try {
				done = paint.call(this);
			} finally {
				painting = false;
			}
			if (done)
				want(this, isDown);
			return done;
		};

		pictures["onPicture"](function (origin) {
			if (!viewer.file)
				return;
			viewer.drawingPages.forEach(function (page, i) {
				if (null === origin || viewer.file.pages[i].originIndex === origin)
					delete page.Image;
			});
			viewer.scheduleRepaint();
		});
		pictures["onText"](function (origin, text) {
			if (!viewer.file || !viewer.file.isBeside) {
				early[origin] = text || [];
				return;
			}
			viewer.file.pages.forEach(function (page) {
				if (page.originIndex === origin && null === page.text)
					page.text = text || [];
			});
		});

		// The links and the text of the pages that are seen, only once they stand still. Everything that needs them sooner asks itself.
		const links = viewer.checkPagesLinks;
		viewer.checkPagesLinks = function () { return Date.now() - moved > REST && links.call(this); };
		const findLink = viewer.getPageLinkByMouse;
		viewer.getPageLinkByMouse = function () {
			while (links.call(this)) { /* one page each time */ }
			return findLink.apply(this, arguments);
		};
		viewer.checkPagesText = function () {
			if (this.startVisiblePage < 0 || this.isFullText || Date.now() - moved < REST)
				return;
			const seen = this.file.pages.slice(this.startVisiblePage, this.endVisiblePage + 1).filter(isUnread);
			if (seen.length && !pictures["readFirst"](seen.map(function (page) { return page.originIndex; })))
				seen[0].text = this.file.getText(seen[0].originIndex);
		};
	}

	function isUnread(page) { return null === page.text && undefined !== page.originIndex; }

	function standBeside(file) {
		file.isBeside = true;
		const draw = file.getPage;
		file.getPage = function (index, width, height, isAlone, color) {
			const page = this.pages[index];
			const picture = painting && page && undefined !== page.originIndex ? pictures["take"](page.originIndex, width, height, color) : undefined;
			if (undefined === picture)
				return draw.apply(this, arguments);
			if (picture) {
				picture.requestWidth = width;
				picture.requestHeight = height;
			}
			return picture;
		};
		const textOf = file.getPageTextStream;
		file.getPageTextStream = function (index) {
			const page = this.pages[index];
			if (isUnread(page))
				page.text = this.getText(page.originIndex);
			return textOf.call(this, index);
		};
	}

	/** What is on the screen, and the pages that come next if the finger goes on as it does. */
	function want(viewer, isDown) {
		const first = viewer.startVisiblePage, last = viewer.endVisiblePage, seen = [], around = [];
		if (first < 0)
			return;
		const paper = viewer.Api.getPageBackgroundColor(), color = (paper.R << 16) | (paper.G << 8) | paper.B;
		function add(list, i) {
			const page = viewer.drawingPages[i], origin = page && viewer.file.pages[i].originIndex;
			if (undefined !== origin)
				list.push({"page": origin, "width": AscCommon.AscBrowser.convertToRetinaValue(page.W, true), "height": AscCommon.AscBrowser.convertToRetinaValue(page.H, true), "color": color});
		}
		for (let i = first; i <= last; ++i)
			add(seen, i);
		(isDown ? [last + 1, last + 2, first - 1, last + 3] : [first - 1, first - 2, last + 1, first - 3]).forEach(function (i) { add(around, i); });
		pictures["want"](seen, around);
	}

	/** The text of all pages comes from there, too. @returns {boolean} whether it does */
	Daftar["readPdfBeside"] = function (viewer) {
		const left = viewer.file.pages.filter(isUnread).map(function (page) { return page.originIndex; });
		return !!pictures && pictures["readFirst"](left);
	};
})(window);
