// Drawings that are switched off in the list of all drawings of a page. The engine throws them away when it opens a file,
// and so they were missing in the saved one. Here they stay: nobody sees them, no finger finds them, and nothing makes
// room for them. Compiled together with each editor.
(function () {
	const Daftar = window["Daftar"];

	// ---- whether one is hidden ----

	// While a file is read nobody may learn it.
	let isReading = 0;
	const Names = AscFormat.CNvPr.prototype;
	Object.setPrototypeOf(Names, Object.setPrototypeOf({
		get isHidden() {
			return isReading ? null : this.isOff;
		},
		set isHidden(isOff) {
			this.isOff = isOff;
		}
	}, Object.getPrototypeOf(Names)));

	/** The same function, and while it runs nobody learns that a drawing is hidden. */
	const quiet = (read) => function () {
		++isReading;
		try {
			return read.apply(this, arguments);
		} finally {
			--isReading;
		}
	};

	const {setFromOther} = Names;
	Names.setFromOther = function (other) {
		setFromOther.call(this, other);
		if (other && other.isOff)
			this.setIsHidden(true);
	};

	/** Whether nobody sees a drawing: it is hidden itself, or a group that it belongs to. */
	function isUnseen(drawing) {
		for (let one = drawing; one; one = one.group) {
			const inText = !one.group && one.parent && one.parent.docPr; // there Word looks at the names of the place, not at those of the drawing
			const names = inText || (one.getCNvProps && one.getCNvProps());
			if (names && names.isOff)
				return true;
		}
		return false;
	}
	Daftar["isUnseen"] = isUnseen; // for the other files here

	// ---- nobody sees them, and no finger finds them ----

	const kinds = [AscFormat.CShape, AscFormat.CImageShape, AscFormat.CGroupShape, AscFormat.CGraphicFrame, AscFormat.CChartSpace, AscFormat.SmartArt, AscFormat.CLockedCanvas,
		AscFormat.CControl, AscFormat.CSlicer];
	kinds.filter(Boolean).forEach((Kind) => {
		const {draw} = Kind.prototype;
		Kind.prototype.draw = function (graphics) {
			if (graphics.isBoundsChecker() || !isUnseen(this)) // where it lies is known all the same, for the day when it is shown
				draw.apply(this, arguments);
		};
	});

	let isFromList = false; // the list of all drawings has the hidden ones, too
	const canSelect = AscFormat.canSelectDrawing;
	AscFormat.canSelectDrawing = (drawing) => canSelect(drawing) && (isFromList || !isUnseen(drawing));
	/** Runs what chooses drawings from their list. */
	Daftar["fromList"] = function (choose) {
		isFromList = true;
		try {
			choose();
		} finally {
			isFromList = false;
		}
	};

	// ---- hiding them, and their names ----

	/** What holds the name of a drawing. For one in the text of a document that is its place. */
	const namesOf = (drawing) => !drawing.group && drawing.parent && drawing.parent.docPr || drawing.getCNvProps();
	Daftar["nameOfDrawing"] = function (drawing) {
		const names = namesOf(drawing);
		return names && names.name || "";
	};
	Daftar["isSwitchedOff"] = function (drawing) {
		const names = namesOf(drawing);
		return Boolean(names && names.isOff);
	};

	/** Changes the names of those that are chosen, of a group its own. */
	function changeNames(api, change) {
		const its = api.getGraphicController(), chosen = its.selectedObjects.slice();
		its.checkSelectedObjectsAndCallback(() => chosen.forEach((drawing) => namesOf(drawing) && change(namesOf(drawing), drawing)), [], false, AscDFH.historydescription_CommonControllerCheckSelected);
	}
	Daftar["nameDrawing"] = (api, name) => changeNames(api, (names) => names.setName(name));
	Daftar["showDrawings"] = (api, areSeen) => changeNames(api, function (names, drawing) {
		names.whose = drawing;
		names.setIsHidden(areSeen ? null : true);
		const inside = drawing.getCNvProps(); // a program may have hidden it there, too
		if (areSeen && inside && inside.isOff)
			inside.setIsHidden(null);
	});
	// Now, and when this is undone or done again, it is drawn anew, and the words of a document make room for it or do not.
	const {Refresh_RecalcData} = Names;
	Names.Refresh_RecalcData = function (change) {
		if (Refresh_RecalcData)
			Refresh_RecalcData.apply(this, arguments);
		if (!this.whose || !change || AscDFH.historyitem_CNvPr_SetIsHidden !== change.Type)
			return;
		const place = this.whose.parent;
		this.whose.addToRecalculate();
		if (place && place.docPr === this)
			place.Refresh_RecalcData({Type: AscDFH.historyitem_Drawing_SetExtent});
	};

	// ---- documents: words do not go around them ----

	const InText = window["AscCommonWord"].ParaDrawing;
	if (InText) {
		const {Measure, Use_TextWrap} = InText.prototype;
		InText.prototype.Measure = function () {
			if (!this.docPr.isOff)
				return Measure.call(this);
			this.Width = this.WidthVisible = this.Height = 0;
		};
		InText.prototype.Use_TextWrap = function () {
			return !this.docPr.isOff && Use_TextWrap.call(this);
		};
	}

	// ---- sheets: they do not count for the last cell that is printed ----

	const InSheet = AscFormat.DrawingBase.prototype;
	InSheet.initAfterSerialize = quiet(InSheet.initAfterSerialize);

	Object.setPrototypeOf(AscFormat.DrawingObjects.prototype, {
		set getMaxColRow(_) { // each sheet gives itself the engine's one when it is made
		},
		get getMaxColRow() {
			return function () {
				const ends = this.getDrawingObjects().filter(({graphicObject}) => !isUnseen(graphicObject)).map(({boundsFromTo}) => boundsFromTo.to);
				return new AscCommon.CellBase(Math.max(-1, ...ends.map(({row}) => row)), Math.max(-1, ...ends.map(({col}) => col)));
			};
		}
	});

	// ---- everything that reads: the engine makes new ones all the time, and one of each is there already ----

	function keepAll(reader) {
		reader.ReadGroupShape = quiet(reader.ReadGroupShape);
		reader.ReadSpTreeElement = quiet(reader.ReadSpTreeElement);
	}
	const Reader = AscCommon.BinaryPPTYLoader, {pptx_content_loader} = AscCommon;
	AscCommon.BinaryPPTYLoader = function () {
		Reader.call(this);
		keepAll(this);
	};
	AscCommon.BinaryPPTYLoader.prototype = Reader.prototype;
	keepAll(pptx_content_loader.Reader);

	// The names of a group: what it is called, what it shows, and whether it is hidden. In a document the engine skips them,
	// and into documents and sheets it does not write them.
	const readGroup = quiet(pptx_content_loader.ReadGroupShape), NAMES = 0;
	pptx_content_loader.ReadGroupShape = function () {
		const {stream} = this, from = stream.cur + 4; // behind the length
		const group = readGroup.call(this), end = stream.cur;
		stream.Seek2(from);
		if (NAMES === stream.GetUChar())
			group.setNvSpPr(this.Reader.ReadNvUniProp(group));
		stream.Seek2(end);
		return group;
	};
	const {pptx_content_writer} = AscCommon, {WriteGroup} = pptx_content_writer;
	const drawingsIn = (group) => group.spTree.flatMap((drawing) => drawing.spTree ? drawingsIn(drawing) : [drawing]);
	pptx_content_writer.WriteGroup = function (group, document) {
		const writer = this.BinaryFileWriter, {WriteRecord1} = writer, names = group.nvGrpSpPr;
		// The first record is how it looks. The names come before it.
		writer.WriteRecord1 = function (type, value, write) {
			writer.WriteRecord1 = WriteRecord1;
			if (names) {
				names.locks = group.locks;
				names.objectType = group.getObjectType();
				writer.WriteRecord1(NAMES, names, writer.WriteUniNvPr);
			}
			writer.WriteRecord1(type, value, write);
		};
		// Of a group in a group of a document the converter forgets the names. So everything in a hidden one is hidden there.
		const hidden = document && group.group && names && names.cNvPr.isOff ? drawingsIn(group).map((drawing) => drawing.getCNvProps()).filter((its) => its && !its.isOff) : [];
		hidden.forEach((its) => its.isOff = true);
		WriteGroup.apply(this, arguments);
		hidden.forEach((its) => its.isOff = false);
	};

	// A document's reader gives itself this function when it is made. Here it goes through ours.
	const Document = window["AscCommonWord"].BinaryFileReader;
	if (Document)
		Object.setPrototypeOf(Document.prototype, {
			set ReadMainTable(read) {
				this.readsMainTable = read;
			},
			get ReadMainTable() {
				return quiet(this.readsMainTable);
			}
		});

})();
