// Outlines of shapes, patterns for a fill, and pictures of drawings, for documents and for sheets.
(function () {
	const Daftar = window["Daftar"];
	const STEP = Math.PI / 15; // arcs become short lines: these outlines are the size of a finger
	const DENSITY = 12, LARGEST = 4096, PAGE = 100; // px in a mm, as in good print; px of its longer side; mm: any size will do

	/** The outline of a shape in a box of this size, as the path of an svg. */
	Daftar["shapePath"] = (preset, width, height) => pathOf(AscFormat.CreateGeometry, preset, width, height);
	/** The lines between which the letters stand that have this form. */
	Daftar["textFormPath"] = (preset, width, height) => pathOf(AscFormat.CreatePrstTxWarpGeometry, preset, width, height);

	function pathOf(create, preset, width, height) {
		const geometry = AscFormat.ExecuteNoHistory(function () {
			const geometry = create(preset);
			geometry.Recalculate(width, height);
			return geometry;
		}, this, []);
		const place = (x, y) => Math.round(x * 100) / 100 + " " + Math.round(y * 100) / 100;
		const draw = function (step) {
			switch (step.id) {
				case AscFormat.moveTo:
					return "M" + place(step.X, step.Y);
				case AscFormat.lineTo:
					return "L" + place(step.X, step.Y);
				case AscFormat.bezier3:
					return "Q" + place(step.X0, step.Y0) + " " + place(step.X1, step.Y1);
				case AscFormat.bezier4:
					return "C" + place(step.X0, step.Y0) + " " + place(step.X1, step.Y1) + " " + place(step.X2, step.Y2);
				case AscFormat.arcTo: {
					// How far the line at this angle is from the middle to the edge.
					const reach = (angle) => 1 / Math.hypot(Math.cos(angle) / step.wR, Math.sin(angle) / step.hR);
					const X = step.stX - reach(step.stAng) * Math.cos(step.stAng), Y = step.stY - reach(step.stAng) * Math.sin(step.stAng);
					const count = Math.max(1, Math.ceil(Math.abs(step.swAng) / STEP));
					let path = "";
					for (let i = 1; step.wR && step.hR && i <= count; ++i) {
						const angle = step.stAng + step.swAng * i / count;
						path += "L" + place(X + reach(angle) * Math.cos(angle), Y + reach(angle) * Math.sin(angle));
					}
					return path;
				}
				default:
					return "Z";
			}
		};
		return geometry.pathLst.filter((path) => path.stroke !== false).map((path) => path.ArrPathCommand.map(draw).join("")).join("");
	}

	/** These drawings as one picture: the address of a PNG. */
	Daftar["pictureOf"] = function (chosen) {
		const boundsOf = function (density) {
			const checker = new AscFormat.CSlideBoundsChecker();
			checker.init(PAGE * density, PAGE * density, PAGE, PAGE);
			checker.transform(1, 0, 0, 1, 0, 0);
			checker.AutoCheckLineWidth = true;
			chosen.forEach((one) => one.draw(checker));
			const { min_x: left, min_y: top, max_x: right, max_y: bottom } = checker.Bounds;
			return { left: Math.floor(left), top: Math.floor(top), width: Math.ceil(right - left) + 1, height: Math.ceil(bottom - top) + 1 };
		};
		const { width: across, height: down } = boundsOf(DENSITY), density = DENSITY * Math.min(1, LARGEST / Math.max(across, down));
		const { left, top, width, height } = boundsOf(density), paper = window.document.createElement("canvas"), pen = new AscCommon.CGraphics(), fonts = [AscCommon.g_fontManager, AscCommon.g_fontManager2];
		paper.width = width;
		paper.height = height;
		pen.init(paper.getContext("2d"), PAGE * density, PAGE * density, PAGE, PAGE);
		pen.m_oFontManager = fonts[0];
		pen.m_oCoordTransform.tx = -left;
		pen.m_oCoordTransform.ty = -top;
		pen.transform(1, 0, 0, 1, 0, 0);
		AscCommon.IsShapeToImageConverter = true;
		try {
			chosen.forEach((one) => one.draw(pen));
		} finally {
			AscCommon.IsShapeToImageConverter = false;
			fonts.forEach((manager) => { if (manager) manager.m_pFont = null; }); // they are for the page again
		}
		return paper.toDataURL("image/png");
	};

	// ---- patterns ----

	const SQUARE = 48, TILE = 16; // px
	const ordered = AscCommon.global_hatch_names;
	/** All patterns for a fill, by the engine's numbers. */
	Daftar["patterns"] = () => ordered.map((name) => AscCommon.global_hatch_offsets[name]);
	/** The address of a little picture of one. */
	Daftar["patternPicture"] = function (number, colour, back) {
		const parts = (hex) => hex.match(/../g).map((part) => parseInt(part, 16)).concat(255);
		const canvas = window.document.createElement("canvas");
		canvas.width = canvas.height = SQUARE;
		const brush = AscCommon.GetHatchBrush(ordered[Daftar["patterns"]().indexOf(number)], ...parts(colour), ...parts(back));
		const paper = canvas.getContext("2d");
		paper.imageSmoothingEnabled = false;
		for (let x = 0; x < SQUARE; x += TILE)
			for (let y = 0; y < SQUARE; y += TILE)
				paper.drawImage(brush.Canvas, x, y, TILE, TILE);
		return canvas.toDataURL();
	};

	// ---- letters in a form ----

	Daftar["textForms"] = () => AscCommon.g_aTextArtPresets.slice();

	/** The engine fetches how forms are added and cut only when it needs that. @returns {Promise<void>} */
	Daftar["readyToMerge"] = () => new Promise((resolve, reject) => (AscCommon["PathBoolean"] ? resolve() : AscCommon.loadPathBoolean(resolve, reject)));

	// What comes of it looks like the first one. Outside of documents the engine forgets its style, and with it the colour of the words.
	const {mergeSelectedShapes} = AscFormat;
	AscFormat.mergeSelectedShapes = function (how) {
		const its = Asc.editor.getGraphicController(), [first] = its.getSelectedArray(), style = !first.bWordShape && !first.txWarpStruct && first.style;
		const answer = mergeSelectedShapes(how);
		if (style) {
			its.getSelectedArray().filter((one) => one.setStyle && !one.style).forEach(function (one) {
				one.setStyle(style.createDuplicate());
				one.addToRecalculate();
			});
			its.startRecalculate();
		}
		return answer;
	};

	/** Runs an action as soon as the letters of equations are there. */
	Daftar["withMathFont"] = function (api, action) {
		const isFetched = !AscCommon.g_font_loader.LoadFont(AscFonts.g_fontApplication.GetFontInfo("Cambria Math"), function () {
			api.sync_EndAction(Asc.c_oAscAsyncActionType.Information, Asc.c_oAscAsyncAction.LoadFont);
			action();
		});
		if (isFetched)
			action();
	};
})();
