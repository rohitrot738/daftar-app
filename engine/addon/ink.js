// Writing and drawing with the finger or a pen. The engine has a pen and an eraser, for a mouse: on a phone its finger
// scrolls instead, points closer than a millimetre get lost, and what remains is bent. Here one finger draws and two move the
// page, a stroke goes through the points where the finger was, and it may become the shape that it was meant to be.
// Compiled together with documents.
(function () {
	const Daftar = window["Daftar"];
	const documentOf = (api) => api.WordControl.m_oLogicDocument;
	const mouse = AscCommon.global_mouseEvent;

	const TREMBLE = 3; // px until a finger draws and is not only tapping
	const APART = 28, ALONG = 14; // px until two fingers make the page larger, or move it
	const CLOSE = 0.25; // mm between points
	const STRAY = 0.3; // px that they may be from the line that stays
	const SHARP = 0.4, BENT = 0.87; // the cosine of a turn that is a corner and no curve, and of one that is not just part of a curve
	const GUARD = 4; // px around a bend between straight parts that may be round
	const LEVEL = 0.06; // a straight line that leans less becomes level or upright

	/**
	 * mode: 'pen', 'eraser', 'lasso', 'tablePen', 'tableEraser', or a shape by hand: 'free' in one go, 'corners' and 'curve' from
	 * one tap to the next. null: the fingers do what they always do
	 * isStraight: the pen makes straight lines. shapeOf: tells what a stroke was meant to be, or nothing. onlyPen: a finger moves the page, a pen draws.
	 * mayDot: tells whether a tap makes a dot now, and is not for something else
	 * done: gets the ids of the drawings that the lasso has caught, or of the shape that was made by hand
	 */
	const tool = {mode: null, isStraight: false, shapeOf: null, onlyPen: false, mayDot: null, done: null};
	const BY_TAPS = ["corners", "curve"], BY_HAND = ["free", ...BY_TAPS];

	/** The engine ends some of them by itself. */
	function modeOf(api) {
		const isOn = tool.mode === "tablePen" ? api.isDrawTablePen : tool.mode === "tableEraser" ? api.isDrawTableErase : api.isInkDrawerOn();
		if (tool.mode && !isOn)
			tool.mode = null;
		return tool.mode;
	}
	Daftar["inkMode"] = modeOf;

	function penOf(pen) {
		const line = new Asc.asc_CStroke(), colour = new Asc.asc_CColor();
		const [red, green, blue] = pen["colour"];
		colour.put_r(red);
		colour.put_g(green);
		colour.put_b(blue);
		line.asc_putType(Asc.c_oAscStrokeType.STROKE_COLOR);
		line.asc_putWidth(pen["width"]);
		line.asc_putColor(colour);
		line.asc_putTransparent(Math.round(255 * (1 - pen["faint"] / 100)));
		line.asc_putLinejoin(Asc["c_oAscLineJoinType"]["Round"]);
		const ends = Asc["c_oAscLineCapType"];
		line.asc_putLinecap(pen["isFlat"] ? ends["Flat"] : ends["Round"]);
		return line;
	}

	/**
	 * @param {string} mode  see tool
	 * @param {{pen: {colour: number[], width: number, faint: number, isFlat: boolean}, isStraight, shapeOf, onlyPen, mayDot, done}} options
	 *   pen: width in mm, faint in percent. The others as in tool
	 */
	Daftar["startInk"] = function (api, mode, options) {
		stop(api);
		documentOf(api).RemoveSelection();
		Object.assign(tool, {mode: mode, isStraight: options["isStraight"], shapeOf: options["shapeOf"], onlyPen: options["onlyPen"], mayDot: options["mayDot"], done: options["done"]});
		if (mode === "eraser")
			api.asc_StartInkEraser();
		else if (mode === "tablePen")
			api.SetTableDrawMode(true);
		else if (mode === "tableEraser")
			api.SetTableEraseMode(true);
		else
			api.asc_StartDrawInk(penOf(mode === "pen" ? options["pen"] : {"colour": [32, 96, 224], "width": 0.4, "faint": 30}));
	};

	/** Puts it away. A shape that is made of taps is there then. */
	function stop(api) {
		const mode = modeOf(api);
		if (BY_TAPS.includes(mode) && taps.length)
			return finish(api);
		forget();
		tool.mode = null;
		if (mode === "tablePen")
			api.sync_TableDrawModeCallback(false);
		else if (mode === "tableEraser")
			api.sync_TableEraseModeCallback(false);
		else if (mode) {
			api.asc_StopInkDrawer();
			documentOf(api).RemoveSelection(); // the engine has chosen the last stroke
		}
	}
	Daftar["stopInk"] = stop;

	// In the phone view nothing has the place that it has on the page.
	const setPhoneView = Daftar["setPhoneView"];
	Daftar["setPhoneView"] = function (api, value) {
		if (value)
			stop(api);
		setPhoneView(api, value);
	};

	// The engine puts the pen away when something is undone.
	const {turnOff} = AscCommon.CInkDrawer.prototype;
	let keepsPen = false;
	AscCommon.CInkDrawer.prototype.turnOff = function () {
		if (!keepsPen)
			turnOff.call(this);
	};
	const keepPen = (go) => function () {
		keepsPen = true;
		try {
			return go.apply(this, arguments);
		} finally {
			keepsPen = false;
			if (this.Api.isInkDrawerOn())
				this.DrawingObjects.checkInkState();
		}
	};
	const undo = keepPen(CDocument.prototype.Document_Undo), redo = keepPen(CDocument.prototype.Document_Redo);
	CDocument.prototype.Document_Undo = function () { // the last corner of a shape that is not there yet
		if (!taps.length)
			return undo.apply(this, arguments);
		takeBack(this.Api.WordControl.MobileTouchManager);
		this.DrawingObjects.updateOverlay();
	};
	CDocument.prototype.Document_Redo = function () {
		if (!taps.length)
			return redo.apply(this, arguments);
	};

	// With every line of a table the engine puts the pen away and takes it again, and tells of the first only.
	const {DrawTable: drawTable} = CDocument.prototype;
	CDocument.prototype.DrawTable = function () {
		const {mode: mode} = tool;
		drawTable.apply(this, arguments);
		if (!mode)
			return;
		tool.mode = mode;
		this.Api.sendEvent(mode === "tablePen" ? "asc_onTableDrawModeChanged" : "asc_onTableEraseModeChanged", modeOf(this.Api) === mode);
	};

	// ---- the fingers ----

	const manager = AscCommon.CMobileTouchManager.prototype;
	const start = manager.onTouchStart, move = manager.onTouchMove, end = manager.onTouchEnd;

	// With a pen in the hand the engine takes every finger for a mouse, and a real pen always. What the two do to it here is no new touch.
	const isTouch = manager.checkTouchEvent;
	manager.checkTouchEvent = function (e) {
		const isTouched = isTouch.apply(this, arguments);
		if (!e || !tool.mode || this.isTouchingInProcess() || !modeOf(this.Api))
			return isTouched;
		return this.desktopTouchState = true;
	};
	function asMouse(touch, action) {
		const isInside = touch.isTouchingInProcess();
		touch.startTouchingInProcess();
		action(touch.delegate);
		if (!isInside)
			touch.stopTouchingInProcess();
	}

	const fingers = new Map(); // that are down: the kind of each by its id
	let first = null; // the event with which the one that draws went down, or the one that only moves the page
	let draws = false; // it has moved, or it is a tap
	let second = null; // the event of another finger
	let latest = null; // {first, second}: where both are now
	let passes = null; // the engine moves the page: "all" of the fingers, or the id of the only one it hears of
	let taps = []; // the events that made the corners of a shape so far

	function forget() {
		first = second = latest = null;
		draws = false;
		if (!fingers.size)
			passes = null;
	}
	const mayDraw = (e) => !tool.onlyPen || e.pointerType === "pen";
	const far = (a, b) => Math.hypot(a.pageX - b.pageX, a.pageY - b.pageY);
	const middle = (a, b) => ({pageX: (a.pageX + b.pageX) / 2, pageY: (a.pageY + b.pageY) / 2});
	const hears = (e) => passes === "all" || passes === e.pointerId;

	const linesOf = (api) => documentOf(api).DrawingObjects.arrTrackObjects;
	/** Where an event is on the page on which the stroke began. */
	function placeOf(touch, e, page) {
		const zoom = AscCommon.AscBrowser.zoom, at = touch.delegate.ConvertCoordsFromCursor(e.pageX * zoom, e.pageY * zoom); // the engine cuts them to whole px
		return at.Page === page ? at : touch.Api.WordControl.m_oDrawingDocument.ConvertCoordsToAnotherPage(at.X, at.Y, at.Page, page);
	}

	function begin(touch) {
		draws = true;
		mouse.ClickCount = 0;
		mouse.LastClickTime = -1;
		if (!taps.length) {
			touch.delegate.Drawing_OnMouseDown(first);
			const [line] = linesOf(touch.Api);
			if (line instanceof AscFormat.PolyLine) {
				const at = placeOf(touch, first, line.pageIndex);
				line.arrPoint[0].reset(at.X, at.Y);
			}
		}
		if (!BY_TAPS.includes(tool.mode))
			return;
		if (taps.length) {
			const [line] = linesOf(touch.Api), at = placeOf(touch, first, line.pageIndex);
			line.addPoint(at.X, at.Y);
		}
		taps.push(first);
	}
	/** The last corner was none. */
	function takeBack(touch) {
		taps.pop();
		if (taps.length)
			linesOf(touch.Api)[0].arrPoint.length = taps.length;
		else
			drop(touch, first);
	}
	/** Nothing comes of the stroke. */
	function drop(touch, e) {
		const [line] = linesOf(touch.Api);
		if (line instanceof AscFormat.PolyLine)
			line.arrPoint.length = 1; // the engine makes nothing of a single point
		asMouse(touch, (hand) => hand.Drawing_OnMouseUp(e));
	}
	/** Another finger has come, or the phone has taken this one away. */
	function giveUp(touch) {
		if (draws && taps.length)
			takeBack(touch);
		else if (draws)
			drop(touch, first);
		draws = false;
	}
	function drag(touch, e) {
		const [line] = linesOf(touch.Api), all = e.getCoalescedEvents ? e.getCoalescedEvents() : [];
		if (!(line instanceof AscFormat.PolyLine))
			return touch.delegate.Drawing_OnMouseMove(e);
		if (taps.length) {
			const at = placeOf(touch, e, line.pageIndex);
			line.arrPoint[line.arrPoint.length - 1].reset(at.X, at.Y);
			taps[taps.length - 1] = e;
		} else {
			(all.length ? all : [e]).map((one) => placeOf(touch, one, line.pageIndex)).forEach((at) => line.tryAddPoint(at.X, at.Y));
		}
		documentOf(touch.Api).DrawingObjects.updateOverlay();
	}

	manager.onTouchStart = function (e) {
		if (e.isPrimary) // the phone may have kept to itself that others have gone
			fingers.forEach((kind, id) => kind === e.pointerType && fingers.delete(id));
		if (!fingers.size)
			forget();
		fingers.set(e.pointerId, e.pointerType);
		const isOn = !!modeOf(this.Api);
		if (isOn && first && e.pointerType === "pen" && first.pointerType !== "pen") { // the hand has touched the glass before its pen did
			if (passes !== null)
				end.call(this, first);
			else
				giveUp(this);
			passes = null;
			forget();
		}
		if (passes === "all" || (!first && !isOn)) {
			passes = "all";
			return start.call(this, e);
		}
		this.MoveAfterDown = true; // or else the engine takes the end of it for that of a long press
		if (!first) {
			first = e;
		} else if (!second && passes === null && first.pointerType !== "pen") { // a hand that rests on the glass does not disturb a pen
			giveUp(this);
			second = e;
			latest = {first: first, second: e};
		}
		return AscCommon.stopEvent(e);
	};

	manager.onTouchMove = function (e) {
		if (hears(e))
			return move.call(this, e);
		if (second && passes === null)
			followTwo(this, e);
		else if (first && passes === null && e.pointerId === first.pointerId)
			followOne(this, e);
		return AscCommon.stopEvent(e);
	};
	function followOne(touch, e) {
		const isFar = far(e, first) > (mayDraw(first) ? TREMBLE : ALONG);
		if (isFar && !mayDraw(first)) {
			passes = "all";
			start.call(touch, first);
			return move.call(touch, e);
		}
		if (isFar && !draws)
			begin(touch);
		if (draws)
			drag(touch, e);
	}
	function followTwo(touch, e) {
		if (e.pointerId === first.pointerId)
			latest.first = e;
		if (e.pointerId === second.pointerId)
			latest.second = e;
		if (Math.abs(far(latest.first, latest.second) - far(first, second)) > APART) {
			passes = "all";
			start.call(touch, first);
			start.call(touch, second);
		} else if (far(middle(latest.first, latest.second), middle(first, second)) > ALONG) {
			passes = first.pointerId;
			start.call(touch, first);
			move.call(touch, latest.first);
		}
	}

	manager.onTouchEnd = function (e) {
		fingers.delete(e.pointerId);
		if (hears(e)) {
			if (passes !== "all")
				passes = -1; // what the other finger does now is nothing
			const result = end.call(this, e);
			if (!fingers.size)
				forget();
			return result;
		}
		const isFirst = first && !second && passes === null && e.pointerId === first.pointerId;
		if (isFirst && e.type === "pointercancel") {
			giveUp(this);
		} else if (isFirst && mayDraw(first) && (draws || tool.mayDot())) {
			if (!draws)
				begin(this);
			lift(this, e);
		}
		if (isFirst || !fingers.size)
			forget();
		e.preventDefault(); // others hear of it: it closes a menu
	};
	// The engine does not hear when the phone takes a finger away, for a gesture of its own.
	window.addEventListener("pointercancel", function (e) {
		if (first && fingers.has(e.pointerId))
			Asc.editor.WordControl.onMouseUp(e);
	});

	const NEAR = 18; // px around the first corner: a tap there closes the shape

	function lift(touch, e) {
		const api = touch.Api, document = documentOf(api), [line] = linesOf(api), isLine = line instanceof AscFormat.PolyLine;
		if (taps.length) {
			if (taps.length > 2 && far(e, taps[0]) < NEAR) {
				line.arrPoint.pop();
				line.isClosed = true;
				return finish(api);
			}
			return document.DrawingObjects.updateOverlay();
		}
		if (tool.mode === "pen" && isLine && line.arrPoint.length === 1) { // a dot
			const [{x: x, y: y}] = line.arrPoint, half = line.pen.w / 72000;
			line.arrPoint[0].reset(x - half, y);
			line.addPoint(x + half, y);
			line.isDot = true;
			line.pen = line.pen.createDuplicate();
			line.pen.setCap(Asc["c_oAscLineCapType"]["Flat"]); // round ends would make it longer than wide
		}
		if (tool.mode === "free")
			return finish(api, e);
		if (tool.mode !== "lasso" || !isLine)
			return touch.delegate.Drawing_OnMouseUp(e);
		const loop = line.arrPoint.map((point) => [point.x, point.y]), page = line.pageIndex;
		line.arrPoint.length = 1;
		touch.delegate.Drawing_OnMouseUp(e);
		const caught = document.GetAllDrawingObjects().filter((drawing) => drawing.GetPageNum() === page && isInside(centreOf(drawing), loop));
		leave(api, caught);
	}

	/** The shape by hand is complete. */
	function finish(api, e) {
		const document = documentOf(api), before = document.GetAllDrawingObjects(), [last] = taps.slice(-1);
		taps = [];
		asMouse(api.WordControl.MobileTouchManager, (hand) => hand.Drawing_OnMouseUp(e || last));
		leave(api, document.GetAllDrawingObjects().filter((drawing) => !before.includes(drawing)));
	}
	function leave(api, drawings) {
		const {done: done} = tool;
		stop(api);
		done(drawings.map((drawing) => drawing.GetId()));
	}

	const centreOf = ({GraphicObj: shape}) => { const {x, y} = shape.transform ? {x: shape.transform.TransformPointX(shape.extX / 2, shape.extY / 2), y: shape.transform.TransformPointY(shape.extX / 2, shape.extY / 2)} : shape; return [x, y]; };
	function isInside([x, y], loop) {
		return loop.reduce(function (isIn, [ax, ay], i) {
			const [bx, by] = loop[(i + 1) % loop.length];
			return (ay > y) !== (by > y) && x < (bx - ax) * (y - ay) / (by - ay) + ax ? !isIn : isIn;
		}, false);
	}

	// ---- the strokes ----

	const Line = AscFormat.PolyLine.prototype, addPoint = Line.tryAddPoint, getShape = Line.getShape;
	Line.tryAddPoint = function (x, y) {
		if (!this.bInk || !tool.mode)
			return addPoint.call(this, x, y);
		const last = this.arrPoint[this.arrPoint.length - 1];
		if (tool.mode === "pen" && tool.isStraight && last) {
			const [from] = this.arrPoint, wide = Math.abs(x - from.x), high = Math.abs(y - from.y);
			this.arrPoint.length = 1;
			return this.addPoint(wide < high * LEVEL ? from.x : x, high < wide * LEVEL ? from.y : y);
		}
		if (!last || last.distance(x, y) >= CLOSE)
			this.addPoint(x, y);
	};

	const pixel = () => AscCommon.g_dKoef_pix_to_mm * 100 / Asc.editor.WordControl.m_nZoomValue; // in mm, as large as the page is seen now
	/** The way of a finger as a curve that goes where the finger was. */
	const smooth = (points, isRing) => curved(guarded(thin(points, STRAY * pixel()), GUARD * pixel()), isRing, true);
	/** Where straight parts meet, the bend shall not reach far into them. */
	function guarded(points, near) {
		const turns = (i) => i > 0 && i < points.length - 1 && cosine(points[i - 1], points[i], points[i + 1]) < BENT;
		return points.flatMap(function (point, i) {
			const next = points[i + 1], length = next && Math.hypot(next[0] - point[0], next[1] - point[1]);
			if (!next || length < 2 * near)
				return [point];
			const on = (part) => [0, 1].map((k) => point[k] + (next[k] - point[k]) * part);
			return [point, ...(turns(i) ? [on(near / length)] : []), ...(turns(i + 1) ? [on(1 - near / length)] : [])];
		});
	}
	/** Of the turn at b. */
	function cosine(a, b, c) {
		const [x, y] = [b[0] - a[0], b[1] - a[1]], [toX, toY] = [c[0] - b[0], c[1] - b[1]];
		return (x * toX + y * toY) / (Math.hypot(x, y) * Math.hypot(toX, toY) || 1);
	}
	/** The points without which the line would be another one. */
	function thin(points, stray) {
		const [first, last] = [points[0], points[points.length - 1]], [dx, dy] = [last[0] - first[0], last[1] - first[1]], length = Math.hypot(dx, dy);
		let most = 0, at = 0;
		points.forEach(function ([x, y], i) {
			const off = length ? Math.abs((x - first[0]) * dy - (y - first[1]) * dx) / length : Math.hypot(x - first[0], y - first[1]);
			if (off > most)
				[most, at] = [off, i];
		});
		return most <= stray || points.length < 3 ? [first, last] : [...thin(points.slice(0, at + 1), stray).slice(0, -1), ...thin(points.slice(at), stray)];
	}
	/**
	 * Between the points as the engine wants them: two that pull the line, and the next one it goes through.
	 * @param {boolean} [isRing]  the last point is the first one
	 * @param {boolean} [hasCorners]  where the way turns sharply it stays a corner
	 */
	function curved(points, isRing, hasCorners) {
		const parts = points.slice(1).map(function ([x, y], i) {
			const [fromX, fromY] = points[i], length = Math.hypot(x - fromX, y - fromY) || 1;
			return {length: length, way: [(x - fromX) / length, (y - fromY) / length]};
		});
		/** Which way the line goes through a point, on its way into this part. */
		function through(i, own) {
			const [before, after] = [parts[i - 1] || (isRing && parts[parts.length - 1]), parts[i] || (isRing && parts[0])];
			if (!before || !after || (hasCorners && before.way[0] * after.way[0] + before.way[1] * after.way[1] < SHARP))
				return own.way;
			const sum = [0, 1].map((k) => before.way[k] / before.length + after.way[k] / after.length), size = Math.hypot(...sum);
			return size ? sum.map((value) => value / size) : own.way;
		}
		return [points[0], ...parts.flatMap(function (part, i) {
			const out = through(i, part), into = through(i + 1, part), pull = part.length / 3;
			return [[0, 1].map((k) => points[i][k] + out[k] * pull), [0, 1].map((k) => points[i + 1][k] - into[k] * pull), points[i + 1]];
		})];
	}
	const put = function (line, points, ranges) {
		line.arrPoint = [];
		line.continuousRanges = [];
		points.forEach(([x, y]) => line.addPoint(x, y));
		line.continuousRanges = ranges;
	};
	const corner = ([x, y, width, height]) => [[x, y], [x + width, y + height]];
	const PRESETS = {"ellipse": "ellipse", "rect": "rect", "diamond": "diamond", "triangle": "triangle"};

	Line.getShape = function () {
		if (!this.bInk || !tool.mode)
			return getShape.apply(this, arguments);
		const points = this.arrPoint.map((point) => [point.x, point.y]);
		if (BY_HAND.includes(tool.mode))
			return byHand(this, points, arguments);
		const meant = !this.isDot && !tool.isStraight && tool.shapeOf ? tool.shapeOf(points) : null;
		if (!meant) {
			const kept = points.length > 2 ? smooth(points) : points;
			put(this, kept, [[0, kept.length - 1]]);
			return getShape.apply(this, arguments);
		}
		const way = meant["box"] ? corner(meant["box"]) : meant["kind"] === "polygon" ? [...meant["points"], meant["points"][0]] : meant["points"];
		put(this, way, way.slice(1).map((_, i) => [i, i + 1]));
		const shape = getShape.apply(this, arguments);
		form(shape, meant);
		return shape;
	};
	/** A shape like the others, that can be filled if its ends meet. */
	function byHand(line, corners, given) {
		const isFree = tool.mode === "free", isClosed = isFree || line.isClosed;
		const way = isClosed ? [...corners, corners[0]] : corners, isRound = tool.mode !== "corners" && way.length > 2;
		const bent = !isRound ? way : isFree ? smooth(way, true) : curved(way, isClosed);
		put(line, bent, isRound ? [[0, bent.length - 1]] : way.slice(1).map((_, i) => [i, i + 1]));
		const shape = getShape.apply(line, given);
		shape.spPr.setLn(null);
		shape.spPr.setFill(null);
		if (isClosed) {
			shape.spPr.geometry.AddPathCommand(6);
			shape.spPr.geometry.pathLst[0].setFill("norm");
		}
		shape.recalculate();
		return shape;
	}
	/** Gives a shape the form that was meant. Its box is right already. */
	function form(shape, meant) {
		if (PRESETS[meant["kind"]])
			shape.spPr.setGeometry(AscFormat.CreateGeometry(PRESETS[meant["kind"]]));
		else if (meant["kind"] === "polygon") {
			shape.spPr.geometry.AddPathCommand(6);
			shape.spPr.geometry.pathLst[0].setFill("norm");
		}
		shape.recalculate();
	}

	// ---- what is there already ----

	Daftar["hasInk"] = (api) => documentOf(api).HaveInks();
	Daftar["removeInk"] = (api) => api.asc_RemoveAllInks();

	/** The way of a stroke, inside of its own box. */
	function wayOf(shape) {
		const points = [];
		shape.spPr.geometry.pathLst[0].ArrPathCommand.forEach(function (step) {
			const last = points[points.length - 1];
			if (undefined !== step.X2)
				[0.25, 0.5, 0.75, 1].forEach((t) => points.push([[step.X0, step.X1, step.X2], [step.Y0, step.Y1, step.Y2]].map(([one, two, to], i) =>
					(1 - t) ** 3 * last[i] + 3 * (1 - t) ** 2 * t * one + 3 * (1 - t) * t * t * two + t ** 3 * to)));
			else if (undefined !== step.X)
				points.push([step.X, step.Y]);
		});
		return points;
	}
	const chosenInk = (api) => (documentOf(api).DrawingObjects.selectedObjects || []).filter((shape) => shape.isInk() && shape.spPr.geometry && !shape.group);
	Daftar["hasChosenInk"] = (api) => chosenInk(api).length > 0;

	/** Makes shapes of the chosen strokes. @returns {number} how many of them were like one */
	Daftar["inkToShapes"] = function (api, shapeOf) {
		const document = documentOf(api), found = chosenInk(api).map((shape) => [shape, shapeOf(wayOf(shape))]).filter(([, meant]) => meant);
		if (found.length)
			Daftar["inOneStep"](document, function () {
				found.forEach(([shape, meant]) => reform(shape, meant));
				document.Recalculate();
			});
		return found.length;
	};

	function reform(shape, meant) {
		if (PRESETS[meant["kind"]])
			return form(shape, meant);
		const points = meant["kind"] === "polygon" ? [...meant["points"], meant["points"][0]] : meant["points"];
		const [xs, ys] = [0, 1].map((k) => points.map((point) => point[k])), [left, top] = [Math.min(...xs), Math.min(...ys)], [wide, high] = [Math.max(...xs) - left, Math.max(...ys) - top];
		const geometry = new AscFormat.Geometry(), scaled = (value, from, size) => String(size > 0 ? Math.round((value - from) / size * 43200) : 0);
		geometry.AddPathCommand(0, undefined, meant["kind"] === "polygon" ? "norm" : "none", undefined, wide > 0 ? 43200 : 0, high > 0 ? 43200 : 0);
		geometry.AddRect("l", "t", "r", "b");
		points.forEach(([x, y], i) => geometry.AddPathCommand(i ? 2 : 1, scaled(x, left, wide), scaled(y, top, high)));
		if (meant["kind"] === "polygon")
			geometry.AddPathCommand(6);
		shape.spPr.setGeometry(geometry);
		shape.recalculate();
	}
})();
