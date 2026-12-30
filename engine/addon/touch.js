// Fingers are less exact than the mouse the engine was made for. Around the handles of chosen text, of
// chosen cells and of a chosen box it keeps 20 to 25 px for dragging them. A finger that goes down there
// moves the handle to it at once, a tap is swallowed, and one that trembles by some pixels already
// resizes the box or no longer counts as a double tap. Here a finger drags only when it moves away
// from where it went down. Until then it is one that taps.
// Compiled together with each editor.
(function () {
	const TREMBLE = 10, NEAR = 12; // px
	const TWICE = 300, BESIDE = 24; // ms and px between the two taps of a double tap
	const Mode = AscCommon.MobileTouchMode;
	const mouse = AscCommon.global_mouseEvent;
	const isSheet = !AscCommon.CMobileTouchManager;
	const manager = (isSheet ? AscCommonExcel : AscCommon).CMobileTouchManager.prototype;
	const start = manager.onTouchStart, move = manager.onTouchMove, end = manager.onTouchEnd;
	const isAtHandle = manager.CheckSelectTrack, isOnBox = manager.CheckObjectTrack;

	let down = null; // the finger that went down, until it moves away from there
	let drags = false; // from now on
	let canDrag = false; // a handle or a chosen box is under the finger
	let handle = Infinity; // how far away the handle of the chosen text or cells is
	let left = null; // the finger that is down when the engine does nothing more with it

	function place(finger) {
		return {x: (finger.pageX * AscCommon.AscBrowser.zoom) >> 0, y: (finger.pageY * AscCommon.AscBrowser.zoom) >> 0};
	}

	// The engine asks these two when a finger goes down. They set the mode in which it drags at once.
	manager.CheckSelectTrack = function () {
		// The two handles of a short word are closer together than a finger is wide: this finds the nearer one.
		const zone = this.TrackTargetEps;
		for (let near = 1; near <= zone && Infinity === handle; ++near) {
			this.TrackTargetEps = near;
			if (isAtHandle.call(this))
				handle = near;
		}
		this.TrackTargetEps = zone;
		return Infinity !== handle && wait(this);
	};

	manager.CheckObjectTrack = function () {
		return isOnBox.call(this) && wait(this);
	};

	function wait(touch) {
		canDrag = true;
		if (!drags)
			touch.Mode = Mode.None; // like a finger that scrolls or taps
		return true;
	}

	// The engine counts clicks by the time at which it hears of them. When it is busy it hears of the second one late.
	let lastStart = 0;

	manager.onTouchStart = function (e) {
		if (0 < mouse.LastClickTime)
			mouse.LastClickTime = Date.now() - (e.timeStamp - lastStart);
		lastStart = e.timeStamp;
		if (this.delegate.IsReader())
			return start.call(this, e);
		canDrag = false;
		left = null;
		handle = Infinity;
		const result = start.call(this, e);
		down = Mode.Scroll !== this.Mode ? null : {
			event: e, at: place(e.touches ? e.touches[0] : e), canDrag: canDrag, handle: handle,
			rests: false, clicks: mouse.ClickCount
		};
		return result;
	};

	manager.onTouchMove = function (e) {
		if (left)
			return AscCommon.stopEvent(e);
		if (down) {
			const now = place(e.touches ? e.touches[0] : e);
			if (Math.abs(now.x - down.at.x) > TREMBLE || Math.abs(now.y - down.at.y) > TREMBLE) {
				const first = down;
				down = null;
				if (first.canDrag) {
					forgetClicks();
					this.Mode = Mode.None;
					handle = Infinity;
					drags = true;
					start.call(this, first.event);
					drags = false;
				}
			} else if (down.canDrag) {
				return AscCommon.stopEvent(e);
			}
		}
		return move.call(this, e);
	};

	manager.onTouchEnd = function (e) {
		const tap = down;
		if (tap && tap.rests)
			leave(this);
		down = null;
		let now = null;
		if (left) {
			left = null;
			this.Mode = isSheet ? Mode.Zoom : Mode.None; // for the engine the end of this shows no keyboard
		} else if (tap) {
			now = place(e.changedTouches ? e.changedTouches[0] : e);
			follow(this.delegate, now, tap.clicks);
			mouse.LastX = now.x + shift.x;
			mouse.LastY = now.y + shift.y;
			mouse.LastClickTime = Date.now() - (e.timeStamp - tap.event.timeStamp);
			mouse.ClickCount = tap.clicks;
		}
		const result = end.call(this, e);
		if (now) {
			mouse.LastX = now.x; // the next tap is at the same place of the screen again
			mouse.LastY = now.y;
		} else {
			first = null;
		}
		shift = {x: 0, y: 0};
		if (isSheet)
			countTaps(this, tap, e);
		return result;
	};

	// The keyboard that comes with the first of two taps takes room, and the file moves. The second tap is still
	// for the place in the file where the first one was.
	let first = null; // {file, x, y}: a place in the file, and where it was on the screen
	let shift = {x: 0, y: 0}; // how far away that is now

	function follow(delegate, now, clicks) {
		if (isSheet || delegate.IsNativeViewer()) // a PDF has no keyboard
			return;
		const onScreen = function (file) { return delegate.ConvertCoordsToCursor(file.X, file.Y, file.Page, true); };
		if (0 === clicks) {
			const file = delegate.ConvertCoordsFromCursor(now.x, now.y), at = onScreen(file);
			first = {file: file, x: at.X, y: at.Y};
		} else if (first) {
			const at = onScreen(first.file);
			if (!at.Error)
				shift = {x: at.X - first.x, y: at.Y - first.y};
		}
	}

	if (!isSheet) {
		const editor = AscCommon.CMobileDelegateEditor.prototype;
		const press = editor.Drawing_OnMouseDown, release = editor.Drawing_OnMouseUp;
		editor.Drawing_OnMouseDown = function (e) { return press.call(this, moved(e)); };
		editor.Drawing_OnMouseUp = function (e) { return release.call(this, moved(e)); };
	}

	function moved(e) {
		const zoom = AscCommon.AscBrowser.zoom;
		return 0 === shift.x && 0 === shift.y ? e : {pageX: e.pageX + shift.x / zoom, pageY: e.pageY + shift.y / zoom, target: e.target};
	}

	function leave(touch) {
		if (!down)
			return;
		touch.Mode = Mode.None;
		left = down;
		down = null;
	}

	/**
	 * A finger rests where it went down. A handle or a chosen box may still be dragged afterwards, else
	 * the engine does nothing more with this finger.
	 * @param {boolean} isOnChosen  whether something that is chosen lies under the finger
	 * @returns {boolean} whether that stays chosen
	 */
	manager.rest = function (isOnChosen) {
		const stays = isOnChosen || (!!down && down.handle <= NEAR);
		if (stays && down && down.canDrag)
			down.rests = true;
		else
			leave(this);
		return stays;
	};

	/** The finger that rests has only tapped. */
	manager.takeAsTap = function () {
		down = down || left;
		left = null;
		if (!down)
			return;
		down.rests = false;
		this.Mode = Mode.Scroll;
	};

	function forgetClicks() {
		mouse.ClickCount = 0;
		mouse.LastClickTime = -1;
	}

	// Two taps open a cell. The engine waits for the browser to tell of them, which older ones do not and
	// a slow phone does late, when someone writes in the cell already.
	let before = null, lastEnd = 0;

	function countTaps(touch, tap, e) {
		lastEnd = Date.now();
		const isSecond = tap && !tap.rests && before && tap.event.timeStamp - before.end < TWICE &&
			Math.abs(tap.at.x - before.at.x) < BESIDE && Math.abs(tap.at.y - before.at.y) < BESIDE;
		before = tap && !tap.rests && !isSecond ? {at: tap.at, end: e.timeStamp} : null;
		if (isSecond)
			doubleClick.call(touch.Api.wb.controller, e.changedTouches ? e.changedTouches[0] : e);
	}

	const controller = isSheet ? AscCommonExcel.asc_CEventsController.prototype : {};
	const doubleClick = controller._onMouseDblClick;
	controller._onMouseDblClick = function (event) {
		return Date.now() - lastEnd < 1000 ? false : doubleClick.call(this, event);
	};

	// Cells are moved by cutting and pasting them. For the engine a finger that wants to scroll drags them
	// to another place, because in rows of 19 px it is nearly always at an edge of what is chosen.
	if (isSheet)
		manager.CheckSelectTrackObject = function () { return false; };

	// In a title or a list of a slide the engine wants the finger on a line of the text, and those
	// are some millimetres high on a phone. The whole box belongs to its text.
	const hitInTextRect = AscFormat.CShape.prototype.hitInTextRect;
	AscFormat.CShape.prototype.hitInTextRect = function (x, y) {
		return hitInTextRect.call(this, x, y) ||
			(this.isPlaceholder() && !this.isEmptyPlaceholder() && this.hitInTextRectWord(x, y));
	};

	// A finger is on the chosen text when it is not further away from it than half a line.
	function isOn(bounds, X, Y) {
		const first = bounds.Start, last = bounds.End, half = first.H / 2;
		return X > Math.min(first.X, last.X) - half && X < Math.max(first.X + first.W, last.X + last.W) + half &&
			Y > first.Y - half && Y < last.Y + last.H + half;
	}

	// The borders of a table, and the engine's handles for them, are closer to each other than a
	// finger is wide: taps on the text beside them made columns narrow. A tap at the edge of a table
	// or a cell chose whole columns, rows and cells, whose text the next letter replaced.
	const hitInBorder = CTable.prototype.private_CheckHitInBorder;
	CTable.prototype.private_CheckHitInBorder = function () {
		const hit = hitInBorder.apply(this, arguments);
		hit.Border = -1;
		hit.RowSelection = hit.ColumnSelection = hit.CellSelection = false;
		return hit;
	};
	Object.defineProperties(manager, {
		TableTrackEnabled: {get: () => false, set: () => {}},
	});

	// Two taps on a word also take the space after it, which would be gone after typing another word.
	// And two taps beside the text take the nearest word, though they are only for the caret: the
	// next letter would replace that word.
	const setEnd = Paragraph.prototype.Selection_SetEnd;
	Paragraph.prototype.Selection_SetEnd = function (X, Y, CurPage, MouseEvent, bTableBorder) {
		setEnd.call(this, X, Y, CurPage, MouseEvent, bTableBorder);
		if (!this.Selection.Use || !MouseEvent.ClickCount || 0 !== MouseEvent.ClickCount % 2 || this.GetPlaceHolderObject())
			return;
		const from = this.Get_ParaContentPos(true, true);
		const word = new CParagraphSearchPos();
		word.SetTrimSpaces(true);
		this.Get_WordEndPos(word, from);
		if (word.Found)
			this.Set_SelectionContentPos(from, word.Pos);
		if (!isOn(this.GetSelectionBounds(), X, Y))
			this.RemoveSelection();
	};
})();
