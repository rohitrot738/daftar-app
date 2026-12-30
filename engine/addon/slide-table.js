// What the menu "table" of a presentation needs: how the table and its chosen cells look, in one piece, and other looks
// for them. It is like the one for documents (table-menu.js), but on a slide a table lies in a frame, all colours are
// fills, and what the engine puts on a table as a whole isn't in the file: here it goes to the cells.
// Compiled together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const POINT = 25.4 / 72; // mm
	const SOLID = 6; // the engine's number for a line without gaps
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;
	const controllerOf = (api) => presentationOf(api).GetCurrentController();

	/** What holds the table that is chosen, or that has the caret in it. null: there is none, or there are several */
	function frameOf(api) {
		const its = controllerOf(api), {tables} = its ? its.getSelectedObjectsByTypes(true) : {tables: []};
		return 1 === tables.length ? tables[0] : null;
	}

	const allCells = (table) => table.Content.flatMap((row) => row.Content);
	/** Runs an action that works on chosen cells. If there are none it is for the one at the caret, or for all when the table is chosen as a whole. */
	function withCells(api, frame, action) {
		const table = frame.graphicObject, isWritten = frame === AscFormat.getTargetTextObject(controllerOf(api));
		if (isWritten && table.IsCellSelection())
			return action();
		const {Selection: selection, CurCell: cell} = table, {Use, Type, Data} = selection;
		selection.Use = true;
		selection.Type = table_Selection_Cell;
		selection.Data = (isWritten ? [cell] : allCells(table).filter((one) => !isContinued(one))).map((one) => ({Row: one.Row.Index, Cell: one.Index}));
		try {
			return action();
		} finally {
			selection.Use = Use;
			selection.Type = Type;
			selection.Data = Data;
		}
	}
	const isContinued = (cell) => vmerge_Continue === cell.GetVMerge();
	const chosenCells = (table) => table.GetSelectionArray(false).map((place) => table.GetRow(place.Row).GetCell(place.Cell));
	const withJoined = (table) => table.GetSelectionArray(true).map((place) => table.GetRow(place.Row).GetCell(place.Cell)); // and those that go on in the next rows
	function chosenRows(table) {
		const {Start, End} = table.GetSelectedRowsRange();
		return table.Content.slice(Start, End + 1);
	}

	// ---- how it is ----

	/** What several cells have in common. undefined: not all of them are the same */
	const common = (values, isSame = (one, other) => one === other) => values.every((value) => isSame(value, values[0])) ? values[0] : undefined;
	const near = (one, other) => Math.abs(one - other) < 0.005;
	const hex = ({R, G, B}) => "#" + [R, G, B].map((part) => part.toString(16).padStart(2, "0")).join("");
	const fillOf = (text) => { const [r, g, b] = text.match(/[0-9a-f]{2}/gi).map((part) => parseInt(part, 16)); return AscFormat.CreateSolidFillRGB(r, g, b); };
	const isEmpty = (fill) => !fill || !fill.fill || Asc.c_oAscFill.FILL_TYPE_NOFILL === fill.fill.type;

	/** @returns {{kind: number, size: number, colour: string}|null} */
	function lineOf(frame, border) {
		if (!border || border.IsNone() || isEmpty(border.Unifill))
			return null;
		border.Unifill.check(frame.Get_Theme(), frame.Get_ColorMap());
		const {outline} = border;
		return {"kind": outline && AscFormat.isRealNumber(outline.prstDash) ? outline.prstDash : SOLID, "size": border.Size / POINT, "colour": hex(border.Unifill.getRGBAColor())};
	}
	const sameLine = (one, other) => one === other || Boolean(one && other) && one["kind"] === other["kind"] && near(one["size"], other["size"]) && one["colour"] === other["colour"];

	/** Where a cell is in the grid, and its lines. */
	function placed(cell) {
		const {Row: row, Index: index} = cell, left = row.GetCellInfo(index).StartGridCol, rows = row.Table.GetVMergeCount(index, row.Index);
		const last = rows > 1 ? row.Table.private_GetMergedCells(row.Index, left, cell.GetGridSpan()).pop() : cell;
		return {cell, top: row.Index, bottom: row.Index + rows, left, right: left + cell.GetGridSpan(), lines: {"top": cell.GetBorder(0), "right": cell.GetBorder(1), "bottom": last.GetBorder(2), "left": cell.GetBorder(3)}};
	}
	const meet = (from, to, otherFrom, otherTo) => from < otherTo && otherFrom < to;
	const BESIDE = {
		"top": (one, other) => other.bottom === one.top && meet(one.left, one.right, other.left, other.right), "bottom": (one, other) => BESIDE["top"](other, one),
		"left": (one, other) => other.right === one.left && meet(one.top, one.bottom, other.top, other.bottom), "right": (one, other) => BESIDE["left"](other, one)
	};
	/** The lines around the chosen cells and between them. Two cells have a line in common: what is seen is one of theirs. */
	function linesOf(frame, chosen) {
		const table = frame.graphicObject, all = allCells(table).filter((cell) => !isContinued(cell)).map(placed);
		const found = {"top": [], "bottom": [], "left": [], "right": [], "rows": [], "columns": []};
		const look = (side, opposite, name, inner) => all.filter(({cell}) => chosen.includes(cell)).forEach(function (one) {
			const others = all.filter((other) => BESIDE[side](one, other));
			if (!others.length)
				return found[name].push(one.lines[side]);
			others.forEach((other) => found[chosen.includes(other.cell) ? inner : name].push(table.private_ResolveBordersConflict(one.lines[side], other.lines[opposite], false, false)));
		});
		look("top", "bottom", "top", "rows");
		look("bottom", "top", "bottom", "rows");
		look("left", "right", "left", "columns");
		look("right", "left", "right", "columns");
		const line = (borders) => borders.length ? common(borders.map((border) => lineOf(frame, border)), sameLine) : null;
		return {
			"lines": {"top": line(found["top"]), "bottom": line(found["bottom"]), "left": line(found["left"]), "right": line(found["right"]), "rows": line(found["rows"]), "columns": line(found["columns"])},
			"hasRows": found["rows"].length > 0, "hasColumns": found["columns"].length > 0
		};
	}

	/** What cells are filled with: "fill" is like that of a shape, "shade" a colour or null for none. Neither of them: not all are the same. */
	function shadeOf(frame, cells) {
		const fills = cells.map((cell) => cell.Get_Shd().Unifill);
		if (fills.every(isEmpty))
			return {"shade": null, "fill": AscFormat.CreateAscFill(AscFormat.CreateNoFillUniFill())};
		if (!fills.every((fill) => !isEmpty(fill) && fill.IsIdentical(fills[0])))
			return {"shade": undefined, "fill": undefined};
		const [fill] = fills;
		fill.check(frame.Get_Theme(), frame.Get_ColorMap());
		return {"shade": Asc.c_oAscFill.FILL_TYPE_SOLID === fill.fill.type ? hex(fill.getRGBAColor()) : undefined, "fill": AscFormat.CreateAscFill(fill)};
	}

	/**
	 * All about the table that is chosen or that has the caret in it. What stands here for cells is about the chosen ones,
	 * the one at the caret, or all of them. Lengths are in mm, lines in points. null: there is no table
	 */
	Daftar["table"] = function (api) {
		const frame = frameOf(api), presentation = presentationOf(api);
		return frame && withCells(api, frame, function () {
			const table = frame.graphicObject, pr = table.Get_Props(), {TableLook: look} = table, cells = chosenCells(table);
			const {"lines": lines, "hasRows": hasRows, "hasColumns": hasColumns} = linesOf(frame, cells), {"shade": shade, "fill": fill} = shadeOf(frame, cells);
			const margins = cells.map((cell) => cell.GetMargins()), margin = (sideOf) => common(margins.map((one) => sideOf(one).W), near);
			return {
				"style": table.TableStyle,
				"look": {"header": look.FirstRow, "total": look.LastRow, "first": look.FirstCol, "last": look.LastCol, "rows": look.BandHor, "columns": look.BandVer},
				"shade": shade, "fill": fill, "borders": lines, "hasRows": hasRows, "hasColumns": hasColumns,
				"columnWidth": pr.ColumnWidth, "rowHeight": common(chosenRows(table).map((row) => row.Height), near),
				"vertical": common(cells.map((cell) => cell.Get_VAlign())), "direction": common(cells.map((cell) => cell.Get_TextDirection())),
				"margins": {"top": margin((one) => one.Top), "bottom": margin((one) => one.Bottom), "left": margin((one) => one.Left), "right": margin((one) => one.Right)},
				"width": frame.extX, "height": frame.extY, "keepsRatio": Boolean(frame.getNoChangeAspect()),
				"title": frame.getTitle() || "", "words": frame.getDescription() || "",
				"canMerge": presentation.CanMergeTableCells(), "canSplit": presentation.CanSplitTableCells()
			};
		});
	};

	// ---- other looks ----

	/** @param {{kind: number, size: number, colour: string}|null} line */
	function borderOf(line) {
		const border = new CDocumentBorder();
		border.Value = line ? border_Single : border_None;
		border.Size = line ? line["size"] * POINT : 0;
		if (!line)
			return border;
		border.Unifill = fillOf(line["colour"]);
		border.outline = new AscFormat.CLn(); // see slide-cells.js
		if (SOLID !== line["kind"])
			border.outline.setPrstDash(line["kind"]);
		return border;
	}
	/** The other way round than linesOf(). */
	function bordersOf(lines) {
		const its = {};
		if ("top" in lines) its.Top = borderOf(lines["top"]);
		if ("bottom" in lines) its.Bottom = borderOf(lines["bottom"]);
		if ("left" in lines) its.Left = borderOf(lines["left"]);
		if ("right" in lines) its.Right = borderOf(lines["right"]);
		if ("rows" in lines) its.InsideH = borderOf(lines["rows"]);
		if ("columns" in lines) its.InsideV = borderOf(lines["columns"]);
		return its;
	}
	/** @param {(now: CUniFill|null) => CUniFill} next  gets what a cell has now, from its design as well */
	const putFill = (table, next) => withJoined(table).forEach(function (cell) {
		const now = cell.Get_Shd().Unifill, fill = next(now ? now.createDuplicate() : null), colour = new CDocumentColor(255, 255, 255, false);
		cell.Set_Shd({Value: Asc.c_oAscShdClear, Color: colour, Fill: colour, Unifill: fill, ThemeFill: fill}); // "clear" also for none: the other kind would forget that there is none
	});

	// One function for each name that Daftar.table() has. They get the frame and the new value.
	const PUT = {
		"style": ({graphicObject: table}, id) => table.Set_Props({TableStyle: id}),
		"look": ({graphicObject: table}, look) => table.Set_Props({TableLook: {FirstRow: look["header"], LastRow: look["total"], FirstCol: look["first"], LastCol: look["last"], BandHor: look["rows"], BandVer: look["columns"]}}),
		"shade": ({graphicObject: table}, shade) => putFill(table, () => shade ? fillOf(shade) : AscFormat.CreateNoFillUniFill()),
		"fill": ({graphicObject: table}, fill) => putFill(table, (now) => AscFormat.CorrectUniFill(fill, now, 1)),
		"borders": ({graphicObject: table}, lines) => table.Set_Props({CellSelect: true, CellBorders: bordersOf(lines)}),
		"columnWidth": ({graphicObject: table}, width) => table.SetColumnWidth(width),
		"rowHeight": ({graphicObject: table}, height) => chosenRows(table).forEach((row) => row.SetHeight(height, Asc.linerule_AtLeast)),
		"vertical": ({graphicObject: table}, place) => table.Set_Props({CellsVAlign: place}),
		"direction": ({graphicObject: table}, direction) => table.Set_Props({CellsTextDirection: direction}),
		"margins": function ({graphicObject: table}, margins) {
			const change = {Flag: 2};
			if ("top" in margins) change.Top = margins["top"];
			if ("bottom" in margins) change.Bottom = margins["bottom"];
			if ("left" in margins) change.Left = margins["left"];
			if ("right" in margins) change.Right = margins["right"];
			table.Set_Props({CellMargins: change});
		},
		"width": (frame, width) => frame.resize(width, frame.extY),
		"height": (frame, height) => frame.resize(frame.extX, height),
		"keepsRatio": (frame, keeps) => frame.setNoChangeAspect(keeps || undefined),
		"title": (frame, title) => frame.setTitle(title),
		"words": (frame, words) => frame.setDescription(words)
	};

	/** @param {object} values  names and values like those that Daftar.table() has. All of them are one step to undo */
	Daftar["changeTable"] = (api, values) => Daftar["withPictures"](api, [values["fill"]], function () {
		const presentation = presentationOf(api), frame = frameOf(api);
		if (!frame)
			return;
		presentation.StartAction(AscDFH.historydescription_Presentation_TblApply);
		withCells(api, frame, () => Object.keys(values).forEach((name) => PUT[name](frame, values[name])));
		presentation.Check_GraphicFrameRowHeight(frame);
		controllerOf(api).updateConnectors(false);
		presentation.Recalculate();
		presentation.Document_UpdateInterfaceState();
		presentation.Document_UpdateSelectionState();
		presentation.FinalizeAction();
	});

	/** The designs for tables that the file has. @returns {{id: string, name: string}[]} */
	Daftar["tableStyles"] = (api) => presentationOf(api).GetAllTableStyles().map((style) => ({"id": style.GetId(), "name": style.GetName()}));

	/** A little picture of a design, with the parts of it that the chosen table shows. @returns {string} its address */
	Daftar["tableStylePicture"] = function (api, id) {
		const frame = frameOf(api), painter = new AscCommon.CTableStylesPreviewGenerator(presentationOf(api));
		if (frame)
			painter.TableLook = frame.graphicObject.TableLook;
		return painter.GetPreview(presentationOf(api).globalTableStyles.Get(id)).image;
	};
})();
