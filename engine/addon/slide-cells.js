// The lines around the cells of a table on a slide, and letters that stand in them. The engine knows a line by its colour
// and width alone: a dashed or double one was saved as a plain one. And of the seven ways in which letters can stand it
// knows three. Here a line keeps the rest of what its file says about it, and its dashes are seen. The file also says how
// large the table is as a whole, which the engine never changed: with another row it still had the size it had before.
// Compiled together with presentations.
(function () {
	const Border = CDocumentBorder.prototype, Line = AscFormat.CLn.prototype;

	// ---- what else a line has: its dashes, whether it is a double one, its corners ----

	const fillBorder = Line.fillDocumentBorder;
	Line.fillDocumentBorder = function (border) {
		fillBorder.apply(this, arguments);
		border.outline = this; // nobody changes it
	};
	/** The line of a border as a shape would have it. */
	function lineOf(border) {
		const line = border.outline ? border.outline.createDuplicate() : new AscFormat.CLn();
		line.Fill = border.IsNone() ? AscFormat.CreateNoFillUniFill() : border.Unifill;
		line.w = AscFormat.isRealNumber(border.Size) ? border.Size * 36000 >> 0 : null;
		return line;
	}
	const looks = ({outline}) => outline ? [outline.prstDash, outline.cmpd, outline.cap].join() : "";
	const isSame = (one, other) => looks(one) === looks(other);

	const copy = Border.Copy, takeFrom = Border.Set_FromObject, isEqual = Border.IsEqual, compare = Border.Compare;
	Border.Copy = function () {
		const result = copy.apply(this, arguments);
		result.outline = this.outline;
		return result;
	};
	Border.Set_FromObject = function (other) {
		takeFrom.apply(this, arguments);
		this.outline = other.outline;
	};
	Border.IsEqual = function (other) {
		return isEqual.call(this, other) && isSame(this, other);
	};
	Border.Compare = function (other) {
		return compare.call(this, other) && isSame(this, other);
	};

	const Table = CTable.prototype, compareSome = Table.Internal_CompareBorders2, areSame = Table.Internal_CompareBorders3;
	Table.Internal_CompareBorders2 = function (one, other) { // what several borders have in common
		const result = compareSome.apply(this, arguments);
		if (isSame(one, other))
			result.outline = one.outline;
		else
			result.Value = undefined;
		return result;
	};
	Table.Internal_CompareBorders3 = function (one, other) {
		return areSame.apply(this, arguments) && isSame(one, other);
	};
	const Cell = CTableCell.prototype, setBorder = Cell.Set_Border;
	Cell.Set_Border = function (border, side) {
		setBorder.apply(this, arguments);
		const {Top, Right, Bottom, Left} = this.Pr.TableCellBorders, now = [Top, Right, Bottom, Left][side];
		if (border && now)
			now.outline = border.outline;
	};

	// ---- how dashes are drawn ----

	/** Calls draw(from, to) for each dash between two places. */
	function dashes(border, size, from, to, draw) {
		const pattern = border.outline && AscCommon.DashPatternPresets[border.outline.prstDash];
		if (!pattern || !size)
			return false;
		for (let i = 0, at = from; at < to; ++i) {
			const next = at + pattern[i % pattern.length] * size;
			if (i % 2 === 0)
				draw(at, Math.min(next, to));
			at = next;
		}
		return true;
	}

	// The engine asks for the colour of a border right before it draws it.
	let drawn = null;
	const getColour = Border.Get_Color2;
	Border.Get_Color2 = function () {
		drawn = this;
		return getColour.apply(this, arguments);
	};
	const withDashes = (draw) => function (graphics) {
		const {drawVerLine, drawHorLineExt} = graphics;
		graphics.drawVerLine = (align, x, from, to, size) => dashes(drawn, size, from, to, (from, to) => drawVerLine.call(graphics, align, x, from, to, size))
			|| drawVerLine.call(graphics, align, x, from, to, size);
		graphics.drawHorLineExt = (align, y, from, to, size, left, right) => dashes(drawn, size, from, to, (from, to) => graphics.drawHorLine(align, y, from, to, size))
			|| drawHorLineExt.call(graphics, align, y, from, to, size, left, right);
		try {
			return draw.apply(this, arguments);
		} finally {
			delete graphics.drawVerLine;
			delete graphics.drawHorLineExt;
		}
	};
	Table.private_DrawRowOuterBorder = withDashes(Table.private_DrawRowOuterBorder);
	Table.private_DrawCellsBorders = withDashes(Table.private_DrawCellsBorders);

	// ---- letters that stand ----

	const {TBRL, LRTB, BTLR} = Asc.c_oAscCellTextDirection, DIRECTION = 5; // the kind of this attribute
	const WAYS = [TBRL, LRTB, TBRL, TBRL, BTLR, BTLR, TBRL]; // how the engine shows those of a file
	const NEW = {[TBRL]: 3, [LRTB]: 1, [BTLR]: 4}; // PowerPoint's own names for turned letters
	/** The number that the file had, as long as nobody turned the letters. Looks.js carries it. */
	function wayOf({TextDirection: direction, carried}) {
		const found = carried && carried.attributes.find(([kind]) => DIRECTION === kind);
		return found && WAYS[found[1]] === direction ? found[1] : NEW[direction];
	}

	// ---- how large it is ----

	/** The widths of the columns and the heights of the rows. */
	const sizes = (table) => [...table.TableGrid, ...table.Content.map((row) => AscCommon.GetTableRowHeight(row))].join();
	function teachReader(reader) {
		const readFrame = reader.ReadGrFrame;
		reader.ReadGrFrame = function () {
			const frame = readFrame.apply(this, arguments);
			if (frame && frame.graphicObject)
				frame.sizesInFile = sizes(frame.graphicObject);
			return frame;
		};
	}
	/** Writes a table with the size it has now. One that nobody made larger or smaller keeps what its file said. */
	function withSize(frame, write) {
		const {graphicObject: table, spPr, extX, extY} = frame, xfrm = spPr && spPr.xfrm;
		if (!table || !xfrm || !extX || !extY || frame.sizesInFile === sizes(table))
			return write();
		const {extX: width, extY: height} = xfrm;
		xfrm.extX = extX;
		xfrm.extY = extY;
		try {
			return write();
		} finally {
			xfrm.extX = width;
			xfrm.extY = height;
		}
	}

	// ---- the reader and the writer ----

	function teachWriter(writer) {
		const writeFrame = writer.WriteGrFrame;
		writer.WriteGrFrame = function (frame) {
			return withSize(frame, () => writeFrame.call(this, frame));
		};
		writer.WriteTableCellBorder = (border) => writer.WriteLn(lineOf(border));
		const writeDesign = writer.WriteTableCellBorderLineStyle;
		writer.WriteTableCellBorderLineStyle = function (border) {
			if (border.IsNone() || !border.outline || !border.Unifill)
				return writeDesign.call(this, border);
			writer.StartRecord(0);
			writer.WriteLn(lineOf(border));
			writer.EndRecord();
		};
		const writeCell = writer.WriteTableCell;
		writer.WriteTableCell = function (cell) {
			const {_WriteUChar1: write} = writer;
			if (AscFormat.isRealNumber(cell.Pr.TextDirection))
				writer._WriteUChar1 = function (kind, value) {
					if (DIRECTION === kind) { // the first one with this kind, before the text
						writer._WriteUChar1 = write;
						value = wayOf(cell.Pr);
					}
					write.call(writer, kind, value);
				};
			writeCell.apply(this, arguments);
			writer._WriteUChar1 = write;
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
