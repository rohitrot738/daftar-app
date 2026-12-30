// Kinds of lines that the engine does not draw: double, dashed, waves, and the little pictures around a page. It shows
// all of them as single ones, and would also save them so. Here they stay what they were until somebody gives another line,
// and double, dotted and dashed ones are seen as such in tables and around pages.
// Compiled together with the engine.
(function () {
	const Daftar = window["Daftar"];
	const Border = AscWord.CBorder.prototype;
	const setValue = Border.setValue, getValue = Border.getValue, copyBorder = Border.Copy, takeFrom = Border.Set_FromObject;
	Border.setValue = function (kind) {
		setValue.call(this, kind);
		this.lineKind = this.IsNone() ? undefined : kind;
	};
	Border.getValue = function () {
		return this.IsNone() || undefined === this.lineKind ? getValue.call(this) : this.lineKind;
	};
	Border.Copy = function () {
		const result = copyBorder.apply(this, arguments);
		result.lineKind = this.lineKind;
		return result;
	};
	Border.Set_FromObject = function (other) {
		takeFrom.apply(this, arguments);
		this.lineKind = other.lineKind;
	};

	const isEqual = Border.IsEqual, compare = Border.Compare; // the second one is for the borders of pages
	Border.IsEqual = function (other) {
		return isEqual.call(this, other) && this.lineKind === other.lineKind;
	};
	Border.Compare = function (other) {
		return compare.call(this, other) && this.lineKind === other.lineKind;
	};

	// ---- in tables ----

	const compareSome = CTable.prototype.Internal_CompareBorders2; // what several borders have in common
	CTable.prototype.Internal_CompareBorders2 = function (one, other) {
		const result = compareSome.apply(this, arguments);
		if (one.lineKind === other.lineKind)
			result.lineKind = one.lineKind;
		else
			result.Value = undefined;
		return result;
	};
	const isSame = CTable.prototype.Internal_CompareBorders3;
	CTable.prototype.Internal_CompareBorders3 = function (one, other) {
		return isSame.apply(this, arguments) && one.lineKind === other.lineKind;
	};
	const Cell = CTableCell.prototype, setBorder = Cell.Set_Border;
	Cell.Set_Border = function (border, side) {
		setBorder.apply(this, arguments);
		const now = [this.Pr.TableCellBorders.Top, this.Pr.TableCellBorders.Right, this.Pr.TableCellBorders.Bottom, this.Pr.TableCellBorders.Left][side];
		if (border && now)
			now.lineKind = border.lineKind;
	};

	// ---- how they are drawn ----

	const {double, dotted, dashed} = AscWord.BorderType;
	const PATTERN = {[dotted]: [1, 1], [dashed]: [4, 3]}; // how long, in widths of the line, and the room after it
	/**
	 * Draws a line of this kind.
	 * @param {(shift: number, from: number, to: number, isPiece: boolean) => void} line  draws a single one, moved to its side
	 */
	Daftar["drawLine"] = function (kind, size, from, to, line) {
		if (double === kind)
			return [-size, size].forEach((shift) => line(shift, from, to, false));
		if (!PATTERN[kind])
			return line(0, from, to, false);
		const [long, room] = PATTERN[kind].map((part) => part * size), count = Math.max(1, Math.round((to - from) / (long + room))), step = (to - from) / count;
		for (let i = 0; i < count; ++i)
			line(0, from + i * step, from + i * step + long, true);
	};

	// The engine asks for the colour of a border right before it draws it.
	let drawn = null;
	const getColour = Border.Get_Color2;
	Border.Get_Color2 = function () {
		drawn = this;
		return getColour.apply(this, arguments);
	};
	const withKinds = (draw) => function (graphics) {
		const {drawVerLine, drawHorLineExt} = graphics;
		graphics.drawVerLine = (align, x, y0, y1, size) => Daftar["drawLine"](drawn.getValue(), size, y0, y1, (shift, from, to) => drawVerLine.call(graphics, align, x + shift, from, to, size));
		graphics.drawHorLineExt = (align, y, x0, x1, size, left, right) => Daftar["drawLine"](drawn.getValue(), size, x0, x1, (shift, from, to, isPiece) => isPiece ?
			graphics.drawHorLine(align, y + shift, from, to, size) : drawHorLineExt.call(graphics, align, y + shift, from, to, size, left, right));
		try {
			return draw.apply(this, arguments);
		} finally {
			delete graphics.drawVerLine;
			delete graphics.drawHorLineExt;
		}
	};
	CTable.prototype.private_DrawRowOuterBorder = withKinds(CTable.prototype.private_DrawRowOuterBorder);
	CTable.prototype.private_DrawCellsBorders = withKinds(CTable.prototype.private_DrawCellsBorders);

	// ---- around a page ----

	const Reader = Binary_pPrReader;
	Binary_pPrReader = function () {
		Reader.apply(this, arguments);
		const read = this.Read_pgBorder;
		this.Read_pgBorder = function (type, length, border) {
			if (c_oSerPageBorders.Val === type)
				border.setValue(this.stream.GetLongLE());
			else if (c_oSerPageBorders.Shadow === type)
				border.hasShadow = this.stream.GetBool();
			else if (c_oSerPageBorders.Frame === type)
				border.isFrame = this.stream.GetBool();
			else
				return read.apply(this, arguments);
			return c_oSerConstants.ReadOk;
		};
	};

	const Writer = Binary_pPrWriter;
	Binary_pPrWriter = function () {
		Writer.apply(this, arguments);
		const write = this.WritePgBorder, memory = this.memory;
		this.WritePgBorder = function (border) {
			write.apply(this, arguments);
			// The converter takes the last one of a kind.
			memory.WriteByte(c_oSerPageBorders.Val);
			memory.WriteByte(c_oSerPropLenType.Long);
			memory.WriteLong(border.getValue());
			[[c_oSerPageBorders.Shadow, border.hasShadow], [c_oSerPageBorders.Frame, border.isFrame]].forEach(([type, is]) => {
				if (undefined === is)
					return;
				memory.WriteByte(type);
				memory.WriteByte(c_oSerPropLenType.Byte);
				memory.WriteBool(is);
			});
		};
	};
})();
