// The converter hands over more about letters, paragraphs, tables and pages than the engine knows: a glow, letters that are
// drawn narrower, a grid for the lines of a page, a table that runs from right to left. The engine would skip it, and the
// saved file would not have it any more. Here it stays as it came, with the properties that it belongs to and their copies.
// Compiled together with the engine.
(function () {
	// The converter's numbers. What it reads back in a wrong way, like recorded changes of cells, is not among them.
	const OF_LETTERS = [44, 45, 47, 48, 50, 51, 52, 53, 54, 55, 56]; // width, grid, kinds of digits, shadow, reflection, glow, 3-D, kerning
	const OF_PARAGRAPHS = [46]; // grid
	const OF_TABLES = [22]; // from right to left
	const OF_CELLS = [12, 14]; // as low as its text, text as wide as the cell
	const OF_PAGES = [14, 15]; // grid, from right to left

	/** A function of a reader that also keeps these. ownerOf(reader, arguments) says to what they belong. */
	const reading = (read, types, ownerOf) => function (type, length) {
		if (types.indexOf(type) < 0)
			return read.apply(this, arguments);
		const owner = ownerOf(this, arguments), bytes = [];
		while (bytes.length < length)
			bytes.push(this.stream.GetUChar());
		owner.unknown = (owner.unknown || []).concat({type, bytes});
		return c_oSerConstants.ReadOk;
	};

	/** A function of a writer that writes them back, before all others. The lists of letters, paragraphs and cells also say of what kind a length is. */
	const writing = (write, saysKind) => function (owner) {
		(owner.unknown || []).forEach(({type, bytes}) => {
			this.memory.WriteByte(type);
			if (saysKind)
				this.memory.WriteByte(c_oSerPropLenType.Variable);
			this.memory.WriteLong(bytes.length);
			bytes.forEach((byte) => this.memory.WriteByte(byte));
		});
		return write.apply(this, arguments);
	};

	const third = (reader, all) => all[2];
	const TableReader = Binary_tblPrReader.prototype, TableWriter = Binary_tblPrWriter.prototype;
	TableReader.Read_tblPr = reading(TableReader.Read_tblPr, OF_TABLES, third);
	TableReader.Read_CellPr = reading(TableReader.Read_CellPr, OF_CELLS, third);
	TableWriter.WriteTblPr = writing(TableWriter.WriteTblPr, false);
	TableWriter.WriteCellPr = writing(TableWriter.WriteCellPr, true);

	const LettersReader = Binary_rPrReader, LettersWriter = Binary_rPrWriter;
	Binary_rPrReader = function () {
		LettersReader.apply(this, arguments);
		this.ReadContent = reading(this.ReadContent, OF_LETTERS, (reader) => reader.rPr);
	};
	Binary_rPrWriter = function () {
		LettersWriter.apply(this, arguments);
		this.Write_rPr = writing(this.Write_rPr, true);
	};

	const ParagraphReader = Binary_pPrReader, ParagraphWriter = Binary_pPrWriter;
	Binary_pPrReader = function () {
		ParagraphReader.apply(this, arguments);
		this.ReadContent = reading(this.ReadContent, OF_PARAGRAPHS, (reader) => reader.pPr);
		this.Read_SecPr = reading(this.Read_SecPr, OF_PAGES, third);
	};
	Binary_pPrWriter = function () {
		ParagraphWriter.apply(this, arguments);
		this.Write_pPr = writing(this.Write_pPr, true);
		this.WriteSectPr = writing(this.WriteSectPr, false);
	};

	[CTextPr, CParaPr, CTablePr, CTableCellPr].forEach((Properties) => {
		const its = Properties.prototype, copy = its.Copy, set = its.Set_FromObject;
		its.Copy = function () {
			const result = copy.apply(this, arguments);
			result.unknown = this.unknown;
			return result;
		};
		its.Set_FromObject = function (other) {
			set.apply(this, arguments);
			this.unknown = other.unknown;
		};
	});
})();
