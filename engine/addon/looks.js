// The converter hands over more about shapes, letters and tables of drawings and slides than the engine knows: a shadow of
// letters, depth, a cell crossed out, a table that runs from right to left. The engine would skip it, and the saved file
// would not have it any more. Here it stays as it came, with what it belongs to and its copies. The same for Word's own
// letters and pages is in unknown.js. Compiled together with each editor.
(function () {
	// A record: the length of all, a mark, attributes (a kind and a value) up to another mark, and records within it, each
	// with its kind and length. "texts" and "numbers" are the kinds of attributes that are longer than one byte.
	const LETTERS = {texts: [0, 3, 10], numbers: [2, 8, 14, 15, 17],
		attributes: [8, 9, 11, 12], // kerning, digits in upright lines, no spelling, the same height
		records: [2, 6, 8, 9, 10, 11]}; // effects, font of symbols, a link under the mouse, right to left, colour of the line below
	const PARAGRAPH = {texts: [], numbers: [1, 5, 7, 8, 9], attributes: [2, 3, 4, 6], records: []}; // where a line may end
	const BODY = {texts: [], numbers: [0, 3, 8, 9, 10, 11, 13, 15], attributes: [], records: [2, 3]}; // depth
	const SHAPE = {texts: [], numbers: [], attributes: [], records: [5, 6]}; // depth
	const GROUP = {texts: [], numbers: [], attributes: [], records: [2, 3]}; // effects, depth
	const TABLE = {texts: [0], numbers: [], attributes: [1], records: []}; // from right to left
	const CELL = {texts: [], numbers: [0, 1, 2, 3], attributes: [4, 5, 7], records: [4, 5, 7]}; // in the middle, standing letters, lines across, depth
	const CHANGE = {texts: [], numbers: [1, 2], attributes: [3], records: [0]}; // of slides: how fast and in what way one follows the other

	/** What is in the record at this place of the stream and is among the kept kinds: {attributes, records}, or undefined. */
	function pick(stream, kinds) {
		const end = stream.cur + stream.GetULong() + 4, attributes = [], records = [];
		if (stream.cur >= end)
			return undefined;
		stream.Skip2(1);
		for (;;) {
			const from = stream.cur, kind = stream.GetUChar();
			if (AscCommon.g_nodeAttributeEnd === kind || stream.cur >= end)
				break;
			stream.Skip2(kinds.texts.indexOf(kind) >= 0 ? 2 * stream.GetULong() : kinds.numbers.indexOf(kind) >= 0 ? 4 : 1);
			if (kinds.attributes.indexOf(kind) >= 0)
				attributes.push(stream.data.slice(from, stream.cur));
		}
		while (stream.cur < end) {
			const from = stream.cur, kind = stream.GetUChar(), length = stream.GetULong();
			stream.Skip2(length);
			if (length && kinds.records.indexOf(kind) >= 0)
				records.push(stream.data.slice(from, stream.cur));
		}
		return attributes.length || records.length ? {attributes, records} : undefined;
	}

	/** A function of a reader that also keeps these. ownerOf(result, arguments) says to what they belong. */
	const reading = (reader, read, kinds, ownerOf) => function () {
		const stream = reader.stream, from = stream.cur;
		const result = read.apply(this, arguments), end = stream.cur, owner = ownerOf(result, arguments);
		if (owner) {
			stream.Seek2(from);
			owner.carried = pick(stream, kinds);
			stream.Seek2(end);
		}
		return result;
	};

	/** Puts them into the record that begins at this place of the writer with its first mark, and ends at the other one. */
	function put(writer, from, to, {attributes, records}) {
		const rest = writer.data.slice(from + 1, to), after = writer.data.slice(to, writer.GetCurPosition());
		writer.Seek(from + 1);
		[...attributes, rest, ...records, after].forEach((bytes) => writer.WriteBuffer(bytes, 0, bytes.length));
	}

	/** A function of a writer that writes them back. */
	const writing = (writer, write, ownerOf) => function (what) {
		const from = writer.GetCurPosition();
		write.apply(this, arguments);
		const owner = what && ownerOf(what);
		if (owner && owner.carried && writer.GetCurPosition() > from)
			put(writer, from, writer.GetCurPosition(), owner.carried);
	};

	/** The properties of a cell are followed by its text, and their length stands before them. */
	const writingCell = (writer, write) => function (cell) {
		const from = writer.GetCurPosition(), before = 5;
		write.apply(this, arguments);
		const carried = cell.Pr.carried;
		if (!carried)
			return;
		const {data} = writer, length = data[from + 1] | data[from + 2] << 8 | data[from + 3] << 16 | data[from + 4] << 24;
		const added = [...carried.attributes, ...carried.records].reduce((sum, bytes) => sum + bytes.length, 0);
		put(writer, from + before, from + before + length, carried);
		const end = writer.GetCurPosition();
		writer.Seek(from + 1);
		writer.WriteULong(length + added);
		writer.Seek(end);
	};

	const itself = (what) => what, first = (result, all) => all[0];

	let ofMaster = false;
	const readingMaster = (read) => function () {
		ofMaster = true;
		try {
			return read.apply(this, arguments);
		} finally {
			ofMaster = false;
		}
	};

	/** How a slide follows the one before it: the engine makes a fade of what it does not know. */
	const readingChange = (reader, read) => function () {
		if (ofMaster) // the engine takes the list of its layouts for this
			return read.apply(this, arguments);
		const from = reader.stream.cur, change = read.apply(this, arguments), {stream} = reader, end = stream.cur;
		stream.Seek2(from);
		const carried = pick(stream, CHANGE);
		if (carried && carried.records.length) {
			const names = [], values = [], [record] = carried.records;
			const name = change.fillXmlParams(names, values) || '';
			// The name in the record: after its kind, its length, a mark, the kind of the attribute and how long the name is.
			const own = String.fromCharCode(...new Uint16Array(record.slice(11, 11 + 2 * record[7]).buffer));
			if (own !== name)
				change.carried = carried;
		}
		stream.Seek2(end);
		return change;
	};

	function teachReader(reader) {
		reader.ReadRunProperties = reading(reader, reader.ReadRunProperties, LETTERS, itself);
		reader.ReadTextParagraphPr = reading(reader, reader.ReadTextParagraphPr, PARAGRAPH, itself);
		reader.CorrectBodyPr = reading(reader, reader.CorrectBodyPr, BODY, first);
		reader.ReadSpPr = reading(reader, reader.ReadSpPr, SHAPE, first);
		reader.ReadGrSpPr = reading(reader, reader.ReadGrSpPr, GROUP, first);
		reader.ReadTablePr = reading(reader, reader.ReadTablePr, TABLE, (result) => result.props);
		reader.ReadCellProps = reading(reader, reader.ReadCellProps, CELL, first);
		if (Asc['CAscSlideTransition']) {
			reader.ReadTransition = readingChange(reader, reader.ReadTransition);
			reader.ReadSlideMaster = readingMaster(reader.ReadSlideMaster);
		}
	}

	function teachWriter(writer) {
		writer.WriteRunProperties = writing(writer, writer.WriteRunProperties, itself);
		writer.WriteTextParagraphPr = writing(writer, writer.WriteTextParagraphPr, (props) => props.pPr);
		writer.WriteBodyPr = writing(writer, writer.WriteBodyPr, itself);
		writer.WriteSpPr = writing(writer, writer.WriteSpPr, itself);
		writer.WriteGrpSpPr = writing(writer, writer.WriteGrpSpPr, itself);
		writer.WriteTableProps = writing(writer, writer.WriteTableProps, (table) => table.props);
		writer.WriteTableCell = writingCell(writer, writer.WriteTableCell);
		if (Asc['CAscSlideTransition']) {
			const write = writer.WriteSlideTransition;
			const writeOther = writing(writer, write, itself);
			writer.WriteSlideTransition = function (change) {
				if (!change.carried)
					return write.apply(this, arguments);
				// The converter would mix the attributes of two kinds, and PowerPoint takes only those of one.
				const plain = change.createDuplicate();
				plain.TransitionType = Asc['c_oAscSlideTransitionTypes']['None'];
				writeOther.call(this, plain);
			};
		}
	}

	// ---- copies ----

	[CTextPr, CParaPr, CTablePr, CTableCellPr].forEach((Properties) => {
		const its = Properties.prototype, copy = its.Copy, set = its.Set_FromObject;
		its.Copy = function () {
			const result = copy.apply(this, arguments);
			result.carried = this.carried;
			return result;
		};
		its.Set_FromObject = function (other) {
			set.apply(this, arguments);
			this.carried = other.carried;
		};
	});
	const copyCell = CTableCell.prototype.Copy; // sets each property that it knows by itself
	CTableCell.prototype.Copy = function () {
		const result = copyCell.apply(this, arguments);
		result.Pr.carried = this.Pr.carried;
		return result;
	};
	[AscFormat.CSpPr, AscFormat.CBodyPr].forEach((Properties) => {
		const its = Properties.prototype, copy = its.createDuplicate;
		its.createDuplicate = function () {
			const result = copy.apply(this, arguments);
			result.carried = this.carried;
			return result;
		};
	});
	if (Asc['CAscSlideTransition']) {
		const its = Asc['CAscSlideTransition'].prototype, fill = its.fillObject, apply = its.applyProps;
		its.fillObject = function (other) {
			fill.apply(this, arguments);
			if (other)
				other.carried = this.carried;
		};
		its.applyProps = function (other) {
			apply.apply(this, arguments);
			if (undefined !== other.TransitionType && null !== other.TransitionType)
				this.carried = other.carried;
		};
	}

	// ---- every reader and writer: the engine makes new ones all the time, and one of each is there already ----

	const Reader = AscCommon.BinaryPPTYLoader;
	AscCommon.BinaryPPTYLoader = function () {
		Reader.call(this);
		teachReader(this);
	};
	AscCommon.BinaryPPTYLoader.prototype = Reader.prototype;
	teachReader(AscCommon.pptx_content_loader.Reader);

	const Writer = AscCommon.CBinaryFileWriter;
	AscCommon.CBinaryFileWriter = function () {
		Writer.call(this);
		teachWriter(this);
	};
	AscCommon.CBinaryFileWriter.prototype = Writer.prototype;
	teachWriter(AscCommon.pptx_content_writer.BinaryFileWriter);
})();
