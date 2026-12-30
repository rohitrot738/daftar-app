// Details of drawings that the engine reads but does not write when it saves: space above and below a line in percent
// of the height of its letters, and where the middle of a round gradient is. Most designs of slides have both. And distances
// that became a little shorter each time. And that letters take their font from the design.
// Compiled together with each editor.
(function () {
	// ---- space around lines ----

	function writeSpaces(writer) {
		const write = writer.WriteTextParagraphPr;
		writer.WriteTextParagraphPr = function (props) {
			write.call(this, props);
			const spacing = props.pPr && props.pPr.Spacing;
			if (!spacing)
				return;
			// The converter takes the last one of a kind.
			[[1, spacing.After, spacing.AfterPct], [2, spacing.Before, spacing.BeforePct]].forEach(([kind, points, percent]) => {
				if (points || !percent)
					return;
				writer.StartRecord(kind);
				writer.WriteUChar(AscCommon.g_nodeAttributeStart);
				writer._WriteInt1(0, percent);
				writer.WriteUChar(AscCommon.g_nodeAttributeEnd);
				writer.EndRecord();
			});
		};
	}

	// A file has them in whole hundredths of a point and thousandths of a percent. The engine cut off what was behind the
	// point after it had calculated, and made 1189 of 1190,9999999.
	const nudge = (distance) => AscFormat.isRealNumber(distance) ? distance * (1 + 1e-9) : distance;

	function keepDistances(writer) {
		const writeParagraph = writer.WriteTextParagraphPr, writeLetters = writer.WriteRunProperties;
		writer.WriteTextParagraphPr = function (props) {
			const spacing = props.pPr && props.pPr.Spacing;
			if (!spacing)
				return writeParagraph.call(this, props);
			const {Line, Before, After} = spacing;
			spacing.Line = nudge(Line);
			spacing.Before = nudge(Before);
			spacing.After = nudge(After);
			writeParagraph.call(this, props);
			spacing.Line = Line;
			spacing.Before = Before;
			spacing.After = After;
		};
		writer.WriteRunProperties = function (look, link) {
			if (!look)
				return;
			const {Spacing} = look;
			look.Spacing = nudge(Spacing);
			writeLetters.call(this, look, link);
			look.Spacing = Spacing;
		};
	}

	// ---- round gradients ----

	// Their light may come from anywhere, for example from a corner, and there may be a tile that it is cut from. The
	// engine draws all of them from the middle. Here they keep the bytes of these two boxes as the converter wrote them.
	const PATH = 2, TILE = 3; // kinds of records in a gradient

	function readBoxes(reader) {
		const read = reader.ReadUniFill;
		reader.ReadUniFill = function () {
			const stream = reader.stream, from = stream.cur;
			const fill = read.apply(this, arguments), end = stream.cur;
			const path = fill && fill.fill && Asc.c_oAscFill.FILL_TYPE_GRAD === fill.fill.type ? fill.fill.path : null;
			if (path) {
				stream.Seek2(from);
				keepBoxes(stream, path);
				stream.Seek2(end);
			} else if (fill && isWithoutColours(stream, from)) { // nothing is seen of it in PowerPoint. The engine paints it black
				fill.fill = new AscFormat.CNoFill();
			}
			return fill;
		};
	}

	function isWithoutColours(stream, from) {
		const at = stream.cur;
		stream.Seek2(from + 4);
		const isGradient = Asc.c_oAscFill.FILL_TYPE_GRAD === stream.GetUChar();
		if (isGradient) {
			stream.Skip2(4);
			skipAttributes(stream);
			stream.Skip2(5);
		}
		const result = isGradient && 0 === stream.GetULong();
		stream.Seek2(at);
		return result;
	}

	function keepBoxes(stream, path) {
		stream.Skip2(5); // the length of all, and that it is a gradient
		const end = stream.cur + stream.GetULong() + 4;
		skipAttributes(stream);
		while (stream.cur < end) {
			const from = stream.cur, kind = stream.GetUChar(), next = stream.cur + stream.GetULong() + 4;
			if (PATH === kind) {
				skipAttributes(stream);
				path.middle = stream.data.slice(stream.cur, next);
			} else if (TILE === kind) {
				path.tile = stream.data.slice(from, next);
			}
			stream.Seek2(next);
		}
	}

	function skipAttributes(stream) { // each has one byte
		stream.Skip2(1);
		while (AscCommon.g_nodeAttributeEnd !== stream.GetUChar())
			stream.Skip2(1);
	}

	const copy = AscFormat.GradPath.prototype.createDuplicate;
	AscFormat.GradPath.prototype.createDuplicate = function () {
		const result = copy.call(this);
		result.middle = this.middle;
		result.tile = this.tile;
		return result;
	};

	function writeBoxes(writer) {
		const write = writer.WriteUniFill;
		writer.WriteUniFill = function (fill) {
			const from = writer.GetCurPosition();
			write.call(this, fill);
			const path = fill && fill.fill && Asc.c_oAscFill.FILL_TYPE_GRAD === fill.fill.type && !fill.fill.lin ? fill.fill.path : null;
			if (!path || !path.middle)
				return;
			writer.StartRecord(PATH); // again: the converter takes the last one
			writer.WriteUChar(AscCommon.g_nodeAttributeStart);
			writer._WriteUChar1(0, path.path);
			writer.WriteUChar(AscCommon.g_nodeAttributeEnd);
			writer.WriteBuffer(path.middle, 0, path.middle.length);
			writer.EndRecord();
			if (path.tile)
				writer.WriteBuffer(path.tile, 0, path.tile.length);
			const end = writer.GetCurPosition();
			writer.Seek(from + 1);
			writer.WriteULong(end - from - 5);
			writer.Seek(end);
		};
	}

	// ---- letters that take their font from the design ----

	// To draw, the engine takes the looks of some letters together and puts the real font in the place of the design's.
	// But what it had taken were the names in the file themselves: saved like this, letters did not follow the design
	// any more when somebody chose other fonts for it.
	const Look = AscCommonWord.CTextPr.prototype, putFonts = Look.ReplaceThemeFonts;
	Look.ReplaceThemeFonts = function () {
		if (this.RFonts)
			this.RFonts = this.RFonts.Copy();
		if (this.FontFamily)
			this.FontFamily = {Name: this.FontFamily.Name, Index: this.FontFamily.Index};
		putFonts.apply(this, arguments);
	};

	// ---- every reader and writer: the engine makes new ones all the time, and one of each is there already ----

	const Reader = AscCommon.BinaryPPTYLoader;
	AscCommon.BinaryPPTYLoader = function () {
		Reader.call(this);
		readBoxes(this);
	};
	AscCommon.BinaryPPTYLoader.prototype = Reader.prototype;
	readBoxes(AscCommon.pptx_content_loader.Reader);

	const Writer = AscCommon.CBinaryFileWriter;
	AscCommon.CBinaryFileWriter = function () {
		Writer.call(this);
		keepDistances(this);
		writeSpaces(this);
		writeBoxes(this);
	};
	AscCommon.CBinaryFileWriter.prototype = Writer.prototype;
	keepDistances(AscCommon.pptx_content_writer.BinaryFileWriter);
	writeSpaces(AscCommon.pptx_content_writer.BinaryFileWriter);
	writeBoxes(AscCommon.pptx_content_writer.BinaryFileWriter);
})();
