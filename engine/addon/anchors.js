// Whether something may lie over a picture, and whether the picture is locked to its paragraph. The engine reads both and
// writes neither, and the converter would not take them from it. So they travel at the end of the picture's name, from
// where web/js/converter/keep.js puts them to their place in the saved file. Compiled together with documents.
(function () {
	const MARK = /#daftar-(o?)(l?)#$/; // nothing may lie over it, locked

	const Writer = BinaryDocumentTableWriter;
	BinaryDocumentTableWriter = function () {
		Writer.apply(this, arguments);
		const write = this.WriteImage;
		this.WriteImage = function (drawing) {
			const marks = (false === drawing.AllowOverlap ? "o" : "") + (drawing.Locked ? "l" : ""), its = drawing.docPr;
			if (!marks || !its || drawing_Anchor !== drawing.DrawingType)
				return write.apply(this, arguments);
			const name = its.name;
			its.name = (name || "") + "#daftar-" + marks + "#"; // not as a change that could be undone
			try {
				return write.apply(this, arguments);
			} finally {
				its.name = name;
			}
		};
	};

	const Reader = Binary_DocumentTableReader;
	Binary_DocumentTableReader = function () {
		Reader.apply(this, arguments);
		const read = this.ReadPptxDrawing;
		this.ReadPptxDrawing = function (type, length, drawing) {
			const result = read.apply(this, arguments), its = drawing.docPr, [mark, apart, locked] = its && its.name && its.name.match(MARK) || [];
			if (!mark)
				return result;
			its.setName(its.name.slice(0, -mark.length));
			if (apart)
				drawing.Set_AllowOverlap(false);
			if (locked)
				drawing.Set_Locked(true);
			return result;
		};
	};
})();
