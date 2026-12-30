// Data of other programs inside a file, "custom XML". The engine takes it apart and writes it anew: without
// comments and spaces, at times no longer as XML, and nothing at all of what is not in UTF-8. Nothing here
// changes this data, so it goes back into the file byte by byte.
// Compiled together with the engine.
(function () {
	AscWord.CustomXml.prototype.addContent = function (data) {
		let bytes = new Uint8Array(data);
		// In documents and sheets the length stands in front.
		if (bytes.length - 4 === (bytes[0] | bytes[1] << 8 | bytes[2] << 16 | bytes[3] << 24))
			bytes = bytes.subarray(4);
		this.content = {getStringFromBuffer: function () { return bytes; }};
	};

	// Documents and sheets write the text with this, ...
	const encode = AscCommon.Utf8.encode;
	AscCommon.Utf8.encode = function (text) {
		return text instanceof Uint8Array ? text : encode.apply(this, arguments);
	};

	// ... presentations with a method of their stream.
	const Writer = AscCommon.BinaryCustomsTableWriter;
	AscCommon.BinaryCustomsTableWriter = function (manager, stream) {
		Writer.apply(this, arguments);
		const write = stream.WriteString2Utf8;
		stream.WriteString2Utf8 = function (text) {
			if (!(text instanceof Uint8Array))
				return write.apply(this, arguments);
			this.WriteULong(text.length);
			this.WriteBuffer(text, 0, text.length);
		};
	};
})();
