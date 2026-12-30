// How a text stands in its cell. The engine takes what Excel calls "fill" and "distributed" for "justify" when it opens a file,
// and writes neither of them. Compiled together with sheets.
(function () {
	const FILL = 6; // the engine has no name for it, and shows it like a text on the left
	const IN_FILE = {[AscCommon.align_Distributed]: 2, [FILL]: 3}; // the converter's numbers

	// A reader or writer gives itself these functions when it is made. Here they go through ours.
	Object.setPrototypeOf(AscCommonExcel.Binary_StylesTableReader.prototype, {
		set ReadAligment(read) {
			this.readsAlignment = read;
		},
		get ReadAligment() {
			return function (type, length, align) {
				const inFile = Asc.c_oSerAligmentTypes.Horizontal === type ? this.stream.data[this.stream.cur] : null;
				const result = this.readsAlignment(type, length, align), ours = Object.keys(IN_FILE).find((number) => IN_FILE[number] === inFile);
				if (ours)
					align.hor = Number(ours);
				return result;
			};
		}
	});
	Object.setPrototypeOf(AscCommonExcel.BinaryStylesTableWriter.prototype, {
		set WriteAlign(write) {
			this.writesAlign = write;
		},
		get WriteAlign() {
			return function (align) {
				const from = this.memory.GetCurPosition(), inFile = IN_FILE[align.hor];
				this.writesAlign(align);
				if (inFile)
					this.memory.data[from + 2] = inFile; // behind what it is and how long. It comes first
			};
		}
	});
})();
