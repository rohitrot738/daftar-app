// The open sheet as text, for the menu "file". Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const DIGITS = 15; // as many as a number has. A cell shows at most eleven, and a longer one like 1.23E+14

	const inQuotes = (text) => (/["\n\r,]/.test(text) ? '"' + text.replace(/"/g, '""') + '"' : text);

	const isPlain = (cell) => AscCommon.CellValueType.Number === cell.getType() && null !== cell.getNumberValue() && cell.getNumFormat().isGeneralFormat();
	const textOf = (cell) => (isPlain(cell) ? String(Number(cell.getNumberValue().toPrecision(DIGITS))) : AscCommonExcel.getStringFromMultiText(cell.getValue2()));

	/** The open sheet with a comma between two cells: what is seen in them, but numbers without a format of their own with all their digits. */
	Daftar["sheetText"] = function (api) {
		const sheet = api.wbModel.getActiveWs(), rows = [];
		let width = 0;
		sheet.getRange3(0, 0, AscCommon.gc_nMaxRow0, AscCommon.gc_nMaxCol0)._foreachNoEmpty(function (cell, row, column) {
			const text = textOf(cell);
			if (!text)
				return;
			(rows[row] = rows[row] || [])[column] = inQuotes(text);
			width = Math.max(width, column + 1);
		});
		return Array.from(rows, (cells) => Array.from({length: width}, (_, i) => (cells && cells[i]) || "").join(",") + "\r\n").join("");
	};
})();
