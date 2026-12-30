// The numbers beside the bars of a chart are written to the file in the order that the format has for them. The converter
// keeps the order in which it gets them, and the engine gives them by the alphabet, where a strict reader of the file stops.
(function () {
	const { prototype } = AscCommon.BinaryChartWriter;

	/** @param {Function} write  what writes them  @param {number[]} order  their kinds, by the numbers of the binary format. The others come last */
	function inOrder(write, order) {
		const place = (kind) => order.includes(kind) ? order.indexOf(kind) : order.length;
		return function () {
			const { bs } = this, writeItem = bs.WriteItem, items = [];
			bs.WriteItem = (kind, action) => { items.push([kind, action]); };
			try {
				write.apply(this, arguments);
			} finally {
				bs.WriteItem = writeItem;
			}
			items.sort(([one], [other]) => place(one) - place(other)).forEach(([kind, action]) => bs.WriteItem(kind, action));
		};
	}

	// dLbl, delete, numFmt, spPr, txPr, dLblPos, showLegendKey, showVal, showCatName, showSerName, showPercent, showBubbleSize, separator, showLeaderLines, leaderLines
	prototype.WriteCT_DLbls = inOrder(prototype.WriteCT_DLbls, [0, 3, 5, 14, 15, 2, 10, 13, 8, 12, 11, 7, 6, 9, 4]);
	// idx, delete, layout, tx, and then as before
	prototype.WriteCT_DLbl = inOrder(prototype.WriteCT_DLbl, [0, 3, 4, 14, 5, 13, 15, 2, 9, 12, 8, 11, 10, 7, 6]);
})();
