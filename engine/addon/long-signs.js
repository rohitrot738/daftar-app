// Emoji and other signs that are longer than two bytes. When the engine tells what a run says it cuts them, and another sign comes
// out. Whoever then changes the title of a chart, a shape of a SmartArt or a field of a PDF would write that one into the file.
// Compiled together with each editor.
(function () {
	const Run = ParaRun.prototype, tell = Run.Get_Text;
	Run.Get_Text = function (found) { // it puts its text behind what is there. null: something in it is no text
		const before = found.Text;
		tell.apply(this, arguments);
		if ("string" === typeof before && "string" === typeof found.Text)
			found.Text = before + withLongSigns(this, found.Text.slice(before.length));
	};
	function withLongSigns(run, text) {
		let done = "", rest = text;
		for (let i = 0; i < run.GetElementsCount(); ++i) {
			const item = run.GetElement(i), code = item.GetCodePoint ? item.GetCodePoint() : 0, at = 0xFFFF < code ? rest.indexOf(String.fromCharCode(code)) : -1;
			if (-1 === at)
				continue;
			done += rest.slice(0, at) + String.fromCodePoint(code);
			rest = rest.slice(at + 1);
		}
		return done + rest;
	}
})();
