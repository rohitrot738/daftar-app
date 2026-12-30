// Marks in a PDF: what web/js/pdf/marks.js needs from inside the engine's viewer.
// Compiled together with the editor for documents, which the viewer is a part of.
(function (window) {
	const Daftar = window["Daftar"];

	/** @returns {Uint8Array} what has changed since the file was opened, for the converter to put into it */
	Daftar["pdfChanges"] = function (api) { const changes = api.DocumentRenderer.Save(); return changes && changes.slice(); };
})(window);
