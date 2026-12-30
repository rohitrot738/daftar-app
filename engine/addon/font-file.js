// The letters in which fonts are shown here. Compiled together with each editor.
(function () {
	/** The file with the letters in which a font is shown here. */
	window["Daftar"]["fontFile"] = function (name) {
		return AscFonts.g_font_files[AscFonts.g_fontApplication.GetFontInfo(name).indexR].Id;
	};
})();
