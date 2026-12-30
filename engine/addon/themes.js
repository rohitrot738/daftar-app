// The colours and the fonts of a theme, for the menus that change them. Documents, sheets and presentations have it.
(function () {
	const Daftar = window["Daftar"];
	const hex = (colour) => "#" + [colour.r, colour.g, colour.b].map((part) => part.toString(16).padStart(2, "0")).join("");

	/**
	 * The colours to choose from: those of Office, and others that the file brings.
	 * @returns {{index: number, name: string, accents: string[], own: boolean, on: boolean}[]}
	 */
	Daftar["coloursOf"] = function (api, theme) {
		const {schemes, index} = api.getColorSchemes(theme), known = AscCommon.g_oUserColorScheme.length;
		const all = (scheme) => scheme.colors.map(hex).join(), now = all(schemes[index]), usual = schemes.slice(0, known).map(all);
		return schemes.map((scheme, i) => ({
			"index": i, "name": scheme.name || "", "accents": scheme.colors.slice(4, 10).map(hex), "own": i >= known, "on": all(scheme) === now
		})).filter((scheme) => !scheme["own"] || !usual.includes(all(schemes[scheme["index"]])));
	};

	/** @returns {{heading: string, headingHindi: string, text: string, textHindi: string}} */
	Daftar["fontsOf"] = function (theme) {
		const {majorFont, minorFont} = theme.themeElements.fontScheme;
		return {"heading": majorFont.latin || "", "headingHindi": majorFont.cs || "", "text": minorFont.latin || "", "textHindi": minorFont.cs || ""};
	};

	/** @param {object} fonts  like those of fontsOf() */
	Daftar["putFonts"] = function (theme, fonts) {
		const scheme = theme.themeElements.fontScheme.createDuplicate();
		scheme.setName(fonts["heading"] + " - " + fonts["text"]);
		scheme.majorFont.setLatin(fonts["heading"]);
		scheme.majorFont.setCS(fonts["headingHindi"]);
		scheme.minorFont.setLatin(fonts["text"]);
		scheme.minorFont.setCS(fonts["textHindi"]);
		theme.setFontScheme(scheme);
	};
})();
