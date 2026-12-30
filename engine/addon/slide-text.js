// The text of a slide: its lists, with the sign or the number before each line and how that looks, and its marker. Compiled
// together with presentations.
(function () {
	const Daftar = window["Daftar"];
	const {BULLET_TYPE_BULLET_NONE: NONE, BULLET_TYPE_BULLET_CHAR: SIGN, BULLET_TYPE_BULLET_AUTONUM: NUMBER, BULLET_TYPE_BULLET_BLIP: PICTURE, BULLET_TYPE_COLOR_CLRTX: LIKE_TEXT, BULLET_TYPE_COLOR_CLR: OWN} = AscFormat;
	const presentationOf = (api) => api.WordControl.m_oLogicDocument;

	// ---- what the engine does wrong ----

	// "The same colour as the text" did not count when a line had it in the place of the colour of the layout.
	AscFormat.CBulletColor.prototype.merge = function (other) {
		if (!other)
			return;
		this.type = other.type;
		this.UniColor = other.UniColor ? other.UniColor.createDuplicate() : null;
	};

	/** Is it only about how the signs look, or where the numbers begin? */
	const leavesSigns = ({bulletType: type, bulletTypeface: font}) => !font && (!type || (NONE !== type.type && !type.Char && !type.Blip && null === type.AutoNumType));

	/** Gives `onto` the colour and the size of the signs that `from` has. */
	function passLooks({bulletColor: colour, bulletSize: size}, onto) {
		if (colour)
			onto.bulletColor = colour.createDuplicate();
		if (size)
			onto.bulletSize = size.createDuplicate();
		return onto;
	}

	// The engine compared the new list only by its signs with the one of the layout. Were these the same, all that a line had
	// of its own was gone: the new colour, the size, the first number, and where the line begins.
	const change = Paragraph.prototype.Add_PresentationNumbering;
	Paragraph.prototype.Add_PresentationNumbering = function (bullet) {
		if (!bullet)
			return change.call(this, bullet);
		const {Bullet: own, Ind: {Left: left, FirstLine: first}} = this.Pr, before = this.Get_CompiledPr2(false).ParaPr.Bullet;
		if (leavesSigns(bullet)) {
			const start = bullet.getNumStartAt();
			if (undefined !== start && !(before && before.bulletType && NUMBER === before.bulletType.type))
				return;
			const next = passLooks(bullet, own ? own.createDuplicate() : new AscFormat.CBullet());
			if (undefined !== start) {
				next.bulletType = before.bulletType.createDuplicate();
				next.bulletType.startAt = start;
			}
			this.Set_Bullet(next);
			return;
		}
		change.call(this, bullet);
		const now = this.Get_CompiledPr2(false).ParaPr.Bullet;
		if (!now || now.isNone())
			return;
		if (!this.Pr.Bullet && own && (own.bulletColor || own.bulletSize))
			this.Set_Bullet(passLooks(own, new AscFormat.CBullet()));
		if (undefined !== left && before && before.bulletType && now.bulletType.type === before.bulletType.type)
			this.Set_Ind({Left: left, FirstLine: first}, true);
	};

	// A format calls one way to number "the vowels of Hindi" and another one "the consonants", and these are the letters that
	// Office writes. In documents the two names are the other way round, and the engine took them from there.
	const {numbering_presentationnumfrmt_HindiAlphaPeriod: VOWELS, numbering_presentationnumfrmt_HindiAlpha1Period: CONSONANTS} = AscFormat;
	const formatOf = getAdaptedNumberingFormat;
	getAdaptedNumberingFormat = (type) => formatOf(VOWELS === type ? CONSONANTS : CONSONANTS === type ? VOWELS : type);

	// Of the lists of several lines the engine told only which signs they have in common, not from which font, and it did not say
	// when their colours are different.
	const compare = AscFormat.CompareBullets;
	AscFormat.CompareBullets = function (one, other) {
		const both = compare(one, other);
		if (!both)
			return both;
		const font = one.bulletTypeface, colour = one.bulletColor && one.bulletColor.UniColor, otherColour = other.bulletColor && other.bulletColor.UniColor;
		if (font && other.bulletTypeface && font.type === other.bulletTypeface.type && font.typeface === other.bulletTypeface.typeface)
			both.bulletTypeface = font;
		both.hasColours = Boolean(one.hasColours || other.hasColours || (colour ? !colour.IsIdentical(otherColour) : otherColour));
		both.hasSizes = Boolean(one.hasSizes || other.hasSizes || one.asc_getSize() !== other.asc_getSize());
		return both;
	};

	/** What a colour looks like on the open slide. */
	function shownColour(presentation, colour) {
		colour.check(presentation.Get_Theme(), presentation.Get_ColorMap());
		const {R, G, B} = colour.color.RGBA, shown = {R, G, B, A: 255};
		if (colour.Mods)
			colour.Mods.Apply(shown);
		return shown;
	}

	// The colour of a marker was told before it was known, as black.
	const tell = Asc.asc_docs_api.prototype.UpdateTextPr;
	Asc.asc_docs_api.prototype["UpdateTextPr"] = Asc.asc_docs_api.prototype.UpdateTextPr = function (look) {
		const marker = look && look.HighlightColor;
		if (marker && marker.color)
			marker.RGBA = shownColour(presentationOf(this), marker);
		tell.call(this, look);
	};

	// ---- for the menu ----

	const hexOf = ({R, G, B}) => [R, G, B].map((part) => ("0" + part.toString(16)).slice(-2)).join("").toUpperCase();

	/**
	 * The list of the chosen lines, or of what they have in common.
	 * @returns {{kind: "signs"|"numbers"|"picture"|null, sign: string, font: string, format: number|null, start: number, size: number|undefined, colour: string|null|undefined}}
	 *   kind null: it is none. format: how numbers are written, by the engine's number. size: in percent of the letters. colour: null like the text.
	 *   undefined: not all lines have the same
	 */
	Daftar["slideList"] = function (api) {
		const presentation = presentationOf(api), look = presentation.GetCalculatedParaPr(), bullet = look && look.Bullet, type = bullet && bullet.bulletType;
		const colour = bullet && bullet.bulletColor && OWN === bullet.bulletColor.type ? bullet.bulletColor.UniColor : null;
		return {
			"kind": type && SIGN === type.type ? "signs" : type && NUMBER === type.type ? "numbers" : type && PICTURE === type.type ? "picture" : null,
			"sign": type && type.Char || "", "font": bullet ? bullet.asc_getFont() : "", "format": type ? type.AutoNumType : null, "start": bullet && bullet.getNumStartAt() || 1,
			"size": !bullet || bullet.hasSizes ? undefined : bullet.asc_getSize(), "colour": bullet && bullet.hasColours ? undefined : colour && colour.color ? hexOf(shownColour(presentation, colour)) : null
		};
	};

	/**
	 * Changes the list of the chosen lines. Only one of these at a time.
	 * @param {{sign?: string, font?: string, format?: number, picture?: string, start?: number, size?: number, colour?: string|null, isNone?: boolean}} what
	 *   font: of the sign. picture: its address in the file
	 */
	Daftar["changeSlideList"] = function (api, what) {
		const bullet = new AscFormat.CBullet(), type = () => (bullet.bulletType = new AscFormat.CBulletType());
		if (what["isNone"])
			type().type = NONE;
		else if (undefined !== what["sign"])
			bullet.fillBulletFromCharAndFont(what["sign"], what["font"]);
		else if (undefined !== what["format"])
			Object.assign(type(), {type: NUMBER, AutoNumType: what["format"]});
		else if (undefined !== what["picture"])
			bullet.fillBulletImage(what["picture"]);
		else if (undefined !== what["start"])
			bullet.putNumStartAt(what["start"]);
		else if (undefined !== what["size"])
			bullet.asc_putSize(what["size"]);
		else {
			bullet.bulletColor = new AscFormat.CBulletColor(what["colour"] ? OWN : LIKE_TEXT);
			if (what["colour"])
				bullet.bulletColor.UniColor = AscFormat.CreateUniColorRGB(...what["colour"].match(/../g).map((part) => parseInt(part, 16)));
		}
		const change = new Asc.asc_CParagraphProperty();
		change.asc_putBullet(bullet);
		const apply = () => api.paraApply(change); // loads the font of the sign first
		if (undefined === what["picture"])
			apply();
		else
			api.ImageLoader.LoadImagesWithCallback([AscCommon.getFullImageSrc2(what["picture"])], apply);
	};

	/** The language at the caret: {number, code}, see proofing.js. Text on slides has only one, whatever its letters. */
	Daftar["language"] = function (api) {
		const {Lang: language} = presentationOf(api).GetCalculatedTextPr() || {}, number = language && language.Val;
		return {"number": number, "code": Asc.g_oLcidIdToNameMap[number]};
	};
	Daftar["setLanguage"] = (api, language) => api.put_TextPrLang(language);
})();
