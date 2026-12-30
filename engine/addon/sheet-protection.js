// What stops people from changing a sheet, its cells and the order of the sheets, as the menu "review" needs it, and what is refused at this moment. Compiled together with sheets.
//
// The engine keeps the settings, and refuses what they forbid mostly without a word. So the pages ask first, see refused().
(function () {
	const Daftar = window["Daftar"], {History} = AscCommon;
	const sheetOf = (api) => api.wbModel.getActiveWs();

	// ---- what stays possible on a protected sheet ----

	// The file says of each what is not possible.
	const LIMITS = [
		["selectLockedCells", (one) => one.selectLockedCells, (one, is) => { one.selectLockedCells = is; }],
		["selectUnlockedCells", (one) => one.selectUnlockedCells, (one, is) => { one.selectUnlockedCells = is; }],
		["formatCells", (one) => one.formatCells, (one, is) => { one.formatCells = is; }],
		["formatColumns", (one) => one.formatColumns, (one, is) => { one.formatColumns = is; }],
		["formatRows", (one) => one.formatRows, (one, is) => { one.formatRows = is; }],
		["insertColumns", (one) => one.insertColumns, (one, is) => { one.insertColumns = is; }],
		["insertRows", (one) => one.insertRows, (one, is) => { one.insertRows = is; }],
		["insertHyperlinks", (one) => one.insertHyperlinks, (one, is) => { one.insertHyperlinks = is; }],
		["deleteColumns", (one) => one.deleteColumns, (one, is) => { one.deleteColumns = is; }],
		["deleteRows", (one) => one.deleteRows, (one, is) => { one.deleteRows = is; }],
		["sort", (one) => one.sort, (one, is) => { one.sort = is; }],
		["autoFilter", (one) => one.autoFilter, (one, is) => { one.autoFilter = is; }],
		["pivotTables", (one) => one.pivotTables, (one, is) => { one.pivotTables = is; }],
		["objects", (one) => one.objects, (one, is) => { one.objects = is; }],
		["scenarios", (one) => one.scenarios, (one, is) => { one.scenarios = is; }],
	];

	/** Whether nothing of these cells is locked, or a part of the sheet that stays open has them. */
	const isOpenRange = (sheet, range) => !sheet.isLockedRange(range) || Boolean(sheet.protectedRangesContainsRange(range));

	/** Whether these cells can be written into without a password that nobody has given yet. */
	Daftar["mayWriteInto"] = (sheet, range) => !sheet.isLockedRange(range) || (sheet.protectedRangesContainsRange(range) || []).some((open) => !open.asc_isPassword() || open.isUserEnteredPassword());

	/**
	 * What may not be done now, with the names that lock.js of the pages has for it. null: everything may be done.
	 * @returns {Object<string, boolean>|null}
	 */
	Daftar["refused"] = function (api) {
		const sheet = sheetOf(api), book = Boolean(api.wbModel.getWorkbookProtection()), isAnyProtected = api.wbModel.aWorksheets.some((one) => one.getSheetProtection());
		if (!book && !isAnyProtected)
			return null;
		const refused = {"book": book, "theme": isAnyProtected};
		if (!sheet.getSheetProtection())
			return refused;
		// Nobody can choose a drawing that is protected, or its words. So those that are chosen may be changed.
		const isInCells = !api.wb.getWorksheet().objectRender.selectedGraphicObjectsExists();
		const now = sheet.sheetProtection, isLocked = isInCells && !sheet.selectionRange.ranges.every((range) => isOpenRange(sheet, range));
		return Object.assign(refused, {
			"sheet": true, "text": isLocked, "format": now.formatCells && isInCells, "columnSizes": now.formatColumns, "rowSizes": now.formatRows,
			"newColumns": now.insertColumns, "newRows": now.insertRows, "links": now.insertHyperlinks || isLocked, "noColumns": now.deleteColumns, "noRows": now.deleteRows,
			"newLines": now.insertColumns && now.insertRows, "noLines": now.deleteColumns && now.deleteRows, "lines": now.insertColumns && now.insertRows && now.deleteColumns && now.deleteRows,
			"sort": now.sort || isLocked, "filter": now.autoFilter, "pivot": now.pivotTables, "drawings": now.objects, "comments": now.objects,
		});
	};

	// ---- what the engine refuses without a word when a button on the sheet is touched ----

	const {WorksheetView} = AscCommonExcel, {autoFilter: FILTERS, pivotTables: PIVOTS} = Asc.c_oAscSheetProtectType;
	const tell = ({workbook}) => workbook.oApi.sendEvent("asc_onError", Asc.c_oAscError.ID.CannotUseCommandProtectedSheet, Asc.c_oAscError.Level.NoCritical);

	WorksheetView.prototype.af_setDialogProp = (function (open) {
		return function (filter, isOnlyHint) {
			if (filter && !isOnlyHint && this.model.getSheetProtection(FILTERS))
				return tell(this.model);
			return open.apply(this, arguments);
		};
	})(WorksheetView.prototype.af_setDialogProp);

	WorksheetView.prototype.setFilterValuesFromSlicer = (function (filter) {
		return function (slicer) {
			const cache = slicer && slicer.getCacheDefinition(), pivots = cache ? cache.getPivotTables() : [];
			if (!(pivots.length ? pivots.some((pivot) => pivot.GetWS().getSheetProtection(PIVOTS)) : this.model.getSheetProtection(FILTERS)))
				return filter.apply(this, arguments);
			this.model.workbook.onSlicerUpdate(slicer.name); // its buttons show again what is filtered
			tell(this.model);
		};
	})(WorksheetView.prototype.setFilterValuesFromSlicer);

	// ---- passwords ----

	const SHA_512 = AscCommon.c_oSerAlgorithmNameTypes.SHA_512;
	const plain = (text) => (text ?? "").replace(/\s/g, "");
	/** @returns {Promise<string>} */
	const hashOf = (password, salt, count, algorithm) => new Promise((resolve) => AscCommon.calculateProtectHash([{password: password, salt: salt, spinCount: count, alg: AscCommon.fromModelAlgorithmName(algorithm)}], ([hash]) => resolve(hash)));
	/** @returns {Promise<{algorithm: ?number, salt: ?string, count: ?number, hash: ?string}>} what the file keeps of a password. Of none it keeps nothing. */
	async function secretOf(password) {
		if (!password)
			return {algorithm: null, salt: null, count: null, hash: null};
		const {saltValue: salt, spinCount: count} = AscCommon.generateHashParams();
		return {algorithm: SHA_512, salt: salt, count: count, hash: await hashOf(password, salt, count, SHA_512)};
	}
	/** @param {string|null} old  as Excel kept passwords before 2013 */
	async function isPassword(password, {algorithm, salt, count, hash}, old) {
		if (hash)
			return plain(await hashOf(password, plain(salt), count, algorithm)) === plain(hash);
		return !old || parseInt(old, 16) === AscCommonExcel.getPasswordHash(password, false);
	}

	function inOneStep(act) {
		History.Create_NewPoint();
		History.StartTransaction();
		try {
			act();
		} finally {
			History.EndTransaction();
		}
	}

	// ---- the sheet ----

	/** @returns {{isOn: boolean, hasPassword: boolean, allowed: string[], every: string[]}} allowed: of every one of the limits, those that don't hold */
	Daftar["sheetProtection"] = function (api) {
		const now = api.asc_getProtectedSheet();
		return {"isOn": Boolean(now.sheet), "hasPassword": Boolean(now.sheet && (now.hashValue || now.password)), "allowed": LIMITS.filter(([, get]) => !get(now)).map(([name]) => name), "every": LIMITS.map(([name]) => name)};
	};

	/**
	 * @param {string[]|null} allowed  null: no protection any more
	 * @param {string} [password]  the new one, or to take the protection away the one that it has
	 * @returns {Promise<boolean>} false: that is not its password
	 */
	Daftar["protectSheet"] = async function (api, allowed, password) {
		const sheet = sheetOf(api), next = api.asc_getProtectedSheet();
		if (!allowed && !await isPassword(password, {algorithm: next.algorithmName, salt: next.saltValue, count: next.spinCount, hash: next.hashValue}, next.password))
			return false;
		const secret = await secretOf(allowed && password);
		next.sheet = Boolean(allowed);
		next.password = null;
		next.algorithmName = secret.algorithm;
		next.saltValue = secret.salt;
		next.spinCount = secret.count;
		next.hashValue = secret.hash;
		if (allowed)
			LIMITS.forEach(([name, , set]) => set(next, !allowed.includes(name)));
		inOneStep(() => sheet.setProtectedSheet(next, true));
		showProtection(api, sheet);
		return true;
	};

	/** The view leaves cells that can't be chosen any more, and drawings. */
	function showProtection(api, sheet) {
		api.wb.getWorksheetById(sheet.getId()).updateAfterChangeSheetProtection();
		Daftar["refresh"](api);
	}

	// ---- the parts that stay open ----

	const rangeOf = (sheet, id) => sheet.aProtectedRanges.find(({Id: one}) => one === id);
	/** [{id, name, cells, hasPassword}] of the open sheet */
	Daftar["openRanges"] = (api) => sheetOf(api).aProtectedRanges.map((one) => ({"id": one.Id, "name": one.name ?? "", "cells": one.sqref.map((range) => range.getName()).join(", "), "hasPassword": Boolean(one.hashValue)}));

	/**
	 * Makes one, or changes the one with this id.
	 * @param {{name?: string, cells?: string, password?: string|null}} change  password null: none any more
	 * @returns {Promise<"same"|"cells"|null>} what is wrong with it: another one has the name, or the sheet has no such cells
	 */
	Daftar["putOpenRange"] = async function (api, id, change) {
		const sheet = sheetOf(api), {"name": name, "cells": cells, "password": password} = change, old = id === null ? null : rangeOf(sheet, id);
		if (name !== undefined && sheet.aProtectedRanges.some((one) => one !== old && one.name.toLowerCase() === name.toLowerCase()))
			return "same";
		const ranges = cells === undefined ? null : ownCells(api, sheet, cells);
		if (cells !== undefined && !ranges)
			return "cells";
		const next = old ? old.clone(sheet) : new Asc.CProtectedRange(sheet), secret = password === undefined ? null : await secretOf(password);
		if (old)
			next.Id = old.Id;
		if (name !== undefined)
			next.name = name;
		if (ranges)
			next.sqref = ranges;
		if (secret) {
			next.algorithmName = secret.algorithm;
			next.saltValue = secret.salt;
			next.spinCount = secret.count;
			next.hashValue = secret.hash;
		}
		inOneStep(() => sheet.setProtectedRange(next));
		Daftar["refresh"](api);
		return null;
	};
	/** @returns {Asc.Range[]|null} null: these are no cells of this sheet */
	function ownCells(api, sheet, text) {
		const pieces = Daftar["fullCells"](api, text)?.match(/(?:'(?:[^']|'')*'|[^,'])+/g);
		const ranges = pieces?.map(function (piece) {
			const parsed = AscCommon.parserHelp.parse3DRef(piece);
			return parsed && parsed.sheet === sheet.getName() ? AscCommonExcel.g_oRangeCache.getAscRange(parsed.range)?.clone() : null;
		});
		return ranges && ranges.every(Boolean) ? ranges.map((range) => new Asc.Range(range.c1, range.r1, range.c2, range.r2)) : null;
	}
	Daftar["removeOpenRange"] = function (api, id) {
		inOneStep(() => sheetOf(api).deleteProtectedRange(id, true));
		Daftar["refresh"](api);
	};

	// ---- the order and the names of the sheets ----

	Daftar["bookProtection"] = function (api) {
		const now = api.asc_getProtectedWorkbook();
		return {"isOn": Boolean(now.lockStructure), "hasPassword": Boolean(now.lockStructure && (now.workbookHashValue || now.workbookPassword))};
	};
	/** @param {boolean} isOn @param {string} [password] @returns {Promise<boolean>} as protectSheet() */
	Daftar["protectBook"] = async function (api, isOn, password) {
		const next = api.asc_getProtectedWorkbook();
		if (!isOn && !await isPassword(password, {algorithm: next.workbookAlgorithmName, salt: next.workbookSaltValue, count: next.workbookSpinCount, hash: next.workbookHashValue}, next.workbookPassword))
			return false;
		const secret = await secretOf(isOn && password);
		next.lockStructure = isOn;
		next.workbookPassword = null;
		next.workbookAlgorithmName = secret.algorithm;
		next.workbookSaltValue = secret.salt;
		next.workbookSpinCount = secret.count;
		next.workbookHashValue = secret.hash;
		inOneStep(() => api.wbModel.setProtectedWorkbook(next, true));
		Daftar["refresh"](api);
		return true;
	};
})();
