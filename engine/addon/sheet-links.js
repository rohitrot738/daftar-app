// The page about a link of a sheet, in plain values. Compiled together with sheets.
(function () {
	const Daftar = window["Daftar"];
	const controllerOf = (api) => api.wb.getWorksheet().objectRender.controller;
	const isInDrawing = (api) => api.wb.getWorksheet().objectRender.selectedGraphicObjectsExists();

	/** What is written where the link would be: null if that is no text that may be changed, as for a number, a formula or a picture. */
	function textHere(api) {
		if (isInDrawing(api)) {
			const content = controllerOf(api).getTargetDocContent();
			return content ? content.GetSelectedText(false) || "" : null;
		}
		const {activeCell} = api.wbModel.getActiveWs().selectionRange;
		let text = "";
		api.wbModel.getActiveWs()._getCellNoEmpty(activeCell.row, activeCell.col, function (cell) {
			if (cell && !cell.isNullText())
				text = cell.isFormula() || AscCommon.CellValueType.String !== cell.getType() ? null : cell.getValue();
		});
		return text;
	}

	/**
	 * The link of the chosen cell, of the chosen shape or at the caret in its text.
	 * @returns {{canBe: boolean, isThere: boolean, text: string|null, address: string, sheet: string|null, cells: string|null, name: string|null, tip: string}}
	 *   sheet and cells, or name: where it leads in this file. Else address
	 */
	Daftar["linkInSheet"] = function (api) {
		const link = api.asc_getCellInfo().asc_getHyperlink(), leadsIn = Boolean(link) && Asc.c_oAscHyperlinkType.RangeLink === link.asc_getType(), sheet = leadsIn ? link.asc_getSheet() : null;
		return {
			"canBe": !isInDrawing(api) || Boolean(link) || false !== controllerOf(api).canAddHyperlink(),
			"isThere": Boolean(link),
			"text": link && null !== link.asc_getText() && isInDrawing(api) ? link.asc_getText() : textHere(api),
			"address": !link || leadsIn ? "" : link.asc_getHyperlinkUrl(),
			"sheet": sheet, "cells": null === sheet ? null : link.asc_getRange(), "name": leadsIn && null === sheet ? link.asc_getLocation() : null,
			"tip": link && link.asc_getTooltip() || ""
		};
	};

	/** Are these cells, like B2 or A1:C3? */
	Daftar["areCells"] = (text) => Boolean(AscCommonExcel.g_oRangeCache.getAscRange(text.toUpperCase()));

	/** @param {{text: string|null, address: string, sheet: string|null, cells: string|null, name: string|null, tip: string}} wanted  text null: what is there stays */
	Daftar["putLink"] = function (api, wanted) {
		const link = new Asc.asc_CHyperlink();
		if (null !== wanted["sheet"]) {
			link.asc_setType(Asc.c_oAscHyperlinkType.RangeLink);
			link.asc_setSheet(wanted["sheet"]);
			link.asc_setRange(wanted["cells"].toUpperCase());
		} else if (null !== wanted["name"]) {
			link.asc_setType(Asc.c_oAscHyperlinkType.RangeLink);
			link.asc_setLocation(wanted["name"]);
		} else {
			link.asc_setType(Asc.c_oAscHyperlinkType.WebLink);
			link.asc_setHyperlinkUrl(wanted["address"]);
		}
		link.asc_setTooltip(wanted["tip"] || null);
		link.asc_setText(wanted["text"]);
		api.asc_insertHyperlink(link);
	};

	/** The names that somebody has given to cells of this file. */
	Daftar["namesOfCells"] = (api) => api.asc_getDefinedNames(Asc.c_oAscGetDefinedNamesList.WorksheetWorkbook).filter((one) => !one.asc_getIsHidden() && !one.asc_getIsXlnm() && ![Asc.c_oAscDefNameType.table, Asc.c_oAscDefNameType.slicer].includes(one.asc_getType())).map((one) => one.asc_getName());
})();
