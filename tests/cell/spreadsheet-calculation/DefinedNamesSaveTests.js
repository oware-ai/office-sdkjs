/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// Which defined names are written to the file
$(function () {

	Asc.spreadsheet_api.prototype._init = function () {
		this.isLoadFullApi = true;
	};

	const api = new Asc.spreadsheet_api({
		'id-view': 'editor_sdk'
	});
	api.FontLoader = {
		LoadDocumentFonts: function () {
		}
	};
	const docInfo = new Asc.asc_CDocInfo();
	docInfo.asc_putTitle("TeSt.xlsx");
	api.DocInfo = docInfo;
	api.initCollaborativeEditing({});
	window["Asc"]["editor"] = api;
	AscCommon.g_oTableId.init();

	function openWorkbook(data) {
		// History still belongs to the previous workbook, do not record this one's creation there
		const wb = AscFormat.ExecuteNoHistory(function () {
			return new AscCommonExcel.Workbook(new AscCommonExcel.asc_CHandlersList(), api, true);
		}, this, [], true);
		api.wbModel = wb;
		AscCommon.History.init(wb);
		AscCommonExcel.g_oUndoRedoCell = new AscCommonExcel.UndoRedoCell(wb);
		AscCommonExcel.g_oUndoRedoWorksheet = new AscCommonExcel.UndoRedoWoorksheet(wb);
		AscCommonExcel.g_oUndoRedoWorkbook = new AscCommonExcel.UndoRedoWorkbook(wb);
		AscCommonExcel.g_oUndoRedoCol = new AscCommonExcel.UndoRedoRowCol(wb, false);
		AscCommonExcel.g_oUndoRedoRow = new AscCommonExcel.UndoRedoRowCol(wb, true);
		AscCommonExcel.g_oUndoRedoComment = new AscCommonExcel.UndoRedoComment(wb);
		AscCommonExcel.g_oUndoRedoAutoFilters = new AscCommonExcel.UndoRedoAutoFilters(wb);
		AscCommonExcel.g_DefNameWorksheet = new AscCommonExcel.Worksheet(wb, -1);
		AscCommon.g_oIdCounter.Set_Load(false);

		const oBinaryFileReader = new AscCommonExcel.BinaryFileReader();
		oBinaryFileReader.Read(data, wb);
		return wb;
	}

	openWorkbook(AscCommon.getEmpty());
	AscCommonExcel.getFormulasInfo();

	function getWrittenNames(wb) {
		wb.dependencyFormulas.initOpen();
		return new AscCommonExcel.InitSaveManager(wb).defNameList.map(function (name) {
			return name.Name + ": " + name.Ref;
		}).sort();
	}

	QUnit.module("Defined names written on save");

	QUnit.test("Built-in names", function (assert) {
		const wb = openWorkbook(AscCommon.getEmpty());
		const ws = wb.getWorksheet(0);
		const sheet = ws.getName();
		wb.dependencyFormulas.addDefNameOpen("_xlnm.Print_Area", sheet + "!$A$1:$C$9", 0, null, null);
		wb.dependencyFormulas.addDefNameOpen("_xlnm.Print_Titles", sheet + "!$1:$1", 0, null, null);
		wb.dependencyFormulas.addDefNameOpen("Rates", sheet + "!$B$2", undefined, null, null);

		const expected = ["Rates: " + sheet + "!$B$2", "_xlnm.Print_Area: " + sheet + "!$A$1:$C$9", "_xlnm.Print_Titles: " + sheet + "!$1:$1"];
		assert.deepEqual(getWrittenNames(wb), expected, "The print area and the print titles have their prefix");
	});

	QUnit.test("Name of a filter", function (assert) {
		const wb = openWorkbook(AscCommon.getEmpty());
		const ws = wb.getWorksheet(0);
		const sheet = ws.getName();
		wb.dependencyFormulas.addDefNameOpen("_xlnm._FilterDatabase", sheet + "!$A$1:$B$5", 0, true, null);
		assert.deepEqual(getWrittenNames(wb), ["_xlnm._FilterDatabase: " + sheet + "!$A$1:$B$5"], "A name without a filter is kept");

		ws.AutoFilter = new AscCommonExcel.AutoFilter();
		ws.AutoFilter.Ref = AscCommonExcel.g_oRangeCache.getAscRange("A1:B9");
		assert.deepEqual(getWrittenNames(wb), ["_xlnm._FilterDatabase: " + sheet + "!$A$1:$B$9"], "The name is written once, with the range of the filter");
	});
});
