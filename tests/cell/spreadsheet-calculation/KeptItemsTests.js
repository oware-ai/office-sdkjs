/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

// Elements that the editor only keeps follow the cells they name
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
	// No views
	api.wb = {
		wsViews: [], getWorksheetById: function () { return null; }, getWorksheet: function () { return null; }, Document_UpdateUndoRedoState: function () {}
	};
	// Without what is on the screen
	AscCommon.CHistory.prototype.UndoRedoEnd = function (point, params) {
		this.workbook.dependencyFormulas.unlockRecal();
		this.workbook.bUndoChanges = this.workbook.bRedoChanges = false;
		if (params.bIsOn)
			this.TurnOn();
	};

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

	const KeptItems = AscCommonExcel.KeptItems;
	const SCENARIOS = '<scenarios current="0" show="0" sqref="C1"><scenario name="Bad &amp; &quot;worse&quot;" count="2">'
		+ '<inputCells r="B2" val="1"/><inputCells r="B5" val="a&#10;b"/></scenario><scenario name="Good" count="1"><inputCells r="B2" val="3"/></scenario></scenarios>';
	const ERRORS = '<ignoredErrors><ignoredError sqref="A1:A9 D4" numberStoredAsText="1"/><ignoredError sqref="B5" formula="1"/></ignoredErrors>';
	const VIEWS = '<customSheetViews><customSheetView guid="{1}"><pane ySplit="3" topLeftCell="A5" state="frozen"/><selection pane="bottomLeft" activeCell="B5" sqref="B5"/>'
		+ '<autoFilter ref="A2:D9"/></customSheetView></customSheetViews>';

	function prepare(items) {
		const wb = openWorkbook(AscCommon.getEmpty());
		const ws = wb.getWorksheet(0);
		ws.keptItems = KeptItems.write(items);
		return ws;
	}
	function xml(ws) {
		return ws.keptItems ? KeptItems.read(ws.keptItems) : [];
	}
	function has(assert, ws, text, message) {
		assert.ok(-1 !== xml(ws).join("").indexOf(text), message + ": " + text);
	}

	QUnit.module("Kept elements of a sheet");

	QUnit.test("Nothing changes without a reason", function (assert) {
		const ws = prepare([SCENARIOS, ERRORS, VIEWS, "<phoneticPr fontId='0'/>"]);
		const before = ws.keptItems;
		ws.insertRowsBefore(100, 2);
		ws.removeCols(20, 21);
		assert.strictEqual(ws.keptItems, before, "Changes behind the cells");
		ws.insertRowsBefore(0, 1);
		assert.strictEqual(xml(ws)[3], "<phoneticPr fontId='0'/>", "An element without cells stays as it was");
	});

	QUnit.test("Inserted rows and columns", function (assert) {
		const ws = prepare([SCENARIOS, ERRORS, VIEWS]);
		const before = xml(ws);
		ws.insertRowsBefore(2, 2);
		has(assert, ws, '<inputCells r="B2" val="1"/><inputCells r="B7" val="a&#10;b"/>', "Input cells");
		has(assert, ws, 'name="Bad &amp; &quot;worse&quot;"', "Name");
		has(assert, ws, 'sqref="A1:A11 D6"', "Ignored errors");
		has(assert, ws, 'topLeftCell="A7"', "Pane");
		has(assert, ws, '<autoFilter ref="A2:D11"/>', "Filter of a view");
		ws.insertColsBefore(0, 1);
		has(assert, ws, 'sqref="B1:B11 E6"', "Ignored errors after a column");
		has(assert, ws, 'activeCell="C7" sqref="C7"', "Selection");
		AscCommon.History.Undo();
		AscCommon.History.Undo();
		assert.deepEqual(xml(ws), before, "Undo");
		AscCommon.History.Redo();
		has(assert, ws, '<inputCells r="B7" val="a&#10;b"/>', "Redo");
	});

	QUnit.test("Removed cells", function (assert) {
		const ws = prepare([SCENARIOS, ERRORS, VIEWS]);
		const before = xml(ws);
		ws.removeRows(4, 4);
		has(assert, ws, 'count="1"><inputCells r="B2" val="1"/></scenario>', "One input cell is left");
		has(assert, ws, '<ignoredErrors><ignoredError sqref="A1:A8 D4" numberStoredAsText="1"/></ignoredErrors>', "Ignored errors");
		has(assert, ws, 'activeCell="B5" sqref="B5"', "The selection is at the cell that took the place");
		ws.removeRows(1, 1);
		assert.strictEqual(xml(ws).join("").indexOf("<scenario"), -1, "No scenarios without input cells");
		assert.strictEqual(xml(ws).length, 2, "Other elements");
		AscCommon.History.Undo();
		AscCommon.History.Undo();
		assert.deepEqual(xml(ws), before, "Undo");
	});

	QUnit.test("Moved cells", function (assert) {
		const ws = prepare([SCENARIOS]);
		const before = xml(ws);
		const cells = AscCommonExcel.g_oRangeCache.getAscRange("A5:C6"), target = AscCommonExcel.g_oRangeCache.getAscRange("E8:G9");
		ws._moveRange(cells, target, true);
		assert.deepEqual(xml(ws), before, "A copy");
		ws._moveRange(cells, target, false);
		has(assert, ws, '<inputCells r="F8" val="a&#10;b"/>', "Input cell");
		AscCommon.History.Undo();
		assert.deepEqual(xml(ws), before, "Undo");
	});

	QUnit.test("Consolidated cells of another sheet", function (assert) {
		const ws = prepare([]);
		const other = ws.workbook.createWorksheet(1, "R&D");
		other.keptItems = KeptItems.write(['<dataConsolidate><dataRefs count="2"><dataRef ref="A1:B5" sheet="' + ws.getName() + '"/>'
			+ '<dataRef ref="A1:B5" sheet="' + ws.getName() + '" r:id="rId1"/></dataRefs></dataConsolidate>']);
		ws.insertRowsBefore(2, 3);
		has(assert, other, '<dataRef ref="A1:B8" sheet="' + ws.getName() + '"/>', "Cells of this workbook");
		has(assert, other, '<dataRef ref="A1:B5" sheet="' + ws.getName() + '" r:id="rId1"/>', "Cells of another workbook");
		ws.setName("P&L");
		has(assert, other, '<dataRef ref="A1:B8" sheet="P&amp;L"/>', "New name");
		AscCommon.History.Undo();
		AscCommon.History.Undo();
		has(assert, other, '<dataRef ref="A1:B5" sheet="Sheet1"/>', "Undo");
	});
});
