/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

// The formulas of data validations follow the cells they refer to. The rows are what Excel does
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
		AscCommonExcel.g_oUndoRedoCF = new AscCommonExcel.UndoRedoCF(wb);
		AscCommonExcel.g_DefNameWorksheet = new AscCommonExcel.Worksheet(wb, -1);
		AscCommon.g_oIdCounter.Set_Load(false);

		const oBinaryFileReader = new AscCommonExcel.BinaryFileReader();
		oBinaryFileReader.Read(data, wb);
		return wb;
	}

	openWorkbook(AscCommon.getEmpty());
	AscCommonExcel.getFormulasInfo();

	function range(name) {
		return AscCommonExcel.g_oRangeCache.getAscRange(name).clone();
	}
	function add(ws, ranges, type, one, two) {
		const validation = new AscCommonExcel.CDataValidation();
		validation.asc_setType(Asc.c_oAscEDataValidationType[type]);
		validation.ranges = ranges.split(" ").map(range);
		validation.formula1 = new Asc.CDataFormula(one);
		validation.formula2 = undefined === two ? null : new Asc.CDataFormula(two);
		// as in a file that was just opened
		AscFormat.ExecuteNoHistory(function () { ws.addDataValidation(validation); }, null, []);
		return validation;
	}
	function open() {
		return openWorkbook(AscCommon.getEmpty()).getWorksheet(0);
	}
	// "A1:A3 A5: formula; formula" of each validation, in the order of the first cell
	function get(ws) {
		const result = (ws.dataValidations ? ws.dataValidations.elems : []).map(function (validation) {
			const ranges = validation.ranges.slice().sort(function (a, b) { return a.r1 - b.r1 || a.c1 - b.c1; });
			const texts = [validation.formula1, validation.formula2].filter(Boolean).map(function (formula) { return formula.text; });
			return {first : ranges[0], text : ranges.map(function (item) { return item.getName(); }).join(" ") + ": " + texts.join("; ")};
		});
		return result.sort(function (a, b) { return a.first.r1 - b.first.r1 || a.first.c1 - b.first.c1; }).map(function (item) { return item.text; });
	}
	function check(assert, validation, change, expected, message) {
		const ws = open();
		add.apply(null, [ws].concat(validation));
		const before = get(ws);
		change(ws);
		assert.deepEqual(get(ws), expected, message);
		AscCommon.History.Undo();
		assert.deepEqual(get(ws), before, message + ", undo");
		AscCommon.History.Redo();
		assert.deepEqual(get(ws), expected, message + ", redo");
	}
	const insert = function (row) { return function (ws) { ws.insertRowsBefore(row - 1, 1); }; };
	const remove = function (row) { return function (ws) { ws.removeRows(row - 1, row - 1); }; };
	const LIST = ["L3:L10", "List", "$H$1:$H$8"];
	const ABOVE = ["M3:M10", "Custom", "M1>$H$6"];
	const BETWEEN = ["N3:N10", "Whole", "$H$2", "SUM($H$1:$H$8)"];
	const BELOW = ["O3:O10", "Custom", "O5>$H4"];

	QUnit.module("References of data validations");

	QUnit.test("Inserted rows", function (assert) {
		check(assert, LIST, insert(5), ["L3:L11: $H$1:$H$9"], "List");
		check(assert, LIST, insert(1), ["L4:L11: $H$2:$H$9"], "List, before all");
		check(assert, ABOVE, insert(5), ["M3:M5 M8:M11: M1>$H$7", "M6:M7: M3>$H$7"], "Cells above");
		check(assert, ABOVE, insert(4), ["M3:M4 M7:M11: M1>$H$7", "M5:M6: M2>$H$7"], "Cells above, second row");
		check(assert, ABOVE, insert(1), ["M4:M11: M2>$H$7"], "Cells above, before all");
		check(assert, BETWEEN, insert(5), ["N3:N11: $H$2; SUM($H$1:$H$9)"], "Two formulas");
		check(assert, BETWEEN, insert(1), ["N4:N11: $H$3; SUM($H$2:$H$9)"], "Two formulas, before all");
		check(assert, BELOW, insert(5), ["O3: O6>$H4", "O4:O5: O7>$H6", "O6:O11: O8>$H7"], "Cells below");
	});

	QUnit.test("Removed rows", function (assert) {
		check(assert, LIST, remove(5), ["L3:L9: $H$1:$H$7"], "List");
		check(assert, ABOVE, remove(5), ["M3:M4 M7:M9: M1>$H$5", "M5: M4>$H$5", "M6: #REF!>$H$5"], "Cells above");
		check(assert, ABOVE, remove(2), ["M2: M1>$H$5", "M3: #REF!>$H$5", "M4:M9: M2>$H$5"], "Cells above, second row");
		check(assert, BETWEEN, remove(2), ["N2:N9: #REF!; SUM($H$1:$H$7)"], "Two formulas, the cell itself");
		check(assert, ["C4:C5", "List", "$H$1:$H$8"], function (ws) { ws.removeRows(3, 4); }, [], "All cells");
	});

	QUnit.test("Inserted and removed cells and columns", function (assert) {
		check(assert, LIST, function (ws) { ws.getRange2("H4").addCellsShiftBottom(); }, ["L3:L10: $H$1:$H$9"], "A cell of the list");
		check(assert, LIST, function (ws) { ws.getRange2("H4").deleteCellsShiftUp(); }, ["L3:L10: $H$1:$H$7"], "A removed cell of the list");
		check(assert, LIST, function (ws) { ws.insertColsBefore(0, 2); }, ["N3:N10: $J$1:$J$8"], "Columns before all");
		check(assert, LIST, function (ws) { ws.removeCols(0, 0); }, ["K3:K10: $G$1:$G$8"], "A removed column");
		check(assert, ["B2:B4", "List", "1,2,3"], insert(3), ["B2:B5: 1,2,3"], "Without references");
	});

	QUnit.test("Moved and cleared cells", function (assert) {
		const move = function (from, to, copy) { return function (ws) { ws._moveRange(range(from), range(to), copy); }; };
		check(assert, LIST, move("H1:H8", "R1:R8"), ["L3:L10: $R$1:$R$8"], "The list");
		check(assert, LIST, move("L3:L10", "R5:R12"), ["R5:R12: $H$1:$H$8"], "The cells");
		check(assert, ABOVE, move("M3:M10", "R5:R12"), ["R5:R12: R3>$H$6"], "The cells, relative");
		check(assert, ["D5", "Custom", "A1>3"], move("D5", "F9"), ["F9: A1>3"], "One cell refers to the same cell");
		check(assert, ["D5", "Custom", "A1>3"], move("A1", "B2"), ["D5: B2>3"], "A cell that one cell refers to");
		check(assert, ["D5", "Custom", "$B$2>3"], move("A1", "B2"), ["D5: #REF!>3"], "A cell that is replaced");
		const clear = function (names) { return function (ws) { ws.clearDataValidation(names.split(" ").map(range), true); }; };
		check(assert, ABOVE, clear("M3:M4"), ["M5:M10: M3>$H$6"], "The first cells cleared");
		check(assert, ABOVE, clear("M3 M8:M20 Q1"), ["M4:M7: M2>$H$6"], "Several ranges cleared");
		check(assert, ["C5:C8 A1:A3", "Custom", "H9>1"], clear("A1:A3"), ["C5:C8: J13>1"], "The first range cleared");
	});

	QUnit.test("Other sheets and names", function (assert) {
		const ws = open();
		const wb = ws.workbook;
		wb.createWorksheet(1, "Two");
		const other = wb.getWorksheet(1);
		add(other, "A1:A3", "List", "Sheet1!$H$1:$H$8");
		ws.insertRowsBefore(2, 1);
		assert.deepEqual(get(other), ["A1:A3: Sheet1!$H$1:$H$9"], "Inserted row");
		AscCommon.History.Undo();
		assert.deepEqual(get(other), ["A1:A3: Sheet1!$H$1:$H$8"], "Inserted row, undo");
		AscCommon.History.Create_NewPoint();
		ws.setName("New name");
		assert.deepEqual(get(other), ["A1:A3: 'New name'!$H$1:$H$8"], "Renamed sheet");
		ws.insertRowsBefore(2, 1);
		assert.deepEqual(get(other), ["A1:A3: 'New name'!$H$1:$H$9"], "Inserted row after that");
		AscCommon.History.Create_NewPoint();
		wb.replaceWorksheet(0, 1);
		assert.deepEqual(get(other), ["A1:A3: 'New name'!$H$1:$H$9"], "A sheet that gets another place");
		wb.replaceWorksheet(1, 0);
		AscCommon.History.Create_NewPoint();
		wb.removeWorksheet(0);
		assert.deepEqual(get(other), ["A1:A3: #REF!"], "Removed sheet");
		AscCommon.History.Undo();
		assert.deepEqual(get(other), ["A1:A3: 'New name'!$H$1:$H$9"], "Removed sheet, undo");
	});

	QUnit.test("Row with the totals of a table", function (assert) {
		const ws = open();
		["A1", "B1", "A2", "B2", "A3", "B3"].forEach(function (name) { ws.getRange2(name).setValue(name); });
		ws.getRange2("A4").setValue("below");
		ws.autoFilters.addAutoFilter("TableStyleMedium2", range("A1:B3"));
		add(ws, "A6:A8", "List", "$B$9:$B$12");
		const total = function (isOn) {
			ws.autoFilters.changeFormatTableInfo(ws.TableParts[0].DisplayName, Asc.c_oAscChangeTableStyleInfo.rowTotal, isOn);
		};
		total(true);
		assert.deepEqual(get(ws), ["A7:A9: $B$10:$B$13"], "Added");
		AscCommon.History.Undo();
		assert.deepEqual(get(ws), ["A6:A8: $B$9:$B$12"], "Added, undo");
		AscCommon.History.Redo();
		assert.deepEqual(get(ws), ["A7:A9: $B$10:$B$13"], "Added, redo");
		total(false);
		assert.deepEqual(get(ws), ["A6:A8: $B$9:$B$12"], "Removed");
	});

	QUnit.test("Changes of another person", function (assert) {
		const ws = open();
		add.apply(null, [ws].concat(LIST));
		add.apply(null, [ws].concat(ABOVE));
		ws.workbook.bRedoChanges = ws.workbook.bCollaborativeChanges = true;
		ws.insertRowsBefore(4, 1);
		ws.workbook.bRedoChanges = ws.workbook.bCollaborativeChanges = false;
		assert.deepEqual(get(ws), ["L3:L11: $H$1:$H$9", "M3:M5 M8:M11: M1>$H$7", "M6:M7: M3>$H$7"], "They only send the row");
	});

	QUnit.test("In JSON", function (assert) {
		const ws = open();
		add.apply(null, [ws].concat(BETWEEN));
		const text = JSON.stringify(new AscJsonConverter.WriterToJSON().SerDataValidations(ws.dataValidations));
		ws.dataValidations = new AscJsonConverter.ReaderFromJSON().DataValidationsFromJSON(JSON.parse(text));
		assert.deepEqual(get(ws), ["N3:N10: $H$2; SUM($H$1:$H$8)"]);
	});

	QUnit.test("The cell for which the formulas are written", function (assert) {
		const ws = open();
		const validation = add(ws, "M5:M8 L2:L3", "Custom", "H9>1");
		ws.selectionRange.activeCell = new AscCommon.CellBase(4, 12);
		const offset = validation.calculateOffset(ws);
		assert.deepEqual([offset.row, offset.col], [3, 1], "The first row and the first column of all ranges");
	});
});
