/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

// The formulas of conditional formatting rules follow the cells they refer to. What is expected is what Excel does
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
	function addRule(ws, id, ranges, formula, priority) {
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.id = id;
		rule.type = Asc.ECfType.expression;
		rule.priority = priority || 1;
		rule.ranges = ranges.split(" ").map(range);
		const element = new AscCommonExcel.CFormulaCF();
		element.Text = formula;
		rule.aRuleElements = [element];
		ws.addConditionalFormattingRule(rule);
		return rule;
	}
	function prepare(ranges, formula) {
		const ws = openWorkbook(AscCommon.getEmpty()).getWorksheet(0);
		if (ranges)
			addRule(ws, "r", ranges, formula);
		return ws;
	}
	// "A1:A3 A5: formula" of each rule, in the order of the first cell
	function getRules(ws) {
		const result = [];
		ws.forEachConditionalFormattingRules(function (rule) {
			const ranges = rule.ranges.slice().sort(function (a, b) { return a.r1 - b.r1 || a.c1 - b.c1; });
			result.push({first : ranges[0], text : ranges.map(function (item) { return item.getName(); }).join(" ") + ": " + rule.aRuleElements[0].Text});
		});
		return result.sort(function (a, b) { return a.first.r1 - b.first.r1 || a.first.c1 - b.first.c1; }).map(function (item) { return item.text; });
	}
	function check(assert, ranges, formula, change, expected, message) {
		const ws = prepare(ranges, formula);
		const before = getRules(ws);
		change(ws);
		assert.deepEqual(getRules(ws), expected, message);
		AscCommon.History.Undo();
		assert.deepEqual(getRules(ws), before, message + ", undo");
		AscCommon.History.Redo();
		assert.deepEqual(getRules(ws), expected, message + ", redo");
	}
	function insert(row) {
		return function (ws) { ws.insertRowsBefore(row - 1, 1); };
	}
	function remove(row) {
		return function (ws) { ws.removeRows(row - 1, row - 1); };
	}

	QUnit.module("References of conditional formatting rules");

	QUnit.test("Inserted rows", function (assert) {
		check(assert, "A3:A10", "A1>1", insert(1), ["A4:A11: A2>1"], "Before all");
		check(assert, "A3:A10", "A1>1", insert(3), ["A4:A5: A1>1", "A6:A11: A4>1"], "Between the rule and its cells");
		check(assert, "A3:A10", "A1>1", insert(5), ["A3:A5 A8:A11: A1>1", "A6:A7: A3>1"], "Within the rule");
		check(assert, "B3:B10", "B5>1", insert(5), ["B3:B5: B6>1", "B6:B11: B8>1"], "Cells below");
		check(assert, "C3:C10", "$H$4>1", insert(4), ["C3:C11: $H$5>1"], "Absolute");
		check(assert, "C3:C10", "$H$4>1", insert(5), ["C3:C11: $H$4>1"], "Absolute, before");
		check(assert, "D3:D10", "$H4>1", insert(5), ["D3 D6:D11: $H4>1", "D4:D5: $H6>1"], "Relative row");
		check(assert, "E3:E10", "SUM($H$2:$H$8)>1", insert(5), ["E3:E11: SUM($H$2:$H$9)>1"], "Area");
		check(assert, "F3:F10", "F3>F2", insert(5), ["F3:F5 F7:F11: F3>F2", "F6: F6>F4"], "The cell above");
		check(assert, "J3:J10", "SUM(H$2:H3)>1", insert(5), ["J3:J11: SUM(H$2:H3)>1"], "Running total");
		check(assert, "K5:K10", "K3>1", insert(2), ["K6:K11: K4>1"], "Before the rule and its cells");
	});

	QUnit.test("Removed rows", function (assert) {
		check(assert, "A3:A10", "A1>1", remove(2), ["A2: A1>1", "A3: #REF!>1", "A4:A9: A2>1"], "Before the rule");
		check(assert, "C3:C10", "$H$4>1", remove(4), ["C3:C9: #REF!>1"], "The cell itself");
		check(assert, "E3:E10", "SUM($H$2:$H$8)>1", remove(4), ["E3:E9: SUM($H$2:$H$7)>1"], "Area");
		check(assert, "F3:F10", "F3>F2", remove(5), ["F3:F4 F6:F9: F3>F2", "F5: F5>#REF!"], "The cell above");
		check(assert, "J3:J10", "SUM(H$2:H3)>1", remove(5), ["J3:J9: SUM(H$2:H3)>1"], "Running total");
	});

	QUnit.test("Inserted and removed cells and columns", function (assert) {
		const cells = function (name, isRemoved) {
			return function (ws) {
				const cell = ws.getRange2(name);
				if (isRemoved)
					cell.deleteCellsShiftUp();
				else
					cell.addCellsShiftBottom();
			};
		};
		check(assert, "D3:D10", "$H4>1", cells("H4"), ["D3:D10: $H5>1"], "A cell of the formula");
		check(assert, "D3:D10", "$H4>1", cells("H4", true), ["D3: #REF!>1", "D4:D10: $H4>1"], "A removed cell");
		check(assert, "F3:F10", "F3>F2", cells("F3"), ["F4: F4>F2", "F5:F11: F5>F4"], "A cell of the rule");
		check(assert, "B2:F2", "A2>$A$1", function (ws) { ws.insertColsBefore(0, 1); }, ["C2:G2: B2>$B$1"], "A column before all");
		check(assert, "B2:F2", "A2>$A$1", function (ws) { ws.insertColsBefore(3, 1); }, ["B2:D2 F2:G2: A2>$A$1", "E2: C2>$A$1"], "A column within");
	});

	QUnit.test("Two ranges, other sheets, colour scales", function (assert) {
		check(assert, "A3:A5 C8:C9", "$H$2>A3", insert(1), ["A4:A6 C9:C10: $H$3>A4"], "Two ranges");

		const ws = prepare();
		const wb = ws.workbook;
		wb.createWorksheet(1, "Two");
		const other = wb.getWorksheet(1);
		addRule(other, "o", "A1:A3", ws.getName() + "!$A$5>A1");
		const rule = addRule(ws, "s", "A1:A9", "");
		const scale = new AscCommonExcel.CColorScale();
		const value = new AscCommonExcel.CConditionalFormatValueObject();
		value.Type = AscCommonExcel.ECfvoType.Formula;
		value.Val = "$H$5";
		scale.aCFVOs = [value];
		rule.aRuleElements = [scale];
		const getValue = function () { return ws.getCFRuleById("s").aRuleElements[0].aCFVOs[0].Val; };
		ws.insertRowsBefore(0, 1);
		assert.strictEqual(getValue(), "$H$6", "Colour scale");
		assert.deepEqual(getRules(other), ["A1:A3: Sheet1!$A$6>A1"], "Another sheet");
		AscCommon.History.Undo();
		assert.strictEqual(getValue(), "$H$5", "Colour scale, undo");
		assert.deepEqual(getRules(other), ["A1:A3: Sheet1!$A$5>A1"], "Another sheet, undo");

		ws.setName("New name");
		assert.deepEqual(getRules(other), ["A1:A3: 'New name'!$A$5>A1"], "Renamed sheet");
		ws.setName("Sheet1");
		AscCommon.History.Create_NewPoint();
		wb.removeWorksheet(0);
		assert.deepEqual(getRules(other), ["A1:A3: #REF!>A1"], "Removed sheet");
	});

	QUnit.test("Moved, copied and cleared cells", function (assert) {
		const move = function (from, to, copy) {
			return function (ws) { ws._moveRange(range(from), range(to), copy); };
		};
		check(assert, "C3:C10", "$H$4>1", move("H4", "M20"), ["C3:C10: $M$20>1"], "The cell of the formula");
		check(assert, "F3:F10", "F3>F2", move("F3:F10", "M5:M12"), ["M5:M12: M5>M4"], "The rule");
		check(assert, "F3:F10", "F3>F2", move("F3:F10", "M5:M12", true), ["F3:F10: F3>F2", "M5:M12: M5>M4"], "A copy");
		check(assert, "F3:F10", "F3>F2", function (ws) {
			AscCommon.History.Create_NewPoint();
			ws.clearConditionalFormattingRulesByRanges([range("F1:F5")]);
		}, ["F6:F10: F6>F5"], "The first cells are cleared");
	});

	QUnit.test("Moved to another sheet", function (assert) {
		const ws = prepare("F3:F10", "F3>F2");
		const other = ws.workbook.createWorksheet(1, "Other");
		addRule(other, "o", "A1:A3", "Sheet1!$H$4>A1");
		ws._moveRange(range("F3:F10"), range("M5:M12"), false, other);
		assert.deepEqual(getRules(ws), [], "Nothing stays");
		assert.deepEqual(getRules(other), ["A1:A3: Sheet1!$H$4>A1", "M5:M12: M5>M4"], "The rule is on the other sheet");
		AscCommon.History.Undo();
		assert.deepEqual(getRules(ws), ["F3:F10: F3>F2"], "Undo");
		assert.deepEqual(getRules(other), ["A1:A3: Sheet1!$H$4>A1"], "Undo, the other sheet");
	});

	QUnit.test("Settings of Denmark", function (assert) {
		const separators = [AscCommon.FormulaSeparators.digitSeparator, AscCommon.FormulaSeparators.functionArgumentSeparator];
		AscCommon.parserHelp.setDigitSeparator(",");
		check(assert, "F3:F10", "MAX(F3,1.5)>2.5", insert(1), ["F4:F11: MAX(F4,1.5)>2.5"], "Inserted row");
		check(assert, "F3:F10", "MAX(1,2)>F3", function (ws) {
			AscCommon.History.Create_NewPoint();
			ws.clearConditionalFormattingRulesByRanges([range("F1:F5")]);
		}, ["F6:F10: MAX(1,2)>F6"], "Cleared cells");
		AscCommon.parserHelp.setDigitSeparator(separators[0]);
		assert.strictEqual(AscCommon.FormulaSeparators.functionArgumentSeparator, separators[1], "Separators as before");
	});

	QUnit.test("A copied sheet has its own rules", function (assert) {
		const ws = prepare("A3:A10", "$H$4>1");
		const wb = ws.workbook;
		AscCommon.History.Create_NewPoint();
		wb.copyWorksheet(0, 1, "Copy");
		const copy = wb.getWorksheet(1);
		assert.deepEqual(getRules(copy), ["A3:A10: $H$4>1"], "Copy");
		ws.insertRowsBefore(0, 1);
		assert.deepEqual(getRules(ws), ["A4:A11: $H$5>1"], "Original");
		assert.deepEqual(getRules(copy), ["A3:A10: $H$4>1"], "The copy stays");
	});
});
