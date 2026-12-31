/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

// Which formulas opening a file recalculates. Each test builds a sheet, sets the cached values a file would
// carry, writes it to Editor.bin and opens it again through BinaryFileReader, like the editor opens a file.
$(function () {

	const CellValueType = AscCommon.CellValueType;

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

	// B1:B4 = x, y, z, (empty); A1:A4 = {=B1:B4}; C1 = A4; C2 = A2; C3 = B1&"!"
	function fillSheet(ws, arrayFormula) {
		ws.getRange2("B1").setValue("x");
		ws.getRange2("B2").setValue("y");
		ws.getRange2("B3").setValue("z");
		const arrayRange = ws.getRange2("A1:A4");
		arrayRange.setValue(arrayFormula || "=B1:B4", null, null, arrayRange.bbox);
		ws.getRange2("C1").setValue("=A4");
		ws.getRange2("C2").setValue("=A2");
		ws.getRange2("C3").setValue("=B1&\"!\"");
	}

	// Replaces the value a cell carries into the file, null writes the cell without a value
	function setCachedValue(ws, ref, value) {
		const bbox = AscCommonExcel.g_oRangeCache.getAscRange(ref);
		ws._getCell(bbox.r1, bbox.c1, function (cell) {
			if (null === value) {
				cell.cleanText();
			} else {
				cell.setTypeInternal(CellValueType.String);
				cell.setValueTextInternal(value);
			}
		});
	}

	function setCachedNumber(ws, ref, value) {
		const bbox = AscCommonExcel.g_oRangeCache.getAscRange(ref);
		ws._getCell(bbox.r1, bbox.c1, function (cell) {
			cell.setTypeInternal(CellValueType.Number);
			cell.setValueNumberInternal(value);
		});
	}

	function saveAndOpen(wb) {
		return openWorkbook(new AscCommonExcel.BinaryFileWriter(wb).Write());
	}

	// Builds a workbook with prepare(wb, ws), writes it to Editor.bin and opens that
	function reopen(prepare) {
		const sourceWb = openWorkbook(AscCommon.getEmpty());
		prepare(sourceWb, sourceWb.getWorksheet(0));
		return saveAndOpen(sourceWb);
	}

	// Cells that opening marked for recalculation
	function getCellsToRecalc(wb) {
		const names = {};
		wb.dependencyFormulas._foreachChanged(function (cell) {
			if (cell) {
				names[cell.getName()] = true;
			}
		});
		return Object.keys(names).sort();
	}

	function getValues(ws, refs) {
		return refs.map(function (ref) {
			return ws.getRange2(ref).getValue();
		});
	}

	// The values stored in the cells, read without the getters that calculate a dirty cell
	function getStoredValues(ws, refs) {
		return refs.map(function (ref) {
			const bbox = AscCommonExcel.g_oRangeCache.getAscRange(ref);
			let res;
			ws._getCellNoEmpty(bbox.r1, bbox.c1, function (cell) {
				if (cell.getIsDirty()) {
					res = "dirty";
				} else {
					res = CellValueType.String === cell.type ? cell.text : cell.number;
				}
			});
			return res;
		});
	}

	QUnit.module("Recalculation on open");

	QUnit.test("Blank member of a calculated array keeps its cached blank, formulas read it as empty", function (assert) {
		// Google Sheets writes a blank array result, e.g. of UNIQUE over a column with an empty cell, as a cell
		// without a value, and saves no fullCalcOnLoad
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			ws.getRange2("E1").setValue("=A4+F1");
			ws.getRange2("F1").setValue("0");
			setCachedValue(ws, "A4", null);
			setCachedValue(ws, "C1", "cached"); // =A4
			setCachedValue(ws, "C3", "cached");
			setCachedValue(ws, "E1", "cached");
		});
		const ws = wb.getWorksheet(0);

		assert.deepEqual(getCellsToRecalc(wb), [], "Nothing is marked for recalculation");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getStoredValues(ws, ["A1", "A2", "A3", "A4"]), ["x", "y", "z", null], "Array keeps its cached values, A4 stays blank");
		assert.deepEqual(getValues(ws, ["A4", "C1", "C3"]), ["", "cached", "cached"], "A4 and the dependents keep their cached values");

		ws.getRange2("F1").setValue("1");
		assert.strictEqual(ws.getRange2("E1").getValue(), "1", "Editing another input of a dependent: A4 is read as empty, not #NUM!");
		ws.getRange2("G1").setValue("=A4");
		ws.getRange2("G2").setValue("=COUNTA(A1:A4)");
		assert.deepEqual(getValues(ws, ["G1", "G2"]), ["0", "3"], "Formulas typed after open read A4 as empty");

		ws.getRange2("B4").setValue("w");
		assert.deepEqual(getValues(ws, ["A4", "C1", "G2"]), ["w", "w", "4"], "Editing an input recalculates the array and its dependents");
	});

	QUnit.test("Blank head of a calculated array is recalculated, blank members keep their cached blank", function (assert) {
		// A head without a value is marked like any formula without a value (setFormulaOpen)
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "A1", null);
			setCachedValue(ws, "A2", "cached");
			setCachedValue(ws, "A4", null);
		});
		const ws = wb.getWorksheet(0);

		assert.deepEqual(getCellsToRecalc(wb), ["A1"], "Only the head is marked");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A1", "A2", "A4"]), ["x", "cached", ""], "Head is calculated, members keep their cached values");
	});

	QUnit.test("Array whose only value is its head is recalculated with its dependents", function (assert) {
		// A two-cell array with a blank second result looks like a file that saved only the head value: the open
		// rule cannot tell them apart and keeps the previous behaviour for both
		const wb = reopen(function (wb, ws) {
			ws.getRange2("B1").setValue("x");
			const arrayRange = ws.getRange2("A1:A2");
			arrayRange.setValue("=B1:B2", null, null, arrayRange.bbox);
			ws.getRange2("C1").setValue("=A2");
			setCachedValue(ws, "A2", null);
			setCachedValue(ws, "C1", "cached");
		});
		const ws = wb.getWorksheet(0);

		assert.deepEqual(getCellsToRecalc(wb), ["A2"], "The member without a value is marked");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A1", "A2", "C1"]), ["x", "0", "0"], "Member and dependent are calculated");
	});

	QUnit.test("Blank member takes the calculated value once its array is recalculated", function (assert) {
		// sdkjs calculates an empty array result as 0, like Excel; until then the cached blank is shown
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "A4", null);
			setCachedValue(ws, "C1", "cached"); // =A4
		});
		const ws = wb.getWorksheet(0);
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A4", "C1"]), ["", "cached"], "Cached values after open");

		ws.getRange2("B1").setValue("q");
		assert.deepEqual(getValues(ws, ["A1", "A4", "C1"]), ["q", "0", "0"], "Editing an input recalculates the whole array and its dependents");
	});

	QUnit.test("setFormulaOpen marks an array head without a value", function (assert) {
		// Readers that have no array step (the JSON import) rely on it
		const wb = openWorkbook(AscCommon.getEmpty());
		const ws = wb.getWorksheet(0);
		const manager = new AscCommonExcel.InitOpenManager(null, wb);
		const formula = new AscCommonExcel.OpenFormula();
		formula.t = Asc.ECellFormulaType.cellformulatypeArray;
		formula.ref = "A1:A4";
		formula.v = "B1:B4";
		const cell = new AscCommonExcel.Cell(ws);
		cell.setRowCol(0, 0);
		const tmp = {ws: ws, cell: cell, formula: formula, sharedFormulas: {}, prevFormulas: {}, siFormulas: {}, formulaArray: []};
		try {
			manager.setFormulaOpen(tmp);
			assert.deepEqual(getCellsToRecalc(wb), ["A1"], "Head is marked");
		} finally {
			wb.dependencyFormulas.changedCell = null;
			wb.dependencyFormulas.changedRange = null;
		}
	});

	QUnit.test("setArrayFormulasOpen marks a blank head of a calculated array on its own (the XML open path)", function (assert) {
		// The binary reader marks a blank head through setFormulaOpen, per cell. The XML reader (sdkjs-ooxml) has no
		// such step, so setArrayFormulasOpen must mark the head itself. Reopen a calculated array with a blank head,
		// clear what setFormulaOpen marked, and run the array loop alone: it must still mark the head, not the members.
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "A1", null); // blank head
			setCachedValue(ws, "A2", "cached"); // a member with a value: the array was calculated
			setCachedValue(ws, "A4", null); // blank member
		});
		const ws = wb.getWorksheet(0);
		wb.dependencyFormulas.changedCell = null;
		wb.dependencyFormulas.changedRange = null;

		let parsed;
		ws._getCell(0, 0, function (cell) {
			parsed = cell.formulaParsed;
		});
		const manager = new AscCommonExcel.InitOpenManager(null, wb);
		manager.setArrayFormulasOpen({ws: ws, formulaArray: [parsed]});

		assert.deepEqual(getCellsToRecalc(wb), ["A1"], "The loop marks the blank head, not its blank members");
	});

	QUnit.test("Formulas without a value that read a blank array member are calculated from it", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "A4", null);
			setCachedValue(ws, "C1", null); // =A4
		});
		const ws = wb.getWorksheet(0);

		assert.deepEqual(getCellsToRecalc(wb), ["C1"], "Only the formula without a value is marked");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A4", "C1"]), ["", "0"], "It reads the blank member as empty, not #NUM!");
	});

	QUnit.test("Array formula that saved only its head value is recalculated with its dependents", function (assert) {
		// A writer may save the head's value only: the array may never have been calculated
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			["A2", "A3", "A4"].forEach(function (ref) {
				setCachedValue(ws, ref, null);
			});
			setCachedValue(ws, "C2", "cached"); // =A2
		});
		const ws = wb.getWorksheet(0);

		assert.deepEqual(getCellsToRecalc(wb), ["A2", "A3", "A4"], "Members without a value are marked");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A1", "A2", "A3", "A4"]), ["x", "y", "z", "0"], "Members are calculated");
		assert.strictEqual(ws.getRange2("C2").getValue(), "y", "Their dependents are recalculated");
	});

	QUnit.test("Blank members of a dynamic array (cm) are recalculated with their dependents", function (assert) {
		// Calculating a dynamic array may resize it, so it keeps the rule of an array that was never calculated
		const isSupportDynamicArrays = AscCommonExcel.bIsSupportDynamicArrays;
		AscCommonExcel.bIsSupportDynamicArrays = true;
		try {
			const wb = reopen(function (wb, ws) {
				fillSheet(ws);
				setCachedValue(ws, "A4", null);
				ws._getCell(0, 0, function (cell) {
					cell.getFormulaParsed().cm = 1;
				});
			});
			let cm;
			wb.getWorksheet(0)._getCell(0, 0, function (cell) {
				cm = cell.getFormulaParsed().cm;
			});
			assert.strictEqual(cm, 1, "cm is saved and read back");
			assert.deepEqual(getCellsToRecalc(wb), ["A4"], "The blank member is marked");
			wb.dependencyFormulas.calcTree();
			const ws = wb.getWorksheet(0);
			assert.deepEqual(getValues(ws, ["A1", "A2", "A3", "A4"]), ["x", "y", "z", "0"], "The blank member is calculated");
			assert.strictEqual(ws.getRange2("C1").getValue(), "0", "Its dependent is recalculated");
		} finally {
			AscCommonExcel.bIsSupportDynamicArrays = isSupportDynamicArrays;
		}
	});

	QUnit.test("Two-dimensional array: only its blank members keep their cached blank", function (assert) {
		const wb = reopen(function (wb, ws) {
			["x", "y", "z", "u", "v"].forEach(function (v, i) {
				ws.getRange2(["B1", "C1", "B2", "C2", "B3"][i]).setValue(v);
			});
			const arrayRange = ws.getRange2("E1:F3");
			arrayRange.setValue("=B1:C3", null, null, arrayRange.bbox);
			setCachedValue(ws, "F3", null);
		});
		const ws = wb.getWorksheet(0);

		assert.deepEqual(getCellsToRecalc(wb), [], "Nothing is marked for recalculation");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["E1", "F1", "E2", "F2", "E3", "F3"]), ["x", "y", "z", "u", "v", ""], "Cached values are kept");
	});

	QUnit.test("Horizontal array on another sheet keeps its blank member", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			const ws2 = wb.createWorksheet(1, "Second");
			["x", "y", "z"].forEach(function (v, i) {
				ws2.getRange2(["A1", "B1", "C1"][i]).setValue(v);
			});
			const arrayRange = ws2.getRange2("A2:D2");
			arrayRange.setValue("=A1:D1", null, null, arrayRange.bbox);
			ws2.getRange2("A3").setValue("=D2");
			// only its head has a value: recalculated, on this sheet
			ws2.getRange2("F1").setValue("v");
			const headOnlyRange = ws2.getRange2("F2:G2");
			headOnlyRange.setValue("=F1:G1", null, null, headOnlyRange.bbox);
			setCachedValue(ws2, "D2", null);
			setCachedValue(ws2, "A3", "cached");
			setCachedValue(ws2, "G2", null);
		});
		const ws2 = wb.getWorksheetByName("Second");

		assert.deepEqual(getCellsToRecalc(wb), ["G2"], "Only the member of the head-only array is marked");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws2, ["A2", "B2", "C2", "D2", "A3"]), ["x", "y", "z", "", "cached"], "Cached values are kept");
		assert.deepEqual(getValues(ws2, ["F2", "G2"]), ["v", "0"], "The marked member is calculated on its own sheet");
		ws2.getRange2("A4").setValue("=D2+1");
		assert.strictEqual(ws2.getRange2("A4").getValue(), "1", "Formulas read the blank member as empty");
	});

	QUnit.test("A formula without a value that is not an array member still reads as #NUM!", function (assert) {
		// Scope guard, not an endorsement of #NUM!: only blank array results read as empty, other formula cells without
		// values keep main's behaviour. If that behaviour is changed on purpose, update this test.
		const wb = openWorkbook(AscCommon.getEmpty());
		const ws = wb.getWorksheet(0);
		ws.getRange2("B1").setValue("=1+1");
		ws._getCell(0, 1, function (cell) {
			cell.cleanText();
		});
		ws._getCellNoEmpty(0, 1, function (cell) {
			assert.strictEqual(cell.isBlankArrayResult(), false, "Not a blank array result");
		});
		const parsed = new AscCommonExcel.parserFormula("B1+1", null, ws);
		parsed.parse();
		assert.strictEqual(parsed.calculate().getValue(), "#NUM!", "B1 is read as a number without a value");
	});

	QUnit.test("An empty string is a value: it marks the array as calculated", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			["A2", "A3"].forEach(function (ref) {
				setCachedValue(ws, ref, "");
			});
			setCachedValue(ws, "A4", null);
		});

		assert.deepEqual(getCellsToRecalc(wb), [], "Nothing is marked for recalculation");
	});

	QUnit.test("A cell being calculated or waiting for its calculation is not a blank array result", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "A4", null);
		});
		const ws = wb.getWorksheet(0);
		wb.dependencyFormulas.calcTree();

		ws._getCellNoEmpty(3, 0, function (cell) {
			assert.strictEqual(cell.isBlankArrayResult(), true, "Blank member");
			cell.setIsCalc(true);
			assert.strictEqual(cell.isBlankArrayResult(), false, "While it is calculated");
			cell.setIsCalc(false);
			// a calculation skipped by the recursion limit leaves the cell dirty
			cell._checkDirty = function () {};
			try {
				cell.setIsDirty(true);
				assert.strictEqual(cell.isBlankArrayResult(), false, "While it waits for its calculation");
			} finally {
				delete cell._checkDirty;
				cell.setIsDirty(false);
				cell._hasChanged = false;
			}
		});
	});

	QUnit.test("Saving keeps a blank array member blank", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "A4", null);
		});
		wb.dependencyFormulas.calcTree();

		const savedWb = saveAndOpen(wb);
		assert.deepEqual(getStoredValues(savedWb.getWorksheet(0), ["A3", "A4"]), ["z", null], "A4 is saved without a value");
		assert.deepEqual(getCellsToRecalc(savedWb), [], "Opening the saved file marks nothing");
	});

	QUnit.test("Lookups over an array with a blank member on another sheet keep their cached values", function (assert) {
		// e.g. VLOOKUP(..., Sheet1!A:B, ...) over a UNIQUE result, the case that recalculated whole workbooks on open
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			const lookupWs = wb.createWorksheet(1, "Lookup");
			lookupWs.getRange2("A1").setValue("=VLOOKUP(\"y\",Sheet1!A:A,1,FALSE)");
			lookupWs.getRange2("A2").setValue("=COUNTA(Sheet1!A:A)");
			setCachedValue(ws, "A4", null);
			setCachedValue(lookupWs, "A1", "cached");
			setCachedValue(lookupWs, "A2", "cached");
		});
		const lookupWs = wb.getWorksheetByName("Lookup");

		assert.deepEqual(getCellsToRecalc(wb), [], "Nothing is marked for recalculation");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(lookupWs, ["A1", "A2"]), ["cached", "cached"], "Lookups keep their cached values");

		wb.getWorksheet(0).getRange2("B2").setValue("v");
		assert.deepEqual(getValues(lookupWs, ["A1", "A2"]), ["#N/A", "4"], "Editing an input recalculates the lookups");
	});

	QUnit.test("Approximate and binary lookups over a blank array member read it as empty", function (assert) {
		// these searches read the cells through a Range (ws.getCell3), not a Cell
		const wb = reopen(function (wb, ws) {
			["1", "2", "3"].forEach(function (v, i) {
				ws.getRange2("B" + (i + 1)).setValue(v);
			});
			const arrayRange = ws.getRange2("A1:A4");
			arrayRange.setValue("=B1:B4", null, null, arrayRange.bbox);
			setCachedValue(ws, "A4", null);
		});
		const ws = wb.getWorksheet(0);
		wb.dependencyFormulas.calcTree();

		ws.getRange2("D1").setValue("=XLOOKUP(2.5,A1:A4,A1:A4,\"none\",-1)");
		ws.getRange2("D2").setValue("=XMATCH(3,A1:A4,0,2)");
		ws.getRange2("D3").setValue("=XMATCH(2,A1:A4,0,-2)");
		assert.deepEqual(getValues(ws, ["D1", "D2", "D3"]), ["2", "3", "2"], "Lookups are calculated");
	});

	QUnit.test("Only a blank member of an array read from a file counts as a blank array result", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "A4", null);
		});
		const ws = wb.getWorksheet(0);
		wb.dependencyFormulas.calcTree();

		function isBlankArrayResult(ref) {
			let res;
			ws._getCellNoEmpty(AscCommonExcel.g_oRangeCache.getAscRange(ref).r1, 0, function (cell) {
				res = cell.isBlankArrayResult();
			});
			return res;
		}
		assert.deepEqual([isBlankArrayResult("A3"), isBlankArrayResult("A4")], [false, true], "Cell: only the blank member");
		assert.strictEqual(ws.getRange2("A4").isBlankArrayResult(), true, "Range proxies the cell");
		ws.getRange2("B1").setValue("q");
		assert.strictEqual(isBlankArrayResult("A4"), false, "Not any more once the array is recalculated");
	});

	QUnit.test("Array formula without cached values is calculated on open", function (assert) {
		// e.g. a file written by a library that does not calculate formulas
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			["A1", "A2", "A3", "A4"].forEach(function (ref) {
				setCachedValue(ws, ref, null);
			});
			setCachedValue(ws, "C1", "cached");
			setCachedValue(ws, "C2", "cached");
		});
		const ws = wb.getWorksheet(0);

		assert.deepEqual(getCellsToRecalc(wb), ["A1", "A2", "A3", "A4"], "The whole array is marked for recalculation");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A1", "A2", "A3", "A4"]), ["x", "y", "z", "0"], "All members are calculated");
		assert.deepEqual(getValues(ws, ["C1", "C2"]), ["0", "y"], "Dependents of the members are recalculated");
	});

	QUnit.test("Several arrays on a sheet are handled each on its own", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			const secondRange = ws.getRange2("D1:D4");
			secondRange.setValue("=B1:B4", null, null, secondRange.bbox);
			setCachedValue(ws, "A4", null);
			["D1", "D2", "D3", "D4"].forEach(function (ref) {
				setCachedValue(ws, ref, null);
			});
		});
		const ws = wb.getWorksheet(0);

		assert.deepEqual(getCellsToRecalc(wb), ["D1", "D2", "D3", "D4"], "Only the array that was never calculated is marked");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A4", "D1", "D4"]), ["", "x", "0"], "The calculated array keeps its blank member");
	});

	QUnit.test("Volatile array formula is calculated on open", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws, "=IF(RAND()>=0,B1:B4)");
			setCachedValue(ws, "A4", null);
		});
		const ws = wb.getWorksheet(0);

		let isVolatile;
		ws._getCell(0, 0, function (cell) {
			isVolatile = cell.getFormulaParsed().ca;
		});
		assert.strictEqual(isVolatile, true, "Formula is volatile");
		assert.deepEqual(getCellsToRecalc(wb), ["A1", "A2", "A3", "A4"], "The whole array is marked for recalculation");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A1", "A2", "A3", "A4"]), ["x", "y", "z", "0"], "All members are calculated");
	});

	QUnit.test("fullCalcOnLoad keeps recalculating array members without values", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "A4", null);
			setCachedValue(ws, "C3", "cached");
			wb.calcPr.fullCalcOnLoad = true;
		});
		const ws = wb.getWorksheet(0);

		assert.strictEqual(wb.calcPr.fullCalcOnLoad, true, "Flag is read");
		// fullCalcOnLoad is honoured like Excel: every calculable formula is recalculated while the workbook opens,
		// so nothing is left to mark and cached values are replaced by calculated ones (see logicalTests).
		assert.deepEqual(getCellsToRecalc(wb), [], "Everything was recalculated on open");
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(getValues(ws, ["A4", "C3"]), ["0", "x!"], "Member is calculated, cached values are recalculated");
		assert.strictEqual(saveAndOpen(wb).calcPr.fullCalcOnLoad, true, "Flag is kept on save");
	});

	QUnit.test("fullCalcOnLoad recalculates external links", function (assert) {
		const wb = reopen(function (wb, ws) {
			wb.addExternalReferencesAfterParseFormulas({"book.xlsx": [{sheet: "Sheet1"}]});
			const externalReference = wb.getExternalReferenceById("book.xlsx");
			const externalSheetDataSet = externalReference.getSheetDataSetByName("Sheet1");
			externalSheetDataSet.getRow(1, true).getCell(0, true).CellValue = "10";
			ws.getRange2("A1").setValue("=[book.xlsx]Sheet1!A1");
			setCachedValue(ws, "A1", "cached");
			wb.calcPr.fullCalcOnLoad = true;
		});
		const ws = wb.getWorksheet(0);

		assert.strictEqual(ws.getRange2("A1").getValue(), "10", "External link is calculated after links are initialized");
	});

	QUnit.test("fullCalcOnLoad keeps cached values of functions that cannot be calculated", function (assert) {
		const wb = reopen(function (wb, ws) {
			ws.getRange2("A1").setValue("2");
			ws.getRange2("A2").setValue("=MYUDF(A1)");
			ws.getRange2("A3").setValue("=RTD(\"ExcelRTD.RTDFunctions\", \"server\")");
			setCachedValue(ws, "A2", "saved custom");
			setCachedValue(ws, "A3", "saved rtd");
			wb.calcPr.fullCalcOnLoad = true;
		});
		const ws = wb.getWorksheet(0);

		assert.strictEqual(ws.getRange2("A2").getValue(), "saved custom", "Unknown or custom function keeps its cached value");
		assert.strictEqual(ws.getRange2("A3").getValue(), "saved rtd", "Known but unimplemented function keeps its cached value");
	});

	QUnit.test("fullCalcOnLoad does not keep saved values for defined names used by INDIRECT", function (assert) {
		const wb = reopen(function (wb, ws) {
			wb.addDefName("Feed", "RTD(\"ExcelRTD.RTDFunctions\", \"server\")");
			ws.getRange2("A1").setValue("=INDIRECT(\"Feed\")");
			setCachedValue(ws, "A1", "saved");
			wb.calcPr.fullCalcOnLoad = true;
		});
		const ws = wb.getWorksheet(0);

		assert.strictEqual(ws.getRange2("A1").getValue(), "#REF!", "INDIRECT sees the calculated name result");
	});

	QUnit.test("fullCalcOnLoad opens a workbook with a recursive defined name", function (assert) {
		const wb = reopen(function (wb, ws) {
			// Parse the cell before the recursive name exists, so test setup does not calculate it.
			ws.getRange2("A1").setValue("=Self");
			wb.addDefName("Self", "Self+1");
			setCachedValue(ws, "A1", "saved");
			wb.calcPr.fullCalcOnLoad = true;
		});
		const ws = wb.getWorksheet(0);

		assert.strictEqual(ws.getRange2("A1").getValue(), "saved", "The saved cell value is kept");
	});

	QUnit.test("fullCalcOnLoad uses iterative calculation settings from the file", function (assert) {
		const wb = reopen(function (wb, ws) {
			ws.getRange2("A1").setValue("=(B1+C1)/2");
			ws.getRange2("B1").setValue("=A1");
			ws.getRange2("C1").setValue("10");
			setCachedValue(ws, "A1", "0");
			setCachedValue(ws, "B1", "0");
			wb.calcPr.iterate = true;
			wb.calcPr.iterateCount = 1000;
			wb.calcPr.iterateDelta = 0;
			wb.calcPr.fullCalcOnLoad = true;
		});
		const ws = wb.getWorksheet(0);

		assert.strictEqual(ws.getRange2("A1").getValue(), "10", "Circular reference converges");
		assert.strictEqual(ws.getRange2("B1").getValue(), "10", "Dependent circular reference converges");
	});

	QUnit.test("fullCalcOnLoad keeps cached values of uncalculable formulas and their names", function (assert) {
		const wb = reopen(function (wb, ws) {
			wb.addDefName("Feed", "RTD(\"ExcelRTD.RTDFunctions\", \"server\")");
			wb.addDefName("NestedFeed", "Feed");

			ws.getRange2("B2").setValue("=1+1");
			ws.getRange2("C1").setValue("=1+1");
			ws.getRange2("C2").setValue("=MYUDF(C1)");
			ws.getRange2("C3").setValue("=RTD(\"ExcelRTD.RTDFunctions\", C1&\"\")");
			ws.getRange2("C4").setValue("=C2&\"!\"");
			ws.getRange2("C5").setValue("=C3*2");
			ws.getRange2("D1").setValue("=Feed");
			ws.getRange2("D2").setValue("=NestedFeed");
			ws.getRange2("E1").setValue("=C1+1");

			const ws2 = wb.createWorksheet(null, "Sheet2");
			ws2.getRange2("B1").setValue("=MYUDF(Sheet1!B2)");

			setCachedValue(ws, "C2", "udf-saved");
			setCachedNumber(ws, "C3", 21);
			setCachedValue(ws, "C4", "old");
			setCachedNumber(ws, "C5", 0);
			setCachedValue(ws, "D1", "feed-saved");
			setCachedValue(ws, "D2", "nested-feed-saved");
			setCachedValue(ws2, "B1", "cross-sheet-saved");
			setCachedValue(ws, "E1", "old");
			wb.calcPr.fullCalcOnLoad = true;
		});
		const ws = wb.getWorksheet(0);
		const ws2 = wb.getWorksheetByName("Sheet2");

		assert.strictEqual(ws.getRange2("C2").getValue(), "udf-saved", "Custom function with a formula argument keeps its cached value");
		assert.strictEqual(ws.getRange2("C3").getValue(), "21", "RTD with a formula argument keeps its cached value");
		assert.strictEqual(ws2.getRange2("B1").getValue(), "cross-sheet-saved", "Cross-sheet custom function keeps its cached value");
		assert.strictEqual(ws.getRange2("D1").getValue(), "feed-saved", "Defined name with RTD keeps its cached value");
		assert.strictEqual(ws.getRange2("D2").getValue(), "nested-feed-saved", "Nested defined name keeps its cached value");
		assert.strictEqual(ws.getRange2("C4").getValue(), "udf-saved!", "Dependent formula reads the saved custom function value");
		assert.strictEqual(ws.getRange2("C5").getValue(), "42", "Dependent formula reads the saved RTD value");
		assert.strictEqual(ws.getRange2("E1").getValue(), "3", "Ordinary dependent formula is recalculated");
	});

	QUnit.test("fullCalcOnLoad off keeps cached values", function (assert) {
		const wb = reopen(function (wb, ws) {
			fillSheet(ws);
			setCachedValue(ws, "C3", "cached");
			wb.calcPr.fullCalcOnLoad = false;
		});
		const ws = wb.getWorksheet(0);

		assert.strictEqual(wb.calcPr.fullCalcOnLoad, false, "Flag is read");
		assert.deepEqual(getCellsToRecalc(wb), [], "Nothing is marked for recalculation");
		wb.dependencyFormulas.calcTree();
		assert.strictEqual(ws.getRange2("C3").getValue(), "cached", "Cached value is kept");
	});

	QUnit.module("Formulas the parser can't read");

	// cells: [ref, OpenFormula properties]; returns the formulas written for them
	function openAndWriteFormulas(cells, prepare) {
		const wb = openWorkbook(AscCommon.getEmpty());
		if (prepare) {
			prepare(wb);
		}
		const ws = wb.getWorksheet(0);
		const manager = new AscCommonExcel.InitOpenManager(null, wb);
		const tmp = {ws: ws, cell: new AscCommonExcel.Cell(ws), formula: new AscCommonExcel.OpenFormula(),
			sharedFormulas: {}, prevFormulas: {}, siFormulas: {}, formulaArray: []};
		cells.forEach(function (item) {
			const bbox = AscCommonExcel.g_oRangeCache.getAscRange(item[0]);
			tmp.cell.clear();
			tmp.formula.clean();
			tmp.cell.setRowCol(bbox.r1, bbox.c1);
			tmp.cell.setTypeInternal(CellValueType.Number);
			tmp.cell.setValueNumberInternal(5);
			Object.assign(tmp.formula, item[1]);
			manager.initCellAfterRead(tmp);
		});
		Object.values(tmp.prevFormulas).forEach(function (formula) {
			formula.parsed.buildDependencies();
		});
		return {wb: wb, ws: ws, getFormulas: function () {
			const saver = new AscCommonExcel.InitSaveManager(wb, false);
			return cells.map(function (item) {
				const bbox = AscCommonExcel.g_oRangeCache.getAscRange(item[0]);
				let res;
				ws._getCell(bbox.r1, bbox.c1, function (cell) {
					res = saver.PrepareFormulaToWrite(cell).formula;
				});
				return res;
			});
		}};
	}

	QUnit.test("A repeated formula keeps its text and values", function (assert) {
		["[[#This Row],Budget]*2", "SUBTOTAL(109,[Budget])", "SUM(B1:B2)+B2#", "@B2:B5"].forEach(function (text) {
			const file = openAndWriteFormulas([["A1", {v: text}], ["A2", {v: text}], ["A3", {v: text}]]);
			assert.deepEqual(file.getFormulas(), [text, text, text], text);
			file.ws.getRange2("B2").setValue("7");
			assert.deepEqual(getStoredValues(file.ws, ["A1", "A2", "A3"]), [5, 5, 5], "Values of " + text);
		});
	});

	QUnit.test("Each cell of a shared formula gets its own text", function (assert) {
		const shared = Asc.ECellFormulaType.cellformulatypeShared;
		const file = openAndWriteFormulas([
			["C1", {v: "B1#+$B$1", t: shared, si: 0, ref: "C1:C3"}], ["C2", {t: shared, si: 0}], ["C3", {t: shared, si: 0}]
		]);
		assert.deepEqual(file.getFormulas(), ["B1#+$B$1", "B2#+$B$1", "B3#+$B$1"]);
	});

	QUnit.test("Formulas over a limit are kept", function (assert) {
		const long = "1" + "+B5".repeat(3000);
		const file = openAndWriteFormulas([["A1", {v: long}], ["A2", {v: long}]]);
		assert.ok(long.length > AscCommon.c_oAscMaxFormulaLength, "Longer than the limit");
		assert.deepEqual(file.getFormulas(), [long, long], "Text");
		assert.strictEqual(file.wb.openErrors.length, 0, "No warning, nothing is lost");
		AscCommon.History.Create_NewPoint();
		file.ws.insertRowsBefore(3, 1);
		file.wb.dependencyFormulas.calcTree();
		assert.deepEqual(file.getFormulas(), [long, long].map(function (text) {return text.replace(/B5/g, "B6");}), "Inserted row");
		assert.deepEqual(getStoredValues(file.ws, ["A1", "A2"]), [5, 5], "Values");
	});

	QUnit.test("References follow the sheet", function (assert) {
		const file = openAndWriteFormulas([
			["A1", {v: "SUM(B5:$B$9)+B5#+\"B5\"&T_B5&Table[B5]&[1]Data!B5&'[1]My data'!B5&LOG10(B5)"}],
			["A2", {v: "'It''s'!C5#+Sheet9!C5:D$6"}],
			["A3", {v: "@B7:B9"}]
		]);
		const wb = file.wb, ws = file.ws;
		const before = file.getFormulas();
		const act = function (action) {
			AscCommon.History.Create_NewPoint();
			AscCommon.History.StartTransaction();
			action();
			AscCommon.History.EndTransaction();
			wb.dependencyFormulas.calcTree();
		};
		act(function () {ws.insertRowsBefore(3, 2);});
		assert.deepEqual(file.getFormulas(), [
			"SUM(B7:$B$11)+B7#+\"B5\"&T_B5&Table[B5]&[1]Data!B5&'[1]My data'!B5&LOG10(B7)", before[1], "@B9:B11"
		], "Inserted rows");
		assert.deepEqual(getStoredValues(ws, ["A1", "A2", "A3"]), [5, 5, 5], "Values stay");
		act(function () {ws.removeCols(1, 1);});
		assert.deepEqual(file.getFormulas()[2], "@#REF!", "Deleted column");
		const view = api.wb;
		const nothing = function () {return null;};
		api.wb = new Proxy({wsViews: [], customFunctionEngine: null}, {get: function (target, name) {
			return name in target ? target[name] : nothing;
		}});
		try {
			AscCommon.History.Undo();
			AscCommon.History.Undo();
		} finally {
			api.wb = view;
		}
		wb.dependencyFormulas.calcTree();
		assert.deepEqual(file.getFormulas(), before, "Undo");
		assert.deepEqual(getStoredValues(ws, ["A1", "A2", "A3"]), [5, 5, 5], "Values after undo");
	});

	QUnit.test("Names in formulas that can't be read", function (assert) {
		const texts = [
			"rates#+RATES+Rates(1)+Rates (1)+\"Rates\"+Table[Rates]+[1]!Rates+[1]Data!Rates+'[1]My data'!Rates+Rates.x+\u00d8re_a.b+1E5",
			"@'My data'!Local+Local+#N/A+N+#NAME?+TRUE"
		];
		const file = openAndWriteFormulas([["A1", {v: texts[0]}], ["A2", {v: texts[1]}]], function (wb) {
			wb.createWorksheet(1, "My data");
			["Rates", "N", "\u00d8re_a.b"].forEach(function (name) {
				wb.editDefinesNames(null, new Asc.asc_CDefName(name, wb.getWorksheet(0).getName() + "!$H$1", null));
			});
			wb.editDefinesNames(null, new Asc.asc_CDefName("Local", "'My data'!$H$1", 1));
		});
		const wb = file.wb, ws = file.ws, other = wb.getWorksheet(1);
		assert.deepEqual(file.getFormulas(), texts, "As in the file");
		const rename = function (from, to, sheet) {
			const range = sheet ? "'My data'!$H$1" : ws.getName() + "!$H$1";
			const id = sheet ? sheet.getIndex() : null;
			AscCommon.History.Create_NewPoint();
			wb.editDefinesNames(new Asc.asc_CDefName(from, range, id), new Asc.asc_CDefName(to, range, id));
		};
		assert.strictEqual(wb.checkDefName("Tax.Rate", null).asc_getStatus(), true, "A dot is allowed in a name");
		rename("Rates", "Prices");
		rename("N", "M");
		rename("\u00d8re_a.b", "Cent");
		rename("Local", "There", other);
		assert.deepEqual(file.getFormulas(), [
			"Prices#+Prices+Rates(1)+Rates (1)+\"Rates\"+Table[Rates]+[1]!Rates+[1]Data!Rates+'[1]My data'!Rates+Rates.x+Cent+1E5",
			"@'My data'!There+Local+#N/A+M+#NAME?+TRUE"
		], "New names");
		other.setName("Data");
		assert.strictEqual(file.getFormulas()[1], "@Data!There+Local+#N/A+M+#NAME?+TRUE", "New name of the sheet");
	});

	QUnit.test("Settings of a control that the editor doesn't use", function (assert) {
		const wb = reopen(function (sourceWb, sourceWs) {
			const control = new AscFormat.CControl();
			control.formControlPr.setFcObjectType(AscFormat.CFormControlPr_objectType_checkBox);
			control.controlPr.setDde(true);
			control.controlPr.setUiObject(false);
			control.controlPr.setCf("bitmap");
			control.controlPr.setLinkedCell("A1");
			control.controlPr.setListFillRange("B1:B3");
			control.setSpPr(new AscFormat.CSpPr());
			control.spPr.setParent(control);
			control.setWorksheet(sourceWs);
			const drawing = new AscFormat.DrawingObjects().createDrawingObject(AscCommon.c_oAscCellAnchorType.cellanchorTwoCell);
			drawing.graphicObject = control;
			control.drawingBase = drawing;
			sourceWs.Drawings.push(drawing);
		});
		const pr = wb.getWorksheet(0).Drawings[0].graphicObject.controlPr;
		assert.deepEqual([pr.dde, pr.uiObject, pr.cf, pr.linkedCell, pr.listFillRange, pr.recalcAlways], [true, false, "bitmap", "A1", "B1:B3", null]);
	});

	QUnit.test("Moving references in text", function (assert) {
		[
			["A1+$A1+A$1+$A$1", "C4+$A4+C$1+$A$1"],
			["\"A1\"&'It''s A1'!A1&Sheet1!A1", "\"A1\"&'It''s A1'!C4&Sheet1!C4"],
			["T1[[#This Row],[A1]]+LOG10(A1)+A1.B+_A1+A1A", "V4[[#This Row],[A1]]+LOG10(C4)+A1.B+_A1+A1A"],
			["SUM(A:$B,1:$2,A1:B2)", "SUM(C:$B,4:$2,C4:D5)"],
			["[1]Data!A1+Name1+XFD1048576", "[1]Data!C4+Name1+B3"]
		].forEach(function (item) {
			assert.strictEqual(AscCommonExcel.shiftFormulaText(item[0], 3, 2), item[1], item[0]);
		});
	});

	QUnit.module("Notes");

	QUnit.test("A note of the file stays a note until it gets a reply", function (assert) {
		const wb = reopen(function (wb, ws) {
			["A1", "A2", "A3"].forEach(function (ref, index) {
				const comment = new Asc.asc_CCommentData();
				comment.asc_putDocumentFlag(false);
				comment.asc_putRow(index);
				comment.asc_putCol(0);
				comment.asc_putUserName("Ann");
				comment.asc_putText("text");
				comment.coords = new AscCommonExcel.asc_CCommentCoords();
				comment.coords.nRow = index;
				comment.coords.nCol = 0;
				if (index < 2) {
					comment.note = new AscCommonExcel.CCommentNote();
					comment.note.text = "<text><t>text</t></text>";
					comment.note.shape = "<v:shape/>";
					comment.note.author = "Ann";
					comment.note.plainText = "text";
				}
				if (1 === index) {
					const reply = new Asc.asc_CCommentData();
					reply.asc_putUserName("Bo");
					reply.asc_putText("answer");
					comment.aReplies.push(reply);
				}
				ws.aComments.push(comment);
			});
		});
		const comments = wb.getWorksheet(0).aComments;
		assert.strictEqual(comments.length, 3, "All comments are saved");
		assert.deepEqual(comments.map(function (comment) {
			return comment.isNote();
		}), [true, false, false], "Only the untouched one is a note");
		assert.strictEqual(comments[1].aReplies.length, 1, "The reply is saved");
		const note = comments[0].note;
		assert.deepEqual([note.text, note.shape, note.author, note.plainText], ["<text><t>text</t></text>", "<v:shape/>", "Ann", "text"], "Content of the note");

		const memory = new AscCommon.CMemory();
		comments[0].Write_ToBinary2(memory);
		const copy = new Asc.asc_CCommentData();
		copy.Read_FromBinary2(new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition()));
		assert.deepEqual(copy.note, note, "Sent to other editors");
		assert.strictEqual(comments[0].clone().isNote(), true, "Copied");
	});

	QUnit.test("People and links in the text of a thread", function (assert) {
		const ids = [1, 2, 3].map(function (n) {return "{0000000" + n + "-0000-4000-8000-000000000000}";});
		const extLst = "<extLst><x:ext uri=\"{1}\"/></extLst>";
		const create = function (person, text, time) {
			const comment = new Asc.asc_CCommentData();
			comment.asc_putDocumentFlag(false);
			comment.asc_putRow(0);
			comment.asc_putCol(0);
			comment.asc_putUserName(person);
			comment.asc_putUserId("id of " + person);
			comment.asc_putProviderId("AD");
			comment.asc_putText(text);
			comment.asc_putOnlyOfficeTime(time);
			return comment;
		};
		const mention = function (person, start, length) {
			const res = new AscCommonExcel.CCommentTextItems();
			res.mentions.push({personId: ids[person], id: ids[person], start: start, length: length});
			return res;
		};
		const change = function (wb) {
			wb.filePersons = ["Ann", "Bo", "Carl"].map(function (name, index) {
				return {id: ids[index], displayName: name, userId: "id of " + name, providerId: "AD"};
			});
			const comment = create("Ann", "@Bo look", "1767605400000");
			comment.coords = new AscCommonExcel.asc_CCommentCoords();
			comment.coords.nRow = comment.coords.nCol = 0;
			comment.textItems = mention(1, 0, 3);
			comment.textItems.extLst = extLst;
			const reply = create("Bo", "Ask @Carl", "1767607200000");
			reply.textItems = mention(2, 4, 5);
			comment.asc_addReply(reply);
			wb.getWorksheet(0).aComments.push(comment);
		};
		const wb = reopen(change);
		assert.deepEqual(wb.filePersons.map(function (person) {return [person.id, person.displayName];}), [[ids[0], "Ann"], [ids[1], "Bo"], [ids[2], "Carl"]], "People keep their ids, also the one without a comment");
		const comment = wb.getWorksheet(0).aComments[0];
		assert.deepEqual(comment.textItems.mentions, [{personId: ids[1], id: ids[1], start: 0, length: 3}], "At the start of the text");
		assert.strictEqual(comment.textItems.extLst, extLst, "Links");
		assert.deepEqual(comment.aReplies[0].textItems.mentions, [{personId: ids[2], id: ids[2], start: 4, length: 5}], "In a reply");

		const memory = new AscCommon.CMemory();
		comment.Write_ToBinary2(memory);
		const copy = new Asc.asc_CCommentData();
		copy.Read_FromBinary2(new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition()));
		assert.deepEqual([copy.textItems, copy.aReplies[0].textItems], [comment.textItems, comment.aReplies[0].textItems], "Sent to other editors");

		// The interface makes a comment with all of its replies anew
		const commentator = Object.create(AscCommonExcel.CCellCommentator.prototype);
		commentator.model = wb.getWorksheet(0);
		commentator.bSaveHistory = false;
		const changed = create("Ann", "Hi @Bo", "1767605400000");
		changed.asc_putProviderId("");
		changed.asc_addReply(create("Bo", "Ask @Carl", "1767607200000"));
		changed.aReplies[0].asc_putProviderId("");
		changed.asc_addReply(create("Ann", "ok", "1767609000000"));
		const guids = [comment.sGuid, comment.aReplies[0].sGuid];
		commentator.findComment = function () {return comment;};
		commentator.changeComment(comment.nId, changed, false, true, true, true);
		assert.deepEqual([comment.sGuid, comment.aReplies[0].sGuid], guids, "Ids stay");
		assert.deepEqual([comment.sProviderId, comment.aReplies[0].sProviderId], ["AD", "AD"], "Accounts stay");
		assert.deepEqual([comment.textItems.mentions[0].start, comment.textItems.extLst], [3, ""], "The person moves with the text");
		assert.strictEqual(comment.aReplies[0].textItems.mentions.length, 1, "Unchanged reply");
		comment.asc_putText("Nobody");
		assert.strictEqual(comment.textItems, null, "The person is gone");
	});

	QUnit.module("Views and fonts of the file");

	QUnit.test("Settings the editor doesn't use are saved again", function (assert) {
		const kept = function (values) {
			const res = new AscWord.KeptValues();
			Object.keys(values).forEach(function (key) {
				res.Add(key, values[key]);
			});
			return res;
		};
		const activePane = AscCommonExcel.EActivePane;
		const wb = reopen(function (wb, ws) {
			wb.TableStyles.DefaultTableStyle = "TableStyleLight9";
			wb.stylesColors = "<colors/>";
			wb.workbookView.Kept = kept({w2: 0, w7: 750, w10: 16000});
			wb.otherWorkbookViews.push({Kept: kept({w0: 5, w5: 0})});

			const view = ws.sheetViews[0];
			view.Kept = kept({w0: 12, w16: 80});
			view.pane = new AscCommonExcel.asc_CPane();
			view.pane.topLeftFrozenCell = new AscCommon.CellAddress(2, 1, 0);
			ws.selectionRange.assign2(new Asc.Range(4, 5, 4, 5));

			const cell = ws.getRange2("A1");
			cell.setValue("text");
			const font = new AscCommonExcel.Font();
			font.assign(AscCommonExcel.g_oDefaultFormat.Font);
			font.addKept(201, 1);
			font.addKept(202, 238);
			font.addKept(206, 1);
			cell.setFont(font);
		});
		const ws = wb.getWorksheet(0);
		assert.strictEqual(wb.TableStyles.DefaultTableStyle, "TableStyleLight9", "Default table style");
		assert.strictEqual(wb.stylesColors, "<colors/>", "Palette");
		assert.deepEqual(wb.workbookView.Kept.Values, {w2: 0, w7: 750, w10: 16000}, "Window");
		assert.deepEqual(wb.otherWorkbookViews.map(function (view) {
			return view.Kept.Values;
		}), [{w5: 0}], "Other window, without a sheet that doesn't exist");

		const view = ws.sheetViews[0];
		assert.deepEqual(view.Kept.Values, {w0: 12, w10: 1, w16: 80}, "Sheet view, the active sheet is selected");
		assert.deepEqual([view.pane.state, view.pane.xSplit, view.pane.ySplit, view.pane.activePane], ["frozen", 1, 2, activePane.bottomRight], "Pane");
		assert.strictEqual(view.pane.isFromFile(), true, "Pane as in the file");
		view.pane.topLeftFrozenCell = new AscCommon.CellAddress(5, 1, 0);
		assert.strictEqual(view.pane.isFromFile(), false, "Changed pane");
		assert.strictEqual(ws.selectionRange.activeCell.getName(), "E6", "Selection");

		let font = null;
		ws.getRange2("A1")._foreachNoEmpty(function (cell) {
			font = cell.xfs.font.clone();
		});
		assert.strictEqual(font.kept, "201:1;202:238;206:1", "Font");
		font.setName(font.fn);
		assert.strictEqual(font.kept, "201:1;202:238;206:1", "Same font name");
		font.setName("Arial");
		assert.strictEqual(font.kept, "206:1", "Family and charset belong to the old font name");
	});

	QUnit.test("Chart sheets stay chart sheets", function (assert) {
		function getFlags(isChartSheet, flags) {
			return reopen(function (wb, ws) {
				ws.chartSheetFlags = flags;
				ws.isChartSheet = function () {
					return isChartSheet;
				};
			}).getWorksheet(0).chartSheetFlags;
		}
		assert.strictEqual(getFlags(true, 3), 3, "A chart sheet of the file");
		assert.strictEqual(getFlags(true, 0), 0, "A worksheet that only looks like a chart sheet");
		assert.strictEqual(getFlags(false, 3), 0, "A chart sheet that got other content becomes a worksheet");

		const wb = openWorkbook(AscCommon.getEmpty());
		wb.getWorksheet(0).chartSheetFlags = 1;
		wb.copyWorksheet(0, 1);
		assert.strictEqual(wb.getWorksheet(1).chartSheetFlags, 1, "A copy");
	});

	QUnit.test("Rich values stay with their cells", function (assert) {
		function getRichValue(ws, name) {
			let result;
			ws.getRange2(name)._foreachNoEmpty(function (cell) {
				result = cell.getRichValue();
			});
			return result || null;
		}
		function setError(ws, name, richValue) {
			ws.getRange2(name)._foreach(function (cell) {
				cell.setTypeInternal(CellValueType.Error);
				cell.setValueTextInternal("#VALUE!");
				cell.setRichValue(richValue);
				cell.saveContent(true);
			});
		}
		let wb = reopen(function (wb, ws) {
			ws.getRange2("C1").setValue("text");
			setError(ws, "A1", 2);
			setError(ws, "A2", 1);
			setError(ws, "A3", null);
		});
		let ws = wb.getWorksheet(0);
		assert.deepEqual(["A1", "A2", "A3", "C1"].map(function (name) {return getRichValue(ws, name);}), [2, 1, null, null], "Opened");
		assert.strictEqual(ws.getRange2("A1").getValue(), "#VALUE!", "Shown text");

		AscCommon.History.Create_NewPoint();
		ws.insertRowsBefore(0, 1);
		assert.deepEqual([getRichValue(ws, "A2"), getRichValue(ws, "A3")], [2, 1], "Moved by a new row");
		ws.getRange2("A2").move(new Asc.Range(4, 1, 4, 1), true);
		assert.deepEqual([getRichValue(ws, "A2"), getRichValue(ws, "E2")], [2, 2], "Copied");

		let oldValue;
		ws.getRange2("A2")._foreach(function (cell) {
			oldValue = cell.getValueData();
		});
		ws.getRange2("A2").setValue("new");
		assert.strictEqual(getRichValue(ws, "A2"), null, "A new value");
		ws.getRange2("A2").setValue("#VALUE!");
		assert.strictEqual(getRichValue(ws, "A2"), null, "The same text as a new value");
		ws.getRange2("A2")._foreach(function (cell) {
			cell.setValueData(oldValue);
		});
		assert.strictEqual(getRichValue(ws, "A2"), 2, "Undo");
		wb.copyWorksheet(0, 1);
		assert.strictEqual(getRichValue(wb.getWorksheet(1), "A3"), 1, "A copy of the sheet");
	});

	QUnit.test("Pictures in cells", function (assert) {
		function addKey(structure, name) {
			const key = new AscCommonExcel.CRichValueKey();
			key.n = name;
			structure.children.push(key);
		}
		function addStructure(wb, type, names) {
			const structure = new AscCommonExcel.CRichValueStructure();
			structure.t = type;
			names.forEach(function (name) {
				addKey(structure, name);
			});
			wb.richValueStructures.children.push(structure);
		}
		function addRichValue(wb, structure, values) {
			const richValue = new AscCommonExcel.CRichValue();
			richValue.s = structure;
			richValue.arrV = values;
			wb.richValueData.pData.push(richValue);
		}
		const wb = reopen(function (wb) {
			wb.cellPictures = {file: ["image1.png", "", "image3.png"], web: ["image4.png"]};
		});
		assert.deepEqual(wb.cellPictures, {file: ["image1.png", "", "image3.png"], web: ["image4.png"]}, "Names of the files");
		assert.strictEqual(wb.getCellPicture(1), null, "No metadata");

		wb.richValueStructures = new AscCommonExcel.CRichValueStructures();
		addStructure(wb, "_localImage", ["CalcOrigin", "_rvRel:LocalImageIdentifier"]);
		addStructure(wb, "_webimage", ["WebImageIdentifier"]);
		addStructure(wb, "_error", ["errorType"]);
		wb.richValueData = new AscCommonExcel.CRichValueData();
		addRichValue(wb, 0, ["5", "2"]);
		addRichValue(wb, 1, ["0"]);
		addRichValue(wb, 2, ["0"]);
		addRichValue(wb, 0, ["5", "1"]);
		wb.metadata = {
			metadataTypes: [{name: "XLDAPR"}, {name: "XLRICHVALUE"}],
			aFutureMetadata: [{name: "XLRICHVALUE", futureMetadataBlocks: [3, 2, 1, 0].map(function (index) {
				return {extLst: [{richValueBlock: {i: index}}]};
			})}],
			valueMetadata: [{t: 2, v: 3}, {t: 2, v: 2}, {t: 2, v: 1}, {t: 2, v: 0}, {t: 1, v: 0}]
		};
		assert.deepEqual([1, 2, 3, 4, 5, 6, null].map(function (index) {
			return wb.getCellPicture(index);
		}), ["image3.png", "image4.png", null, null, null, null, null], "The file for a cell");
	});

	QUnit.test("The error in place of a picture is no text to edit", function (assert) {
		const wb = reopen(function (wb, ws) {
			["A1", "A2"].forEach(function (ref) {
				ws.getRange2(ref).setValue("#VALUE!");
			});
			ws._getCell(0, 0, function (cell) {
				cell.setRichValue(1);
			});
		});
		const ws = wb.getWorksheet(0);
		assert.deepEqual(getValues(ws, ["A1", "A2"]), ["#VALUE!", "#VALUE!"], "The value");
		assert.strictEqual(ws.getRange2("A1").getValueForEdit(), "", "The cell with a picture");
		assert.strictEqual(AscCommonExcel.getFragmentsCharCodesLength(ws.getRange2("A1").getValueForEdit2()), 0, "Closing the editor doesn't replace the picture");
		assert.strictEqual(ws.getRange2("A2").getValueForEdit(), "#VALUE!", "An error");

		ws.getRange2("A1").setValue("#VALUE!");
		assert.strictEqual(ws.getRange2("A1").getValueForEdit(), "#VALUE!", "The picture was replaced");
	});

	QUnit.test("How a text is read (furigana)", function (assert) {
		const city = '<rPh sb="0" eb="2"><t>\u30c8\u30a6\u30ad\u30e7\u30a6</t></rPh>';
		const suffix = '<rPh sb="2" eb="3"><t>\u30c8</t></rPh>';
		const settings = '<phoneticPr fontId="1" type="Hiragana"/>';
		const phonetic = city + suffix + settings;
		const text = "\u6771\u4eac\u90fd";

		function getCell(ws, ref, name) {
			let result = null;
			ws.getRange2(ref)._foreachNoEmpty(function (cell) {
				result = "style" === name ? !!(cell.xfs && cell.xfs.phonetic) : cell.getPhonetic();
			});
			return result;
		}
		function getFragment(newText) {
			const fragment = new AscCommonExcel.Fragment();
			fragment.setFragmentText(newText);
			fragment.format = new AscCommonExcel.Font();
			return fragment;
		}
		function edit(ws, ref, newText) {
			ws.getRange2(ref).setValue2([getFragment(newText)]);
			return getCell(ws, ref);
		}

		const wb = reopen(function (wb, ws) {
			["A1", "A2", "A3", "A4", "A6"].forEach(function (ref) {
				ws.getRange2(ref).setValue(text);
			});
			["A1", "A3", "A6"].forEach(function (ref) {
				ws.getRange2(ref)._foreach(function (cell) {
					cell.setPhonetic(phonetic);
				});
			});
			["A1", "A5"].forEach(function (ref) {
				ws.getRange2(ref)._foreach(function (cell) {
					cell._setPhoneticStyle(cell.xfs);
				});
			});
		});
		const ws = wb.getWorksheet(0);
		const refs = ["A1", "A2", "A3", "A4"];
		assert.deepEqual(getValues(ws, refs), [text, text, text, text], "The texts");
		assert.deepEqual(refs.map(function (ref) {return getCell(ws, ref);}), [phonetic, null, phonetic, null], "Only for the cells that had it");
		assert.deepEqual(["A1", "A2", "A5"].map(function (ref) {return getCell(ws, ref, "style");}), [true, false, true], "Shown");

		AscCommon.History.Create_NewPoint();
		ws.getRange2("A1").move(new Asc.Range(2, 0, 2, 0), true);
		assert.deepEqual([getCell(ws, "C1"), getCell(ws, "C1", "style")], [phonetic, true], "Copied");

		assert.strictEqual(edit(ws, "A1", text), phonetic, "Closing the editor without a change");
		assert.strictEqual(edit(ws, "A1", text + "\u5e81"), phonetic, "Something new at the end");
		assert.strictEqual(edit(ws, "A1", "x" + text + "\u5e81"), phonetic.replace('sb="0" eb="2"', 'sb="1" eb="3"').replace('sb="2" eb="3"', 'sb="3" eb="4"'), "And at the start");
		assert.strictEqual(edit(ws, "A3", "\u6771\u90fd"), suffix.replace('sb="2" eb="3"', 'sb="1" eb="2"') + settings, "A part of a word is gone");
		ws.getRange2("A3").setValue("=1");
		assert.strictEqual(getCell(ws, "A3"), null, "A formula");

		ws.getRange2("A6")._foreach(function (cell) {
			const bold = new AscCommonExcel.CMultiTextElem();
			bold.text = text;
			bold.format = new AscCommonExcel.Font();
			bold.format.setBold(true);
			cell.setValueMultiTextInternal([bold]);
		});
		assert.strictEqual(getCell(ws, "A6"), phonetic, "Another font");

		let oldValue;
		ws.getRange2("A6")._foreach(function (cell) {
			oldValue = cell.getValueData();
		});
		ws.getRange2("A6").setValue(text);
		assert.strictEqual(getCell(ws, "A6"), null, "A new value");
		ws.getRange2("A6")._foreach(function (cell) {
			cell.setValueData(oldValue);
		});
		assert.strictEqual(getCell(ws, "A6"), phonetic, "Undo");
	});

	QUnit.test("The default row height of the file", function (assert) {
		function getSavedHeight(change) {
			const wb = reopen(function (wb) {
				const ws = wb.getWorksheet(0);
				ws.getAllRow().setHeight(14.4);
				ws.oSheetFormatPr.dFileRowHeight = 14.4;
				change(ws);
			});
			return wb.getWorksheet(0).oSheetFormatPr.dFileRowHeight;
		}
		assert.strictEqual(getSavedHeight(function (ws) {
			ws.setDefaultHeight(14.25);
			assert.strictEqual(ws.oSheetFormatPr.oAllRow.h, 14.25, "The view uses the height it measured");
		}), 14.4, "Measuring doesn't change the file");
		assert.strictEqual(getSavedHeight(function (ws) {
			ws.oSheetFormatPr.oAllRow.setCustomHeight(true);
			ws.oSheetFormatPr.oAllRow.h = 30;
		}), 30, "A height somebody set");
	});

	QUnit.test("Built-in number formats that the file has with a text", function (assert) {
		const danish = "_-* #,##0.00\\ _k_r_._-;\\-* #,##0.00\\ _k_r_._-;_-* \"-\"??\\ _k_r_._-;_-@_-";
		const other = "_-* #,##0.00_-;\\-* #,##0.00_-;_-* \"-\"??_-;_-@_-";
		function setNum(ws, row, f, fileId) {
			const num = new AscCommonExcel.Num({f: f, fileId: fileId});
			ws._getCell(row, 0, function (cell) {
				cell.setValueNumberInternal(row + 1);
				const xfs = new AscCommonExcel.CellXfs();
				xfs.setNum(num);
				cell.setStyle(xfs);
			});
		}
		function getNum(ws, row) {
			let num;
			ws._getCellNoEmpty(row, 0, function (cell) {num = cell.xfs.num;});
			return [num.fileId, num.getFormat()];
		}
		const ws = reopen(function (wb, ws) {
			setNum(ws, 0, danish, 43);
			setNum(ws, 1, danish, undefined);
			setNum(ws, 2, other, 43);
		}).getWorksheet(0);
		assert.deepEqual(getNum(ws, 0), [43, danish], "The number of the format stays, with its text");
		assert.deepEqual(getNum(ws, 1), [undefined, danish], "A format without a number doesn't get one");
		assert.deepEqual(getNum(ws, 2), [undefined, other], "Another text can't have the same number");
	});

	QUnit.test("Formats of conditional formatting rules", function (assert) {
		function addRule(ws, formula, isBold) {
			const rule = new AscCommonExcel.CConditionalFormattingRule();
			rule.type = Asc.ECfType.expression;
			rule.priority = 1;
			rule.ranges = [new Asc.Range(0, 0, 0, 5)];
			rule.aRuleElements = [new AscCommonExcel.CFormulaCF()];
			rule.aRuleElements[0].Text = formula;
			rule.dxf = new AscCommonExcel.CellXfs();
			rule.dxf.font = new AscCommonExcel.Font();
			rule.dxf.font.b = isBold;
			rule.dxf.font.i = !isBold;
			ws.addCFRule(rule);
		}
		const wb = reopen(function (wb, ws) {
			wb.createWorksheet(1, "Other");
			addRule(ws, "A1>2", true);
			addRule(ws, "A1>Other!A1", false);
			addRule(ws, 'A1="Stop!"', true);
			addRule(ws, "A1=#REF!", true);
		});
		const rules = {};
		wb.getWorksheet(0).forEachConditionalFormattingRules(function (rule) {
			rules[rule.aRuleElements[0].Text] = rule;
		});
		assert.strictEqual(rules["A1>2"].dxf.font.b, true, "Format of a rule");
		assert.strictEqual(rules["A1>Other!A1"].dxf.font.i, true, "Format of a rule that uses another sheet");
		assert.deepEqual(wb.dxfsOpen.map(function (dxf) {
			return dxf.font.b;
		}), [true, true, true], "All but that one are among the formats of the workbook, it has to be in the extensions of the sheet");
	});

	QUnit.test("XML maps", function (assert) {
		const wb = reopen(function (wb) {
			const maps = new AscCommonExcel.CMapInfo();
			maps.SelectionNamespaces = "xmlns:ns1='urn:test'";
			const schema = new AscCommonExcel.CSchema();
			schema.ID = "Schema1";
			schema.Namespace = "urn:test";
			schema.content = "<xs:schema/>";
			const map = new AscCommonExcel.CMap();
			map.ID = 1;
			map.Name = "order_Map";
			map.RootElement = "order";
			map.SchemaID = "Schema1";
			map.AutoFit = true;
			map.Append = false;
			map.DataBinding = new AscCommonExcel.CDataBinding();
			map.DataBinding.FileBinding = true;
			map.DataBinding.ConnectionID = 3;
			map.DataBinding.DataBindingLoadMode = 1;
			map.DataBinding.DataBindingName = "Binding1";
			maps.arrItems.push(schema, map);
			wb.xmlMaps = [maps];
		});
		const maps = wb.xmlMaps[0];
		const schema = maps.arrItems[0];
		const map = maps.arrItems[1];
		const binding = map.DataBinding;
		assert.strictEqual(maps.SelectionNamespaces, "xmlns:ns1='urn:test'", "Namespaces");
		assert.deepEqual([schema.ID, schema.Namespace, schema.content], ["Schema1", "urn:test", "<xs:schema/>"], "Schema");
		assert.deepEqual([map.ID, map.Name, map.RootElement, map.SchemaID, map.AutoFit, map.Append], [1, "order_Map", "order", "Schema1", true, false], "Map");
		assert.deepEqual([binding.FileBinding, binding.ConnectionID, binding.DataBindingLoadMode, binding.DataBindingName], [true, 3, 1, "Binding1"], "Data binding");
	});

	QUnit.test("A table without data has an insert row until there is something in it", function (assert) {
		function getInsertRow(ref, value) {
			const wb = reopen(function (wb, ws) {
				const table = ws.createTablePart();
				table.Ref = AscCommonExcel.g_oRangeCache.getAscRange(ref).clone();
				table.DisplayName = "Table1";
				table.TableColumns = [new AscCommonExcel.TableColumn("a"), new AscCommonExcel.TableColumn("b")];
				table.preserved = {insertRow : true, insertRowShift : true, published : true};
				ws.TableParts.push(table);
				ws.getRange2("B2").setValue(value);
			});
			const preserved = wb.getWorksheet(0).TableParts[0].preserved;
			return [preserved.insertRow, preserved.insertRowShift, preserved.published];
		}
		assert.deepEqual(getInsertRow("A1:B2", ""), [true, true, true], "Empty");
		assert.deepEqual(getInsertRow("A1:B2", "1"), [undefined, undefined, true], "Filled in");
		assert.deepEqual(getInsertRow("A1:B3", ""), [undefined, undefined, true], "One more row");
	});

	QUnit.test("The sheet format holds the deepest level of the groups", function (assert) {
		const wb = reopen(function (wb, ws) {
			ws.setGroupRow(false, 1, 5);
			ws.setGroupRow(false, 2, 3);
			ws.setGroupCol(false, 1, 2);
		});
		const ws = wb.getWorksheet(0);
		assert.strictEqual(ws.getAllRow().getOutlineLevel(), 2, "Rows");
		assert.strictEqual(ws.oSheetFormatPr.nOutlineLevelCol, 1, "Columns");
		assert.deepEqual(ws.getMaxOutlineLevels(), {row: 2, col: 1}, "Same after opening");

		const inserted = reopen(function (wb, ws) {
			ws.setGroupCol(false, 1, 2);
			ws.insertColsBefore(1, 2);
		});
		assert.strictEqual(inserted.getWorksheet(0).oSheetFormatPr.nOutlineLevelCol, 1, "Saved after inserting columns");
	});
});
