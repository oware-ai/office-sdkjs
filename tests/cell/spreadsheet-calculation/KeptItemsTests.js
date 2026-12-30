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

	QUnit.test("Page breaks of a view", function (assert) {
		const BREAKS = '<customSheetViews><customSheetView guid="{1}"><rowBreaks count="2" manualBreakCount="1"><brk id="4" max="16383" man="1"/><brk id="9" max="16383"/></rowBreaks>'
			+ '<colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks></customSheetView></customSheetViews>';
		const ws = prepare([BREAKS]);
		const before = xml(ws);
		ws.insertRowsBefore(1, 2);
		has(assert, ws, '<brk id="6" max="16383" man="1"/><brk id="11" max="16383"/>', "Rows");
		has(assert, ws, '<brk id="3" max="1048575" man="1"/>', "Columns stay");
		ws.insertColsBefore(0, 1);
		has(assert, ws, '<brk id="4" max="1048575" man="1"/>', "Columns");
		ws.removeRows(6, 6);
		has(assert, ws, '<rowBreaks count="1" manualBreakCount="0"><brk id="10" max="16383"/></rowBreaks>', "A removed row");
		ws.removeCols(4, 4);
		assert.strictEqual(xml(ws).join("").indexOf("<colBreaks"), -1, "No list without breaks");
		for (let i = 0; i < 4; ++i)
			AscCommon.History.Undo();
		assert.deepEqual(xml(ws), before, "Undo");
	});

	QUnit.test("Copy of a sheet", function (assert) {
		const ws = prepare([SCENARIOS, VIEWS, '<webPublishItems count="1"><webPublishItem id="1" divId="a" sourceType="sheet" destinationFile="a.htm"/></webPublishItems>']);
		ws.picture = "image1.png";
		ws.legacyDrawingHF = new AscCommonExcel.CLegacyDrawingHF(ws);
		const pictures = ["LH", "CH", "RF"].map(function (id) { return {id : id, graphicObject : {Id : id}}; });
		pictures.forEach(function (picture) { ws.legacyDrawingHF.addPicture(picture); });
		ws.sortState = new AscCommonExcel.SortState();
		ws.sortState.Ref = AscCommonExcel.g_oRangeCache.getAscRange("A2:B9").clone();

		const wb = ws.workbook;
		wb.copyWorksheet(0, 1, undefined, undefined, true);
		const copy = wb.getWorksheet(1);
		assert.deepEqual(xml(copy), xml(ws).slice(0, 2), "Kept elements");
		assert.strictEqual(copy.picture, "image1.png", "Background");
		assert.strictEqual(copy.legacyDrawingHF.ws, copy, "Pictures of the header are of the new sheet");

		copy.legacyDrawingHF.changePicture(pictures[1], null);
		const names = function (sheet) { return sheet.legacyDrawingHF.drawings.map(function (item) { return item.id; }).join(); };
		assert.strictEqual(names(copy), "RF,LH", "Only the removed picture goes");
		assert.strictEqual(names(ws), "RF,CH,LH", "The other sheet has them all");

		assert.strictEqual(copy.sortState.Ref.getName(), "A2:B9", "How the cells were sorted");
		copy.insertRowsBefore(0, 1);
		assert.strictEqual(ws.sortState.Ref.getName(), "A2:B9", "The sort range of the other sheet stays");
		assert.notDeepEqual(xml(copy), xml(ws).slice(0, 2), "Changes in one sheet don't change the other");
	});

	QUnit.test("Sheet that goes to another workbook", function (assert) {
		const PRINTER = '<printerSettings data="QUJD"/>';
		const ws = prepare([SCENARIOS, VIEWS, PRINTER, '<dataConsolidate><dataRefs count="1"><dataRef ref="A1" sheet="x"/></dataRefs></dataConsolidate>']);
		const createImage = function (url) {
			const image = new AscFormat.CImageShape();
			image.setBlipFill(new AscFormat.CBlipFill());
			image.blipFill.setRasterImageId(url);
			image.setSpPr(new AscFormat.CSpPr());
			image.spPr.setParent(image);
			return image;
		};
		ws.picture = "http://example.com/back.png";
		ws.legacyDrawingHF = new AscCommonExcel.CLegacyDrawingHF(ws);
		["LH", "CF"].forEach(function (id) {
			ws.legacyDrawingHF.addPicture({id : id, graphicObject : createImage("http://example.com/" + id + ".png")});
		});
		const view = api.wb.getWorksheet;
		api.wb.getWorksheet = function () { return {}; };
		const binary = AscCommonExcel.g_clipboardExcel.copyProcessor.getBinaryForCopy(ws, null, null, true, true);
		api.wb.getWorksheet = view;

		const wb = prepare([]).workbook;
		const temp = new AscCommonExcel.Workbook(undefined, undefined, false);
		temp.DrawingDocument = wb.DrawingDocument;
		temp.setCommonIndexObjectsFrom(wb);
		const images = AscCommonExcel.g_clipboardExcel.pasteProcessor._readExcelBinary(binary.split("xslData;")[1], temp, true);
		assert.deepEqual(images.map(function (image) { return image.Url; }).sort(), ["CF", "LH", "back"].map(function (name) {
			return "http://example.com/" + name + ".png";
		}), "Pictures to download");
		images.forEach(function (image) { image.SetUrl(image.Url.replace(/.*\//, "new_")); });

		AscCommon.History.Create_NewPoint();
		wb.copyWorksheet(0, 1, "Copy", undefined, undefined, undefined, temp.aWorksheets[0], binary);
		const copy = wb.getWorksheet(1);
		assert.deepEqual(xml(copy), [SCENARIOS, PRINTER], "Kept elements");
		assert.strictEqual(copy.picture, "new_back.png", "Background");
		assert.deepEqual(copy.legacyDrawingHF.drawings.map(function (drawing) {
			return drawing.id + " " + drawing.graphicObject.blipFill.RasterImageId;
		}), ["CF new_CF.png", "LH new_LH.png"], "Pictures of the header and footer");
		const point = AscCommon.History.Points[AscCommon.History.Index];
		const count = function (type) {
			return point.Items.filter(function (item) { return AscCommonExcel.g_oUndoRedoWorksheet === item.Class && type === item.Type; }).length;
		};
		assert.strictEqual(count(AscCH.historyitem_Worksheet_ChangePicture), 1, "Background for the others");
		assert.strictEqual(count(AscCH.historyitem_Worksheet_ChangeLegacyDrawingHFDrawing), 2, "Header and footer for the others");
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

	QUnit.test("Cells moved to another sheet", function (assert) {
		const ws = prepare([SCENARIOS, ERRORS]);
		const before = xml(ws);
		const other = ws.workbook.createWorksheet(1, "Other");
		const third = ws.workbook.createWorksheet(2, "Third");
		third.keptItems = KeptItems.write(['<ignoredErrors><ignoredError sqref="F1" formula="1"/><extLst><ext uri="x"/></extLst></ignoredErrors>']);
		const move = function (from, to, wsTo, copy) {
			ws._moveRange(AscCommonExcel.g_oRangeCache.getAscRange(from), AscCommonExcel.g_oRangeCache.getAscRange(to), !!copy, wsTo);
		};
		move("D3:D5", "E8:E10", other, true);
		assert.deepEqual([xml(ws), xml(other)], [before, []], "A copy");
		move("D3:D5", "E8:E10", other);
		assert.deepEqual(xml(other), ['<ignoredErrors><ignoredError sqref="E9" numberStoredAsText="1"/></ignoredErrors>'], "Only what belongs to the cells");
		assert.strictEqual(xml(ws)[0], SCENARIOS, "The rest stays");
		has(assert, ws, '<ignoredError sqref="A1:A9" numberStoredAsText="1"/>', "Other cells");
		move("B5:B5", "B1:B1", third);
		assert.deepEqual(xml(third), ['<ignoredErrors><ignoredError sqref="F1" formula="1"/><ignoredError sqref="B1" formula="1"/><extLst><ext uri="x"/></extLst></ignoredErrors>'], "Added to those of the sheet");
		assert.strictEqual(xml(ws).join("").indexOf('formula="1"'), -1, "Gone with the cells");
		AscCommon.History.Undo();
		AscCommon.History.Undo();
		assert.deepEqual([xml(ws), xml(other)], [before, []], "Undo");
	});

	QUnit.test("Rows and columns keep what the editor doesn't use", function (assert) {
		const ws = prepare([]);
		const styles = new AscCommonExcel.StylesForWrite();
		const record = function (row) {
			const memory = new AscCommon.CMemory();
			const canSkip = row.toXLSB(memory, 0, styles);
			return {canSkip: canSkip, data: memory.GetData(0, memory.GetCurPosition())};
		};
		const read = function (row) {
			const data = record(row).data;
			const stream = new AscCommon.FT_Stream2(data, data.length);
			stream.XlsbReadRecordType();
			const result = new AscCommonExcel.Row(ws);
			result.fromXLSB(stream, []);
			return result;
		};
		const values = function (row) {
			const data = Array.from(record(row).data).slice(-11);
			return [data[0], data[2], data[7] + data[8] * 256 + data[9] * 65536];
		};
		// As the converter writes it: thickBot, ph and dyDescent
		const memory = new AscCommon.CMemory();
		memory.XlsbStartRecord(AscCommonExcel.XLSB.rt_ROW_HDR, 21);
		memory.WriteULong(3);
		memory.WriteULong(0);
		memory.WriteUShort(300);
		[2, 0, 1].forEach(function (value) {memory.WriteByte(value);});
		memory.WriteULong(0);
		memory.WriteULong(250000);
		memory.XlsbEndRecord();
		const stream = new AscCommon.FT_Stream2(memory.GetData(0, memory.GetCurPosition()), memory.GetCurPosition());
		stream.XlsbReadRecordType();
		const row = new AscCommonExcel.Row(ws);
		row.fromXLSB(stream, []);
		assert.deepEqual(values(row), [2, 1, 250000], "Read");
		row.saveContent();
		row.loadContent(3);
		assert.strictEqual(row.getHeight(), 15);
		assert.deepEqual(values(row), [2, 1, 250000], "From the memory of the sheet");
		assert.deepEqual(values(read(row)), [2, 1, 250000], "Saved and opened");
		assert.deepEqual(values(row.clone()), [2, 1, 250000], "Copied");

		ws.insertRowsBefore ? ws.insertRowsBefore(0, 2) : ws._insertRowsBefore(0, 2);
		row.loadContent(5);
		assert.deepEqual(values(row), [2, 1, 250000], "Goes with the row");
		row.loadContent(7);
		row.setHeight(0);
		assert.strictEqual(record(row).canSkip, true, "Nothing in an empty row");

		const col = new AscCommonExcel.Col(ws, 1);
		assert.ok(col.isEmpty());
		col.phonetic = true;
		assert.notOk(col.isEmpty());
		assert.ok(col.clone().phonetic && col.isEqual(col.clone()));
	});

	QUnit.test("Printed grid lines that are not set", function (assert) {
		const options = prepare([]).PagePrintOptions;
		options.asc_setGridLines(true);
		options.asc_setGridLinesSet(false);
		assert.strictEqual(options.asc_getGridLinesSet(), false, "As in the file");
		options.asc_setGridLines(false);
		assert.strictEqual(options.asc_getGridLinesSet(), false, "Not changed when they are turned off");
		options.asc_setGridLines(true);
		assert.notStrictEqual(options.asc_getGridLinesSet(), false, "Turned on by the user, so Excel has to print them");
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

	QUnit.test("Settings of filters, sorting, arrays and borders are saved", function (assert) {
		const ws = prepare([]);
		const wb = ws.workbook;
		ws.getRange4(0, 0).fillData([["Value"], ["1"], ["2"], ["3"]]);
		ws.getRange2("C1").setValue("=SUM(A2:A4*1)", undefined, undefined, ws.getRange2("C1").bbox);
		ws._getCell(0, 2, function (cell) {
			cell.formulaParsed.isArrayAlwaysCalculated = true;
		});

		ws.AutoFilter = new AscCommonExcel.AutoFilter();
		ws.AutoFilter.Ref = new Asc.Range(0, 0, 1, 3);
		const icon = new AscCommonExcel.FilterColumn();
		icon.ColId = 0;
		icon.IconFilter = new AscCommonExcel.IconFilter();
		icon.IconFilter.IconSet = "3Stars";
		icon.IconFilter.IconId = 0;
		icon.IconFilter.ExtUri = "{test}";
		const hidden = new AscCommonExcel.FilterColumn();
		hidden.ColId = 1;
		hidden.isHiddenButton = true;
		hidden.ShowButton = false;
		ws.AutoFilter.FilterColumns = [icon, hidden];
		ws.AutoFilter.SortState = new AscCommonExcel.SortState();
		ws.AutoFilter.SortState.Ref = new Asc.Range(0, 1, 0, 3);
		const condition = new AscCommonExcel.SortCondition();
		condition.Ref = new Asc.Range(0, 1, 0, 3);
		condition.CustomList = "low,high";
		ws.AutoFilter.SortState.SortConditions = [condition];

		const rule = new AscCommonExcel.CConditionalFormattingRule();
		const formula = new AscCommonExcel.CFormulaCF();
		formula.Text = "A1>1";
		rule.type = Asc.ECfType.expression;
		rule.priority = 1;
		rule.aRuleElements.push(formula);
		rule.ranges = [new Asc.Range(0, 0, 0, 3)];
		rule.dxf = new AscCommonExcel.CellXfs();
		rule.dxf.border = new AscCommonExcel.Border();
		rule.dxf.border.initDefault();
		rule.dxf.border.outline = false;
		ws.setCFRule(rule);

		const result = openWorkbook(new AscCommonExcel.BinaryFileWriter(wb).Write()).getWorksheet(0);
		const columns = result.AutoFilter.FilterColumns;
		assert.deepEqual([columns[0].IconFilter.IconSet, columns[0].IconFilter.IconId, columns[0].IconFilter.ExtUri], ["3Stars", 0, "{test}"], "Filter by an icon");
		assert.deepEqual([columns[1].isHiddenButton, columns[1].ShowButton], [true, false], "Hidden button");
		assert.strictEqual(result.AutoFilter.SortState.SortConditions[0].CustomList, "low,high", "Order of a list");
		result._getCell(0, 2, function (cell) {
			assert.ok(cell.formulaParsed.getArrayFormulaRef(), "Array");
			assert.strictEqual(cell.formulaParsed.isArrayAlwaysCalculated, true, "Always calculated");
		});
		let outline;
		result.forEachConditionalFormattingRules(function (value) {
			outline = value.dxf.border.outline;
		});
		assert.strictEqual(outline, false, "Border");
	});

	QUnit.test("Results of functions that aren't known keep their type", function (assert) {
		const type = AscCommon.CellValueType;
		const set = function (value) {
			const ws = prepare([]);
			const wb = ws.workbook;
			AscCommonExcel.lockCustomFunctionRecalculate(true, function () {
				ws._getCell(0, 0, function (cell) {
					const result = new AscCommonExcel.CCellValue();
					cell.setValueData(new AscCommonExcel.UndoRedoData_CellValueData("OTHER(1)", Object.assign(result, value)));
				});
			});
			let saved;
			openWorkbook(new AscCommonExcel.BinaryFileWriter(wb).Write()).getWorksheet(0)._getCell(0, 0, function (cell) {
				saved = [cell.type, cell.text || cell.number];
			});
			return saved;
		};
		assert.deepEqual(set({type : type.Error, text : "#NAME?"}), [type.Error, "#NAME?"]);
		assert.deepEqual(set({type : type.Error, text : "#SPILL!"}), [type.Error, "#VALUE!"], "Newer errors are saved like this");
		assert.deepEqual(set({type : type.String, text : "text"}), [type.String, "text"]);
		assert.deepEqual(set({type : type.Bool, number : 1}), [type.Bool, 1]);
		assert.deepEqual(set({type : type.Number, number : 7}), [type.Number, 7]);
	});

	QUnit.test("Filters and sorting survive JSON", function (assert) {
		const json = window["AscJsonConverter"];
		const writer = new json.WriterToJSON();
		writer.InitSaveManager = {aDxfs: []};
		const dxfs = writer.InitSaveManager.aDxfs;
		const createDxf = function () {
			const dxf = new AscCommonExcel.CellXfs();
			dxf.font = new AscCommonExcel.Font();
			return dxf;
		};
		const filter = new AscCommonExcel.AutoFilter();
		filter.setStringRef("A1:C5");
		const icon = new AscCommonExcel.FilterColumn();
		icon.ColId = 0;
		icon.ShowButton = false;
		icon.isHiddenButton = true;
		icon.IconFilter = new AscCommonExcel.IconFilter();
		icon.IconFilter.IconSet = "3Stars";
		icon.IconFilter.IconId = 0;
		icon.IconFilter.ExtUri = "{test}";
		const color = new AscCommonExcel.FilterColumn();
		color.ColId = 1;
		color.ColorFilter = new Asc.ColorFilter();
		color.ColorFilter.dxf = createDxf();
		const bottom = new AscCommonExcel.FilterColumn();
		bottom.ColId = 2;
		bottom.Top10 = new Asc.Top10();
		bottom.Top10.Top = false;
		bottom.Top10.Val = 3;
		filter.FilterColumns = [icon, color, bottom];
		const condition = new AscCommonExcel.SortCondition();
		condition.Ref = AscCommonExcel.g_oRangeCache.getAscRange("B2:B5");
		condition.CustomList = "low,high";
		condition.IconSet = "3Arrows";
		condition.IconId = 2;
		condition.dxf = createDxf();
		filter.SortState = new AscCommonExcel.SortState();
		filter.SortState.Ref = AscCommonExcel.g_oRangeCache.getAscRange("A2:C5");
		filter.SortState.SortConditions = [condition];

		const reader = new json.ReaderFromJSON();
		const text = JSON.stringify(writer.SerAutoFilter(filter));
		reader.aDxfs = dxfs;
		const result = reader.AutoFilterFromJSON(JSON.parse(text));
		const columns = result.FilterColumns;
		assert.deepEqual([columns[0].IconFilter.IconSet, columns[0].IconFilter.IconId, columns[0].IconFilter.ExtUri], ["3Stars", 0, "{test}"], "Icon");
		assert.deepEqual([columns[0].isHiddenButton, columns[0].ShowButton], [true, false], "Hidden button");
		assert.strictEqual(columns[1].IconFilter, null);
		assert.ok(columns[1].ColorFilter.dxf && columns[1].ColorFilter.dxf === color.ColorFilter.dxf, "Format of the color");
		assert.strictEqual(columns[2].Top10.Top, false, "The lowest values");
		const sorted = result.SortState.SortConditions[0];
		assert.deepEqual([sorted.CustomList, sorted.IconSet, sorted.IconId], ["low,high", "3Arrows", 2], "Sorting");
		assert.ok(sorted.dxf === condition.dxf, "Format of the sorting");
		assert.strictEqual(reader.TableCustomStyleElementFromJSON({"type": "wholeTable", "size": 5, "dxfId": 1}).DxfId, 1, "Format of a table style");
	});

	let assertedPosition;
	// What the history writes and reads again
	function throughHistory(source, target, write, read) {
		const memory = new AscCommon.CMemory();
		source[write](memory);
		const size   = memory.GetCurPosition();
		const stream = new AscCommon.FT_Stream2(memory.GetData(0, size), size);
		target[read](stream);
		assertedPosition = [stream.cur, size];
		return target;
	}

	QUnit.test("Smart tags follow their cells", function (assert) {
		const ws = prepare(['<smartTags><cellSmartTags r="B2"><cellSmartTag type="0"/></cellSmartTags><cellSmartTags r="B5"><cellSmartTag type="1"/></cellSmartTags></smartTags>']);
		ws.insertRowsBefore(3, 2);
		has(assert, ws, 'r="B2"', "Above");
		has(assert, ws, 'r="B7"', "Moved");
		ws.removeRows(1, 1);
		assert.strictEqual(xml(ws).join("").indexOf('type="0"'), -1, "Gone with its cell");
		ws.removeRows(5, 5);
		assert.strictEqual(xml(ws).join("").indexOf("smartTags"), -1, "No empty list");
	});

	QUnit.test("Filters in the history", function (assert) {
		const filters = new AscCommonExcel.Filters();
		filters.Values = {"North": true, "12,5": true};
		filters.Blank = true;
		filters.calendarType = "hijri";
		filters.Dates = [new AscCommonExcel.AutoFilterDateElem(45000.25, 45000.5, 2)];
		const result = throughHistory(filters, new AscCommonExcel.Filters(), "Write_ToBinary2", "Read_FromBinary2");
		assert.strictEqual(assertedPosition[0], assertedPosition[1], "All of it is read");
		assert.deepEqual(Object.keys(result.Values).sort(), ["12,5", "North"], "Texts");
		assert.deepEqual([result.Blank, result.calendarType, result.clone().calendarType], [true, "hijri", "hijri"]);
		assert.deepEqual([result.Dates[0].start, result.Dates[0].end, result.Dates[0].dateTimeGrouping], [45000.25, 45000.5, 2], "Dates");

		const top = new Asc.Top10();
		top.FilterVal = 2.75;
		assert.strictEqual(throughHistory(top, new Asc.Top10(), "Write_ToBinary2", "Read_FromBinary2").FilterVal, 2.75, "Not rounded");
	});

	QUnit.test("Filter of a sheet view in the history", function (assert) {
		prepare([]);
		const filter = new Asc.CT_NsvFilter();
		filter.ref = new Asc.Range(1, 2, 3, 9);
		filter.filterId = "{1}";
		const column = new Asc.CT_ColumnFilter();
		column.colId = 1;
		column.filter = new AscCommonExcel.FilterColumn();
		column.filter.ColId = 1;
		column.filter.Filters = new AscCommonExcel.Filters();
		column.filter.Filters.Values = {"North": true};
		column.dxf = new AscCommonExcel.CellXfs();
		column.dxf.font = new AscCommonExcel.Font();
		column.dxf.font.setBold(true);
		filter.columnsFilter = [column];
		filter.sortRules = [new Asc.CT_SortRule()];

		const result = throughHistory(filter.clone(), new Asc.CT_NsvFilter(), "Write_ToBinary2", "Read_FromBinary2");
		assert.strictEqual(assertedPosition[0], assertedPosition[1], "All of it is read");
		assert.strictEqual(result.ref && result.ref.getName(), "B3:D10", "Range");
		assert.strictEqual(result.sortRules.length, 1, "Sorting");
		assert.deepEqual(Object.keys(result.columnsFilter[0].filter.Filters.Values), ["North"], "Texts");
		assert.ok(result.columnsFilter[0].dxf && result.columnsFilter[0].dxf.font.getBold(), "Format");
	});

	QUnit.test("Custom dashes of a line", function (assert) {
		const line = new AscFormat.CLn();
		line.setW(12700);
		line.setCustDash([100000, 200000, 700000, 300000]);
		assert.deepEqual(line.getDashPattern(), [1, 2, 7, 3], "Drawn");

		const saved = throughHistory(line, new AscFormat.CLn(), "Write_ToBinary", "Read_FromBinary");
		assert.strictEqual(assertedPosition[0], assertedPosition[1], "All of it is read");
		assert.ok(saved.IsIdentical(line) && line.createDuplicate().IsIdentical(line), "History and copy");

		const writer = new AscCommon.CBinaryFileWriter();
		writer.WriteLn(line);
		const size = writer.GetCurPosition();
		const reader = new AscCommon.BinaryPPTYLoader();
		const data = new Uint8Array(size + 4);
		new DataView(data.buffer).setUint32(0, size, true);
		data.set(writer.data.slice(0, size), 4);
		reader.stream = new AscCommon.FileStream(data, data.length);
		assert.deepEqual(reader.ReadLn().custDash, line.custDash, "File");

		saved.setPrstDash(3);
		assert.strictEqual(saved.custDash, null, "A preset replaces it");
		assert.notOk(saved.IsIdentical(line));
		line.setCustDash([0, 0]);
		assert.strictEqual(line.getDashPattern(), null, "Nothing to draw");
	});
});
