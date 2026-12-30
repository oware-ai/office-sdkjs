/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {

	function nothing() {
	}
	function no() {
		return false;
	}

	// Without what is on the screen
	Asc.spreadsheet_api.prototype._init = function () {
		this._loadModules();
	};
	Asc.spreadsheet_api.prototype._loadFonts = function (fonts, callback) {
		callback();
	};
	Asc.spreadsheet_api.prototype.onEndLoadFile = nothing;
	AscCommon.baseEditorsApi.prototype._onEndLoadSdk = nothing;
	Asc.ReadDefTableStyles = nothing;
	["_calcMaxDigitWidth", "_init", "_onWSSelectionChanged", "showWorksheet", "recalculateDrawingObjects", "restoreFocus",
		"Document_UpdateUndoRedoState"].forEach(function (name) {
		AscCommonExcel.WorkbookView.prototype[name] = nothing;
	});
	["_init", "updateRanges", "_autoFitColumnsWidth", "cleanSelection", "_drawSelection", "_scrollToRange", "draw", "_prepareDrawingObjects",
		"_initCellsArea", "getZoom", "_prepareCellTextMetricsCache", "_updateVisibleColsCount", "_calcActiveCellOffset"].forEach(function (name) {
		AscCommonExcel.WorksheetView.prototype[name] = nothing;
	});
	AscCommon.CHistory.prototype.UndoRedoEnd = function (point, params) {
		this.workbook.dependencyFormulas.unlockRecal();
		this.workbook.bUndoChanges = this.workbook.bRedoChanges = false;
		if (params.bIsOn)
			this.TurnOn();
	};

	const api = new Asc.spreadsheet_api({'id-view': 'editor_sdk'});
	api.FontLoader = {LoadDocumentFonts: nothing};
	window["Asc"]["editor"] = api;
	AscCommon.g_oTableId.init();
	api._onEndLoadSdk();
	api.isOpenOOXInBrowser = false;

	/** An object with every method, none of them does anything */
	function silent(target) {
		return new Proxy(Object.assign(function () {}, target), {
			get: function (object, name) {
				if ("symbol" === typeof name || "length" === name)
					return undefined;
				return Object.prototype.hasOwnProperty.call(target, name) ? target[name] : silent({});
			},
			apply: nothing
		});
	}

	/** As in a file from another application: the cells of a column have one formula together */
	function addSharedFormulas(ws) {
		[["P", "B2*3"], ["Q", "$B$3+B2"]].forEach(function (item) {
			const cells = ws.getRange2(item[0] + "2:" + item[0] + "5");
			const first = cells.getBBox0();
			const parsed = new AscCommonExcel.parserFormula(item[1], new AscCommonExcel.CCellWithFormula(ws, first.r1, first.c1), ws);
			parsed.parse();
			parsed.setShared(first.clone(), parsed.parent);
			cells._foreach(function (cell) { cell.setFormulaInternal(parsed); });
			parsed.buildDependencies();
			ws.workbook.dependencyFormulas.addToChangedRange2(ws.getId(), first);
		});
		ws.workbook.dependencyFormulas.calcTree();
	}

	/**
	 * A person's editor: the empty workbook, just opened
	 * @param {string} user
	 */
	function openEditor(user) {
		if (api.wbModel)
			AscCommon.History.Clear();
		AscCommon.g_oIdCounter.Clear();
		AscCommon.g_oTableId.Clear();
		AscCommonExcel.g_StyleCache.Clear();
		if (AscCommon.CollaborativeEditing)
			AscCommon.CollaborativeEditing.Clear();
		AscCommon.g_oIdCounter.Set_Load(true);
		api.OpenDocumentFromBin(null, AscCommon.getEmpty());
		api.initCollaborativeEditing({});
		const wb = api.wbModel;
		addSharedFormulas(wb.getWorksheet(0));
		// a view that shows nothing
		const view = silent({model: wb.getActiveWs()});
		api.wb = {
			model                         : wb,
			wsViews                       : [],
			getWorksheetById              : function (id) {
				const ws = wb.getWorksheetById(id);
				return ws ? silent({model: ws}) : null;
			},
			Document_UpdateUndoRedoState  : nothing,
			addToHistoryChangedRanges     : nothing,
			recalculateDrawingObjects     : nothing
		};
		api.wb.getWorksheet = function () { return view; };
		wb.handlers.add("getSelectionState", function () { return null; });
		wb.handlers.add("getLockDefNameManagerStatus", function () { return true; });
		AscCommon.g_oIdCounter.Set_UserId(user);
		AscCommon.g_oIdCounter.Set_Load(false);
		wb.snapshot = wb._getSnapshot();
		const editor = {
			wb   : wb,
			sent : []
		};
		const coEditing = api.collaborativeEditing;
		coEditing.m_oLogicDocument = {sendEvent: nothing, IsDocumentEditor: no, IsPresentationEditor: no, IsSpreadSheetEditor: function () { return true; }};
		coEditing.setFast(true);
		coEditing.startCollaborationEditing();
		// what sendChanges does, without the server
		coEditing.sendChanges = function (isUserSave, isAfterAskSave, changesToSend) {
			editor.sent.push(changesToSend);
			AscCommon.History.Clear();
		};
		return editor;
	}
	/** Does something and sends it, as one step of the person's own history */
	function act(editor, action) {
		AscCommon.History.Create_NewPoint();
		AscCommon.History.StartTransaction();
		action(editor.wb);
		AscCommon.History.EndTransaction();
		return send(editor);
	}
	function send(editor) {
		const serialized = editor.wb.SerializeHistory();
		api.collaborativeEditing.CoHistory.AddOwnChanges(serialized[1], null, serialized[2]);
		AscCommon.History.Clear();
		return serialized[0];
	}
	/** Gets what another person sent */
	function receive(editor, changes) {
		if (changes.length)
			editor.wb.DeserializeHistory(changes);
	}
	function undo(editor) {
		const before = editor.sent.length;
		api.collaborativeEditing.Undo();
		return [].concat.apply([], editor.sent.slice(before));
	}
	function redo(editor) {
		const before = editor.sent.length;
		api.collaborativeEditing.Redo();
		return [].concat.apply([], editor.sent.slice(before));
	}
	function plain(value) {
		return JSON.parse(JSON.stringify(value === undefined ? null : value, function (key, val) {
			if (/^(_hash|_index|Id|id|parent|ws|wb|worksheet|workbook|Get_Id)$/.test(key))
				return undefined;
			if ("ShowButton" === key && null === val)
				return true;
			return typeof val === "function" ? undefined : val;
		}));
	}
	function style(xfs) {
		const font = xfs.getFont() || new AscCommonExcel.Font();
		const fill = xfs.getFill();
		const color = fill && fill.bg();
		const num = xfs.getNum();
		const text = [font.getName(), font.getSize(), font.getBold(), font.getItalic(), font.getUnderline(), color ? color.getRgb() : "",
			num ? num.getFormat() : ""].join();
		return text === "Calibri,11,false,false,2,,General" ? "" : text;
	}
	function dump(wb) {
		const res = {names: [], sheets: []};
		wb.getDefinedNamesWB(Asc.c_oAscGetDefinedNamesList.All).forEach(function (name) {
			res.names.push([name.Name, name.Ref, name.LocalSheetId]);
		});
		res.names.sort();
		wb.aWorksheets.forEach(function (ws) {
			const sheet = {name: ws.getName(), hidden: ws.getHidden(), cells: {}, rows: {}, cols: {}};
			ws.getRange3(0, 0, 40, 20)._foreachNoEmpty(function (cell) {
				const xfs = cell.xfs;
				const text = (cell.isFormula() ? "=" + cell.getFormula() + " -> " : "") + cell.getValueWithoutFormat()
					+ (xfs && style(xfs) ? " " + style(xfs) : "");
				if (text)
					sheet.cells[cell.getName()] = text;
			});
			for (let row = 0; row < 40; ++row) {
				ws._getRowNoEmpty(row, function (r) {
					if (r && (r.getHidden() || r.getCustomHeight()))
						sheet.rows[row] = [r.getHidden(), r.getCustomHeight() && r.h];
				});
			}
			for (let col = 0; col < 20; ++col) {
				const c = ws._getColNoEmpty(col);
				if (c && (c.getHidden() || c.CustomWidth))
					sheet.cols[col] = [c.getHidden(), c.width];
			}
			sheet.merged = ws.mergeManager.getAll().map(function (elem) { return elem.bbox.getName(); }).sort();
			sheet.links = ws.hyperlinkManager.getAll().map(function (elem) { return elem.bbox.getName() + " " + elem.data.Hyperlink; }).sort();
			sheet.rules = Object.values(ws.aConditionalFormattingRules || {}).map(function (rule) {
				return [rule.ranges.map(function (r) { return r.getName(); }).join(" "), rule.type, rule.priority, rule.aRuleElements.map(function (element) {
					return element.aCFVOs ? element.aCFVOs.map(function (value) { return value.Val; }) : element.Text;
				})];
			}).sort();
			sheet.validations = (ws.dataValidations ? ws.dataValidations.elems : []).map(function (elem) {
				return [elem.ranges.map(function (r) { return r.getName(); }).join(" "), elem.type, elem.formula1 && elem.formula1.text, elem.formula2 && elem.formula2.text, elem.prompt, elem.error];
			}).sort();
			sheet.filter = ws.AutoFilter ? [ws.AutoFilter.Ref.getName(), plain(ws.AutoFilter.FilterColumns), plain(ws.AutoFilter.SortState)] : null;
			sheet.tables = ws.TableParts.map(function (table) {
				return [table.DisplayName, table.Ref.getName(), table.TotalsRowCount, table.HeaderRowCount, plain(table.TableStyleInfo), plain(table.SortState),
					table.AutoFilter && [table.AutoFilter.Ref.getName(), plain(table.AutoFilter.FilterColumns)],
					table.TableColumns.map(function (c) { return [c.Name, table.TotalsRowCount && c.TotalsRowLabel, table.TotalsRowCount && c.TotalsRowFunction, c.getCalculatedColumnFormula()]; })];
			});
			sheet.sort = plain(ws.sortState);
			sheet.sparklines = ws.aSparklineGroups.map(function (group) {
				return group.arrSparklines.map(function (item) { return item.sqRef.getName().replace(/\$/g, "") + " " + item.f; }).sort();
			}).sort();
			sheet.watches = ws.aCellWatches.map(function (item) { return item.r.getName(); }).sort();
			sheet.protectedRanges = ws.aProtectedRanges.map(function (item) {
				return item.name + " " + item.sqref.map(function (r) { return r.getName(); }).join(" ");
			}).sort();
			res.sheets.push(sheet);
		});
		return res;
	}

	function put(ws, name, value) {
		ws.getRange2(name).setValue(value);
	}
	function range(name) {
		return AscCommonExcel.g_oRangeCache.getAscRange(name).clone();
	}
	// Rows and columns as the view inserts and deletes them
	function insertRows(ws, row, count) {
		ws.insertRowsBefore(row, count);
	}
	function removeRows(ws, from, to) {
		ws.removeRows(from, to);
	}
	function insertCols(ws, col, count) {
		ws.insertColsBefore(col, count);
	}
	function removeCols(ws, from, to) {
		ws.removeCols(from, to);
	}
	const CASES = {
		"delete row"   : function (wb) { removeRows(wb.getWorksheet(0), 1, 1); },
		"delete rows 1-3" : function (wb) { removeRows(wb.getWorksheet(0), 1, 3); },
		"insert row"   : function (wb) { insertRows(wb.getWorksheet(0), 2, 1); },
		"delete column": function (wb) { removeCols(wb.getWorksheet(0), 1, 1); },
		"insert column": function (wb) { insertCols(wb.getWorksheet(0), 1, 2); },
		"delete sheet" : function (wb) { wb.removeWorksheet(1); },
		"delete first sheet" : function (wb) { wb.removeWorksheet(0); },
		"shift cells up" : function (wb) { wb.getWorksheet(0).getRange2("B2:B2").deleteCellsShiftUp(); },
		"shift cells left" : function (wb) { wb.getWorksheet(0).getRange2("A8:A8").deleteCellsShiftLeft(); },
		"move range"   : function (wb) { wb.getWorksheet(0)._moveRange(range("B2:B3"), range("H2:H3")); },
		"rename sheet" : function (wb) { wb.getWorksheet(0).setName("Other"); },
		"merge"        : function (wb) { wb.getWorksheet(0).getRange2("B2:C3").merge(Asc.c_oAscMergeOptions.Merge); },
		"unmerge"      : function (wb) { wb.getWorksheet(0).getRange2("F1:G1").unmerge(); },
		"sort"         : function (wb) { wb.getWorksheet(0).getRange2("J2:K5").sort(Asc.c_oAscSortOptions.Ascending, 9); },
		"table"        : function (wb) { wb.getWorksheet(0).autoFilters.addAutoFilter("TableStyleMedium2", range("A1:C3")); },
		"filter on"    : function (wb) { wb.getWorksheet(0).autoFilters.addAutoFilter(null, range("A1:C3")); },
		"filter off"   : function (wb) { wb.getWorksheet(1).autoFilters.deleteAutoFilter(range("A1:B4")); },
		"apply filter" : function (wb) {
			const ws = wb.getWorksheet(1);
			const options = new Asc.AutoFiltersOptions();
			const filter = new Asc.AutoFilterObj();
			filter.asc_setType(Asc.c_oAscAutoFilterTypes.CustomFilters);
			const custom = new Asc.CustomFilters();
			custom.asc_setAnd(false);
			const one = new window["Asc"].CustomFilter();
			one.asc_setVal("2");
			one.asc_setOperator(Asc.c_oAscCustomAutoFilter.isGreaterThan);
			custom.asc_setCustomFilters([one]);
			filter.asc_setFilter(custom);
			options.asc_setFilterObj(filter);
			options.asc_setCellId("A1");
			ws.autoFilters.applyAutoFilter(options, range("A1:A1"));
		},
		"conditional format" : function (wb) {
			const rule = new AscCommonExcel.CConditionalFormattingRule();
			rule.asc_setType(Asc.c_oAscCFType.duplicateValues);
			rule.ranges = [range("B2:B3")];
			wb.getWorksheet(0).setCFRule(rule);
		},
		"delete conditional format" : function (wb) {
			const ws = wb.getWorksheet(1);
			ws.deleteCFRule(Object.keys(ws.aConditionalFormattingRules)[0], true);
		},
		"validation"   : function (wb) {
			const ws = wb.getWorksheet(0);
			const validation = new window["AscCommonExcel"].CDataValidation();
			validation.asc_setType(Asc.c_oAscEDataValidationType.List);
			validation.asc_setFormula1(new window["Asc"].CDataFormula("1,2,3"));
			validation.ranges = [range("D1:D4")];
			ws.addDataValidation(validation, true);
		},
		"name"         : function (wb) {
			wb.editDefinesNames(null, new Asc.asc_CDefName("Added", "Sheet1!$B$2:$B$3", null, Asc.c_oAscDefNameType.none));
		},
		"change name"  : function (wb) {
			wb.editDefinesNames(new Asc.asc_CDefName("Total", "Sheet1!$B$4", null, Asc.c_oAscDefNameType.none),
				new Asc.asc_CDefName("Sum", "Sheet1!$B$2", null, Asc.c_oAscDefNameType.none));
		},
		"delete name"  : function (wb) {
			wb.delDefinesNames(new Asc.asc_CDefName("Total", "Sheet1!$B$4", null, Asc.c_oAscDefNameType.none));
		},
		"copy sheet"   : function (wb) { wb.copyWorksheet(0, 1, "Copy"); },
		"move sheet"   : function (wb) { wb.replaceWorksheet(0, 1); },
		"add sheet"    : function (wb) { wb.createWorksheet(1, "New"); },
		"link"         : function (wb) {
			const link = new AscCommonExcel.Hyperlink();
			link.Ref = wb.getWorksheet(0).getRange2("A5");
			link.Hyperlink = "https://example.com";
			link.Ref.setHyperlink(link);
		},
		"number"       : function (wb) { put(wb.getWorksheet(0), "B3", "50"); },
		"clear"        : function (wb) { wb.getWorksheet(0).getRange2("B2:C3").cleanAll(); },
		"hide row"     : function (wb) { wb.getWorksheet(0).setRowHidden(true, 1, 2); },
		"hide column"  : function (wb) { wb.getWorksheet(0).setColHidden(true, 1, 1); },
		"row height"   : function (wb) { wb.getWorksheet(0).setRowHeight(40, 1, 2, true); },
		"column width" : function (wb) { wb.getWorksheet(0).setColWidth(30, 1, 1); },
		"total row"    : function (wb) {
			wb.getWorksheet(0).autoFilters.changeFormatTableInfo(getTableName(wb), Asc.c_oAscChangeTableStyleInfo.rowTotal, true);
		},
		"banded columns" : function (wb) {
			wb.getWorksheet(0).autoFilters.changeFormatTableInfo(getTableName(wb), Asc.c_oAscChangeTableStyleInfo.columnBanded, true);
		},
		"table style"  : function (wb) { wb.getWorksheet(0).autoFilters.changeTableStyleInfo("TableStyleLight1", range("M2:M2")); },
		"table name"   : function (wb) { wb.getWorksheet(0).autoFilters.changeDisplayNameTable(getTableName(wb), "Prices"); },
		"table to range" : function (wb) { wb.getWorksheet(0).autoFilters.convertTableToRange(getTableName(wb)); },
		"table range"  : function (wb) { wb.getWorksheet(0).autoFilters.changeTableRange(getTableName(wb), range("M1:N8")); },
		"delete table row" : function (wb) { wb.getWorksheet(0).getRange2("M3:N3").deleteCellsShiftUp(); },
		"column name"  : function (wb) { put(wb.getWorksheet(0), "N1", "Cost"); wb.getWorksheet(0).autoFilters.renameTableColumn(range("N1:N1")); },
		"sparkline"    : function (wb) { addSparkline(wb.getWorksheet(0), "B3:C3", "S5:S5"); },
		"delete sparkline" : function (wb) { wb.getWorksheet(0).removeSparklines(range("S2:S3")); },
		"protected range" : function (wb) { addProtected(wb.getWorksheet(0), "Mine", "D2:D5"); },
		"cell watch"   : function (wb) { wb.getWorksheet(0).addCellWatch(range("B3:B3"), true); },
		"bold"         : function (wb) { wb.getWorksheet(0).getRange2("A1:B2").setBold(true); }
	};
	function getTableName(wb) {
		return wb.getWorksheet(0).TableParts[0].DisplayName;
	}
	function addSparkline(ws, data, place) {
		const settings = new AscCommonExcel.sparklineGroup();
		settings.default();
		const group = new AscCommonExcel.sparklineGroup(true);
		group.setWorksheet(ws);
		group.set(settings);
		group.setSparklinesFromRange(range(data), range(place), true);
		ws.addSparklineGroups(group);
	}
	function addProtected(ws, name, where) {
		const protectedRange = new window["Asc"].CProtectedRange(ws, true);
		protectedRange.asc_setName(name);
		protectedRange.sqref = [range(where)];
		ws.addProtectedRange(protectedRange, true);
	}
	function prepare(wb) {
		const ws = wb.getWorksheet(0);
		[["J1", "k"], ["J2", "c"], ["J3", "a"], ["J4", "d"], ["J5", "b"], ["K2", "=J2&1"], ["K3", "=J3&1"], ["K4", "=J4&1"], ["K5", "=J5&1"]].forEach(
			function (item) { put(ws, item[0], item[1]); });
		const second = wb.createWorksheet(1, "Second");
		wb.createWorksheet(2, "Third");
		put(ws, "A1", "Name"); put(ws, "B1", "Number"); put(ws, "C1", "Twice");
		put(ws, "A2", "a"); put(ws, "B2", "10"); put(ws, "C2", "=B2*2");
		put(ws, "A3", "b"); put(ws, "B3", "20"); put(ws, "C3", "=B3*2");
		put(ws, "A4", "Sum"); put(ws, "B4", "=SUM(B2:B3)"); put(ws, "A10", "End"); put(ws, "B10", "5"); put(ws, "D4", "=Total+1"); put(ws, "D5", "=Second!A2+SUM(Second!A2:A4)");
		put(ws, "E8", "=B2+$B$3");
		put(second, "A1", "One"); put(second, "B1", "Two");
		put(second, "A2", "1"); put(second, "A3", "2"); put(second, "A4", "3");
		put(second, "C2", "=SUM(Sheet1!B2:B3)"); put(second, "C3", "=Sheet1!B2");
		wb.editDefinesNames(null, new Asc.asc_CDefName("Total", "Sheet1!$B$4", null, Asc.c_oAscDefNameType.none));
		ws.getRange2("F1:G1").merge(Asc.c_oAscMergeOptions.Merge);
		second.autoFilters.addAutoFilter(null, range("A1:B4"));
		const rule = new AscCommonExcel.CConditionalFormattingRule();
		rule.asc_setType(Asc.c_oAscCFType.duplicateValues);
		rule.ranges = [range("A2:A4")];
		second.setCFRule(rule);

		const own = new AscCommonExcel.CConditionalFormattingRule();
		own.asc_setType(Asc.c_oAscCFType.duplicateValues);
		own.ranges = [range("B2:B4")];
		ws.setCFRule(own);
		[[ws, "J2:J9", "J2>J1"], [ws, "K2:K9", "$B$3>$B4"], [second, "B2:B4", "Sheet1!$B$3>B2"]].forEach(function (item) {
			const formula = new AscCommonExcel.CConditionalFormattingRule();
			formula.asc_setType(Asc.c_oAscCFType.expression);
			formula.ranges = [range(item[1])];
			formula.aRuleElements = [new AscCommonExcel.CFormulaCF()];
			formula.aRuleElements[0].Text = item[2];
			item[0].setCFRule(formula);
		});
		const validation = new window["AscCommonExcel"].CDataValidation();
		validation.asc_setType(Asc.c_oAscEDataValidationType.List);
		validation.asc_setFormula1(new window["Asc"].CDataFormula("10,20,99"));
		validation.ranges = [range("B2:B3")];
		ws.addDataValidation(validation, true);
		[[ws, "T2:T9", "Custom", "T2>T1"], [ws, "U2:U9", "Whole", "$B$3", "$B4"], [ws, "G4:G5", "List", "Total"], [second, "D2:D4", "List", "Sheet1!$B$2:$B$3"],
			[second, "E2:E4", "Custom", "Sheet1!B2>1"]].forEach(function (item) {
			const formula = new window["AscCommonExcel"].CDataValidation();
			formula.asc_setType(Asc.c_oAscEDataValidationType[item[2]]);
			formula.asc_setFormula1(new window["Asc"].CDataFormula(item[3]));
			if (item[4])
				formula.asc_setFormula2(new window["Asc"].CDataFormula(item[4]));
			formula.ranges = [range(item[1])];
			formula._init(item[0]);
			item[0].addDataValidation(formula, true);
		});
		[["M1", "Item"], ["N1", "Price"], ["M2", "x"], ["N2", "1"], ["M3", "y"], ["N3", "2"], ["M4", "z"], ["N4", "3"], ["M5", "u"], ["N5", "4"], ["M6", "v"], ["N6", "5"]].forEach(
			function (item) { put(ws, item[0], item[1]); });
		ws.autoFilters.addAutoFilter("TableStyleMedium2", range("M1:N6"));
		put(ws, "E9", "=SUM(" + ws.TableParts[0].DisplayName + "[Price])");
		addSparkline(ws, "B2:C3", "S2:S3");
		addProtected(ws, "Numbers", "B2:B3");
		ws.addCellWatch(range("C3:C3"), true);
		ws.getRange2("H6:H7").setValue("=B2:B3*2", null, null, range("H6:H7"));
	}

	/** The cell with this text, wherever it is now */
	function find(ws, text) {
		let res = null;
		ws.getRange3(0, 0, 40, 20)._foreachNoEmpty(function (cell) {
			if (!res && (cell.isFormula() ? "=" + cell.getFormula().slice(0, text.length - 1) : cell.getValueWithoutFormat()) === text)
				res = {row: cell.nRow, col: cell.nCol};
		});
		if (!res)
			throw new Error("gone");
		return res;
	}
	function sheetWith(wb, text) {
		const ws = wb.aWorksheets.find(function (sheet) {
			try { return !!find(sheet, text); } catch (e) { return false; }
		});
		if (!ws)
			throw new Error("gone");
		return ws;
	}
	/** Changes the cell with this text */
	function change(wb, text, value) {
		const ws = sheetWith(wb, text);
		const place = find(ws, text);
		ws.getCell3(place.row, place.col).setValue(value);
	}
	// The other change is in what the own one moved or removed, so it can't be where it would have been without that
	const ELSEWHERE = ["shift cells up / row below", "shift cells up / delete a row below"];
	// Both changed the same
	const REFUSED = ["rename sheet / rename the first"];
	// What another person does in between. Everything is found by its text, so that it's the same thing at another place
	const OTHERS = {
		"cell elsewhere"        : function (wb) { change(wb, "5", "7"); },
		"three rows above"      : function (wb) { insertRows(sheetWith(wb, "Name"), 0, 3); },
		"column in front"       : function (wb) { insertCols(sheetWith(wb, "Name"), 0, 1); },
		"row below"             : function (wb) { const ws = sheetWith(wb, "End"); insertRows(ws, find(ws, "End").row, 2); },
		"delete a row below"    : function (wb) { const ws = sheetWith(wb, "End"); const row = find(ws, "End").row - 1; removeRows(ws, row, row); },
		"another formula"       : function (wb) { change(wb, "=SUM(B", "=1+1"); },
		"a number"              : function (wb) { change(wb, "20", "99"); },
		"a sheet"               : function (wb) { wb.createWorksheet(wb.getWorksheetCount(), "Their"); },
		"rename the first"      : function (wb) { sheetWith(wb, "Name").setName("Data"); },
		"rename the second"     : function (wb) { sheetWith(wb, "One").setName("Zwei"); },
		"rows on the second"    : function (wb) { insertRows(sheetWith(wb, "One"), 0, 2); },
		"merge elsewhere"       : function (wb) {
			const ws = sheetWith(wb, "End"), row = find(ws, "End").row, col = find(ws, "End").col;
			ws.getRange3(row, col, row + 1, col).merge(Asc.c_oAscMergeOptions.Merge);
		}
	};
	let messages = [];
	api.sendEvent = function (name, id) {
		if ("asc_onError" === name)
			messages.push(id);
	};
	QUnit.module("Undo while others are in the workbook");
	// All combinations take a minute: they run with #all, one of them with its name
	const hash = decodeURIComponent(window.location.hash.slice(1));
	const only = "all" === hash ? "" : hash;
	const ALWAYS = ["three rows above", "column in front", "row below"];
	const SOMETIMES = Object.keys(OTHERS).filter(function (name) { return -1 === ALWAYS.indexOf(name); });
	function getOthers(index) {
		const count = SOMETIMES.length;
		return hash ? Object.keys(OTHERS) : ALWAYS.concat(SOMETIMES[2 * index % count], SOMETIMES[(2 * index + 1) % count]);
	}
	Object.keys(CASES).forEach(function (name) {
		if (only && only !== name)
			return;
		QUnit.test(name, function (assert) {
			let editor = openEditor("1");
			const first = act(editor, prepare);
			const start = dump(editor.wb);
			let mine = act(editor, CASES[name]);
			const after = dump(editor.wb);
			assert.notDeepEqual(after, start, "It did something");
			const sentUndo = undo(editor);
			assert.deepEqual(dump(editor.wb), start, "Undone");
			const other = openEditor("2");
			receive(other, first);
			assert.deepEqual(dump(other.wb), start, "The other person has the same workbook");
			receive(other, mine);
			assert.deepEqual(dump(other.wb), after, "and gets the change");
			receive(other, sentUndo);
			assert.deepEqual(dump(other.wb), start, "and the undo");
		});
	});

	QUnit.module("Undo after a change of another person");
	Object.keys(CASES).forEach(function (name, index) {
		getOthers(index).forEach(function (otherName) {
			const title = name + " / " + otherName;
			if (only && only !== name && only !== title)
				return;
			QUnit.test(title, function (assert) {
				// Only the other change
				let editor = openEditor("1");
				const first = act(editor, prepare);
				let other = openEditor("2");
				receive(other, first);
				act(other, OTHERS[otherName]);
				const expected = dump(other.wb);

				editor = openEditor("1");
				act(editor, prepare);
				const mine = act(editor, CASES[name]);
				other = openEditor("2");
				receive(other, first);
				receive(other, mine);
				let their;
				try {
					their = act(other, OTHERS[otherName]);
				} catch (e) {
					AscCommon.History.EndTransaction();
					assert.ok("gone" === e.message, "Nothing to change: " + e.message);
					return;
				}
				const between = dump(other.wb);

				editor = openEditor("1");
				act(editor, prepare);
				act(editor, CASES[name]);
				receive(editor, their);
				assert.deepEqual(dump(editor.wb), between, "Both have both changes");
				messages = [];
				const sentUndo = undo(editor);
				const undone = dump(editor.wb);
				if (messages.length) {
					assert.ok(-1 !== REFUSED.indexOf(title), "Refused: " + title);
					assert.deepEqual(undone, between, "Refused, nothing is changed");
					assert.strictEqual(sentUndo.length, 0, "and nothing sent");
					return;
				}
				if (-1 === ELSEWHERE.indexOf(title))
					assert.deepEqual(undone, expected, "Only the other change is left");
				other = openEditor("2");
				[first, mine, their, sentUndo].forEach(function (changes) { receive(other, changes); });
				assert.deepEqual(dump(other.wb), undone, "Others see the same");

				editor = openEditor("1");
				act(editor, prepare);
				act(editor, CASES[name]);
				receive(editor, their);
				const sent = [undo(editor)];
				assert.ok(api.collaborativeEditing.CanRedo(), "There is something to redo");
				sent.push(redo(editor));
				assert.deepEqual(messages, [], "Redone");
				assert.deepEqual(dump(editor.wb), between, "Both changes are there again");
				sent.push(undo(editor));
				assert.deepEqual(dump(editor.wb), undone, "And undone again");
				sent.push(redo(editor));
				const last = dump(editor.wb);
				assert.deepEqual(last, between, "And redone again");
				other = openEditor("2");
				[first, mine, their].concat(sent).forEach(function (changes) { receive(other, changes); });
				assert.deepEqual(dump(other.wb), last, "Others see that too");
			});
		});
	});

	QUnit.module("Several steps");
	const STEPS = [["insert row", "sort"], ["delete row", "sort"], ["merge", "delete column"], ["table", "delete row"], ["name", "rename sheet", "delete sheet"],
		["validation", "conditional format", "delete row"], ["insert column", "insert row", "link"], ["filter on", "insert row", "apply filter"], ["delete sheet", "delete row"]];
	STEPS.forEach(function (names) {
		// a sheet that the other person worked in since can't be deleted again
		const others = -1 === names.indexOf("delete sheet") ? ["cell elsewhere", "rows on the second", "row below"] : ["row below"];
		others.forEach(function (otherName) {
			const title = names.join(" + ") + " / " + otherName;
			if (only && only !== title)
				return;
			QUnit.test(title, function (assert) {
				const editor = openEditor("1");
				const all = [act(editor, prepare)];
				const states = [dump(editor.wb)];
				names.forEach(function (name) {
					all.push(act(editor, CASES[name]));
					states.push(dump(editor.wb));
				});
				messages = [];
				for (let i = names.length - 1; i >= 0; --i) {
					all.push(undo(editor));
					assert.deepEqual(dump(editor.wb), states[i], "Undone: " + names[i]);
				}
				names.forEach(function (name, i) {
					all.push(redo(editor));
					assert.deepEqual(dump(editor.wb), states[i + 1], "Redone: " + name);
				});
				const final = dump(editor.wb);
				let other = openEditor("2");
				all.forEach(function (changes) { receive(other, changes); });
				assert.deepEqual(dump(other.wb), final, "Others see the same");

				// The other person does something between every two undos and redos
				const steps = [prepare].concat(names.map(function (name) { return CASES[name]; })).map(function (action) {
					return function (own) { return act(own, action); };
				});
				names.forEach(function () { steps.push(undo); });
				names.forEach(function () { steps.push(redo); });
				const between = [OTHERS[otherName], function (wb) { insertRows(sheetWith(wb, "Name"), 0, 1); }];
				messages = [];
				const log = [];
				/** Everything again in the own editor, up to now. There is only one editor at a time */
				const replay = function () {
					const own = openEditor("1");
					log.forEach(function (item) { item.isOwn ? item.run(own) : receive(own, item.sent); });
					return own;
				};
				let current;
				const theirs = [];
				steps.forEach(function (step, i) {
					current = replay();
					log.push({isOwn: true, run: step, sent: step(current)});
					if (i <= names.length || i === 2 * names.length || i === steps.length - 1)
						return;
					other = openEditor("2");
					log.forEach(function (item) { receive(other, item.sent); });
					const change = between[theirs.length % 2];
					log.push({isOwn: false, sent: act(other, change)});
					theirs.push(change);
				});
				assert.deepEqual(messages, [], "Nothing is refused");
				const all2 = dump(current.wb);
				other = openEditor("2");
				log.forEach(function (item) { receive(other, item.sent); });
				assert.deepEqual(dump(other.wb), all2, "Both see the same after changes in between");
				other = openEditor("2");
				act(other, prepare);
				names.forEach(function (name) { act(other, CASES[name]); });
				theirs.forEach(function (change) { act(other, change); });
				assert.deepEqual(all2, dump(other.wb), "All steps and all changes of the other person are there");

				current = replay();
				names.forEach(function () { undo(current); });
				const left = dump(current.wb);
				other = openEditor("2");
				act(other, prepare);
				theirs.forEach(function (change) { act(other, change); });
				assert.deepEqual(left, dump(other.wb), "Only the changes of the other person are left after undoing it all again");
			});
		});
	});

	QUnit.module("Drawings");
	/** Row and column of the only drawing. The view moves drawings with their rows, so that both changes are in one step */
	function getAnchor(wb) {
		const base = wb.getWorksheet(0).Drawings[0];
		return [base.from.col, base.from.row, base.to.row];
	}
	function moveAnchor(wb, rows) {
		const base = wb.getWorksheet(0).Drawings[0];
		const end = base.to.row > base.from.row ? base.to.row + rows : base.to.row;
		base.graphicObject.setDrawingBaseCoords(base.from.col, 0, base.from.row + rows, 0, base.to.col, 0, end, 0, 0, 0, 50, 30);
	}
	function addShape(toCol, toRow) {
		return function (wb) {
			const shape = new AscFormat.CShape();
			shape.setSpPr(new AscFormat.CSpPr());
			shape.setBDeleted(false);
			shape.setWorksheet(wb.getWorksheet(0));
			shape.addToDrawingObjects();
			shape.setDrawingBaseCoords(4, 0, 9, 0, toCol, 0, toRow, 0, 0, 0, 50, 30);
		};
	}
	[["with an end", 6, 14], ["without an end", 0, 0]].forEach(function (item) {
		QUnit.test("A drawing " + item[0] + " stays with its rows", function (assert) {
			const end = function (row) { return item[2] ? row + 5 : 0; };
			const deleteRow = function (wb) { wb.getWorksheet(0).removeRows(1, 1); moveAnchor(wb, -1); };
			const insertRows = function (wb) { wb.getWorksheet(0).insertRowsBefore(0, 3); moveAnchor(wb, 3); };
			let other;
			const first = [];
			let editor = openEditor("1");
			first.push(act(editor, prepare), act(editor, addShape(item[1], item[2])), act(editor, deleteRow));
			assert.deepEqual(getAnchor(editor.wb), [4, 8, end(8)]);

			other = openEditor("2");
			first.forEach(function (changes) { receive(other, changes); });
			const their = act(other, insertRows);
			assert.deepEqual(getAnchor(other.wb), [4, 11, end(11)], "The other person's rows");

			editor = openEditor("1");
			act(editor, prepare);
			act(editor, addShape(item[1], item[2]));
			act(editor, deleteRow);
			receive(editor, their);
			const undone = undo(editor);
			assert.deepEqual(getAnchor(editor.wb), [4, 12, end(12)], "Undone");
			const redone = redo(editor);
			assert.deepEqual(getAnchor(editor.wb), [4, 11, end(11)], "Redone");
			undo(editor);
			assert.deepEqual(getAnchor(editor.wb), [4, 12, end(12)], "Undone again");

			other = openEditor("2");
			first.concat([their, undone]).forEach(function (changes) { receive(other, changes); });
			assert.deepEqual(getAnchor(other.wb), [4, 12, end(12)], "The other person sees it undone");
			receive(other, redone);
			assert.deepEqual(getAnchor(other.wb), [4, 11, end(11)], "The other person sees it redone");
		});
	});

	function addGroup(wb) {
		const group = new AscFormat.CGroupShape();
		group.setSpPr(new AscFormat.CSpPr());
		group.setBDeleted(false);
		group.setWorksheet(wb.getWorksheet(0));
		group.addToDrawingObjects();
		group.setDrawingBaseCoords(4, 0, 9, 0, 6, 0, 14, 0, 0, 0, 50, 30);
		addToGroup("mine")(wb);
	}
	function addToGroup(name) {
		return function (wb) {
			const shape = new AscFormat.CShape();
			shape.setBDeleted(false);
			shape.setMacro(name);
			wb.getWorksheet(0).Drawings[0].graphicObject.addToSpTree(0, shape);
		};
	}
	function getNames(wb) {
		return wb.getWorksheet(0).Drawings.map(function (base) { return base.graphicObject.spTree.map(function (shape) { return shape.macro; }); });
	}
	QUnit.test("A group of drawings", function (assert) {
		const mine = [addGroup, addToGroup("second")];
		let editor = openEditor("1");
		const first = [act(editor, prepare)].concat(mine.map(function (action) { return act(editor, action); }));
		let other = openEditor("2");
		first.forEach(function (changes) { receive(other, changes); });
		const their = act(other, addToGroup("theirs"));
		assert.deepEqual(getNames(other.wb), [["theirs", "second", "mine"]]);

		editor = openEditor("1");
		act(editor, prepare);
		mine.forEach(function (action) { act(editor, action); });
		receive(editor, their);
		const undone = undo(editor);
		assert.deepEqual(getNames(editor.wb), [["theirs", "mine"]], "Undone");
		const redone = redo(editor);
		assert.deepEqual(getNames(editor.wb), [["theirs", "second", "mine"]], "Redone");

		other = openEditor("2");
		first.concat([their, undone]).forEach(function (changes) { receive(other, changes); });
		assert.deepEqual(getNames(other.wb), [["theirs", "mine"]], "The other person sees it undone");
		receive(other, redone);
		assert.deepEqual(getNames(other.wb), [["theirs", "second", "mine"]], "The other person sees it redone");
	});

	QUnit.test("The other person added to the group between two undone steps", function (assert) {
		const editor = openEditor("1");
		const first = [act(editor, prepare), act(editor, addGroup), act(editor, addToGroup("second")), act(editor, addToGroup("third"))];
		first.push(undo(editor));
		assert.deepEqual(getNames(editor.wb), [["second", "mine"]]);
		let other = openEditor("2");
		first.forEach(function (changes) { receive(other, changes); });
		const their = act(other, addToGroup("theirs"));

		const again = openEditor("1");
		act(again, prepare);
		[addGroup, addToGroup("second"), addToGroup("third")].forEach(function (action) { act(again, action); });
		undo(again);
		receive(again, their);
		const sent = [undo(again)];
		assert.deepEqual(getNames(again.wb), [["theirs", "mine"]], "Both undone");
		sent.push(redo(again));
		assert.deepEqual(getNames(again.wb), [["theirs", "second", "mine"]], "One redone");
		sent.push(redo(again));
		assert.deepEqual(getNames(again.wb), [["theirs", "third", "second", "mine"]], "Both redone");

		other = openEditor("2");
		first.concat([their], sent).forEach(function (changes) { receive(other, changes); });
		assert.deepEqual(getNames(other.wb), [["theirs", "third", "second", "mine"]], "The other person sees the same");
	});
	QUnit.test("The other person inserted rows above a new group", function (assert) {
		let editor = openEditor("1");
		const first = [act(editor, prepare), act(editor, addGroup)];
		let other = openEditor("2");
		first.forEach(function (changes) { receive(other, changes); });
		const their = act(other, function (wb) { insertRows(wb.getWorksheet(0), 0, 2); });

		editor = openEditor("1");
		act(editor, prepare);
		act(editor, addGroup);
		receive(editor, their);
		const undone = undo(editor);
		assert.deepEqual(getNames(editor.wb), [], "Undone");
		const redone = redo(editor);
		assert.deepEqual(getNames(editor.wb), [["mine"]], "Redone");

		other = openEditor("2");
		first.concat([their, undone]).forEach(function (changes) { receive(other, changes); });
		assert.deepEqual(getNames(other.wb), [], "The other person sees it undone");
		receive(other, redone);
		assert.deepEqual(getNames(other.wb), [["mine"]], "The other person sees it redone");
	});

	QUnit.module("What can't be undone");
	QUnit.test("The other person changed the same cell", function (assert) {
		let editor = openEditor("1");
		const first = act(editor, prepare);
		const merge = act(editor, CASES["merge"]);
		const mine = act(editor, function (wb) { put(wb.getWorksheet(0), "B10", "50"); put(wb.getWorksheet(0), "A20", "mine"); });
		const other = openEditor("2");
		[first, merge, mine].forEach(function (changes) { receive(other, changes); });
		const their = act(other, function (wb) { put(wb.getWorksheet(0), "B10", "60"); });
		const before = dump(other.wb);

		editor = openEditor("1");
		act(editor, prepare);
		act(editor, CASES["merge"]);
		act(editor, function (wb) { put(wb.getWorksheet(0), "B10", "50"); put(wb.getWorksheet(0), "A20", "mine"); });
		receive(editor, their);
		messages = [];
		for (let i = 1; i < 3; ++i) {
			assert.strictEqual(undo(editor).length, 0, "Nothing is sent");
			assert.deepEqual(messages, [Asc.c_oAscError.ID.CannotUndoChangedByOthers, Asc.c_oAscError.ID.CannotUndoChangedByOthers].slice(0, i), "The person is told");
			assert.deepEqual(dump(editor.wb), before, "All of the step stays");
		}
		assert.ok(api.collaborativeEditing.CanUndo(), "The step isn't used up");
		assert.notOk(api.collaborativeEditing.CanRedo(), "Nothing to redo");
	});
	QUnit.test("A refused step leaves the changes of the others as they are", function (assert) {
		const mine = function (wb) { put(wb.getWorksheet(0), "B10", "50"); addToGroup("second")(wb); };
		let editor = openEditor("1");
		const first = [act(editor, prepare), act(editor, addGroup), act(editor, mine)];
		const other = openEditor("2");
		first.forEach(function (changes) { receive(other, changes); });
		const their = act(other, function (wb) { put(wb.getWorksheet(0), "B10", "60"); addToGroup("theirs")(wb); });

		editor = openEditor("1");
		[prepare, addGroup, mine].forEach(function (action) { act(editor, action); });
		receive(editor, their);
		const getPositions = function () {
			return api.collaborativeEditing.CoHistory.Changes.filter(function (change) { return change.oClass instanceof AscDFH.CChangesDrawingsContent; })
				.map(function (change) { return [change.oClass.Pos, change.oClass.UseArray, change.oClass.PosArray.slice(), change.oClass.Items.length]; });
		};
		const before = getPositions();
		assert.ok(before.length > 2);
		messages = [];
		assert.strictEqual(undo(editor).length, 0);
		assert.deepEqual(messages, [Asc.c_oAscError.ID.CannotUndoChangedByOthers]);
		assert.deepEqual(getPositions(), before);
	});
	QUnit.test("Something new after an undo", function (assert) {
		const editor = openEditor("1");
		act(editor, prepare);
		act(editor, CASES["merge"]);
		undo(editor);
		assert.ok(api.collaborativeEditing.CanRedo());
		act(editor, CASES["bold"]);
		assert.notOk(api.collaborativeEditing.CanRedo());
	});

	QUnit.module("Scripts while others are in the workbook");

	const Lock = AscCommonExcel.c_oAscLockTypeElem, SubLock = AscCommonExcel.c_oAscLockTypeElemSubType;

	function openFilled() {
		const editor = openEditor("a");
		const coEditing = api.collaborativeEditing;
		act(editor, prepare);
		// as WorkbookView does it: undone rows and columns are not counted any more
		editor.wb.handlers.add("undoRedoAddRemoveRowCols", function (sheetId, type, range) {
			const isRow = AscCH.historyitem_Worksheet_AddRows === type || AscCH.historyitem_Worksheet_RemoveRows === type;
			if (AscCH.historyitem_Worksheet_AddRows === type)
				coEditing.removeRowsRange(sheetId, range.clone(true));
			if (isRow)
				coEditing.undoRows(sheetId, range.r2 - range.r1 + 1);
		});
		coEditing.m_arrNeedUnlock.length = coEditing.m_arrNeedUnlock2.length = 0;
		coEditing.clearRecalcIndex();
		coEditing.m_oInsertRows = {};
		coEditing.m_oInsertColumns = {};
		return editor;
	}
	/** Runs a script as a plugin does */
	function runScript(editor, script, serverAnswer) {
		const coEditing = api.collaborativeEditing;
		const run = {asked: [], pending: null, calls: 0};
		editor.wb.oApi = api;
		api.canEdit = api.wb.canEdit = function () { return true; };
		api.CoAuthoringApi.getParticipantName = function (id) { return "user " + id; };
		coEditing.handlers.trigger = function (name, elements, callback) {
			if ("askLock" !== name)
				return;
			run.asked = elements.map(function (element) {
				const info = element.rangeOrObjectId;
				return [element.type, element.subType, element.sheetId, info && undefined !== info.c1 ? new Asc.Range(info.c1, info.r1, info.c2, info.r2).getName() : info];
			});
			run.pending = function (isRefused) {
				run.pending = null;
				callback(isRefused ? {"error": "locked"} : {"lock": true});
			};
		};
		if (!api.canRunBuilderScript())
			return null;
		script(editor.wb);
		api._onEndBuilderScript(function (result, refusal) {
			++run.calls;
			run.result = result;
			run.refusal = refusal;
		});
		run.waited = !!run.pending;
		if (run.pending && "wait" !== serverAnswer)
			run.pending("refuse" === serverAnswer);
		return run;
	}
	/** Another person takes a lock */
	function holdByOther(type, subType, sheetId, info) {
		const coEditing = api.collaborativeEditing;
		if (info instanceof Asc.Range)
			info = new AscCommonExcel.asc_CCollaborativeRange(info.c1, info.r1, info.c2, info.r2);
		const lock = new AscCommonExcel.CLock(coEditing.getLockInfo(type, subType, sheetId, info));
		lock.setType(AscCommon.c_oAscLockTypes.kLockTypeOther);
		lock.UserId = "b";
		coEditing.addUnlock(lock);
	}
	const sheetId = function (editor, index) { return editor.wb.getWorksheet(index || 0).getId(); };

	QUnit.test("Takes the locks of what it changed", function (assert) {
		const cases = {
			"a cell"  : [CASES["number"], function (id) { return [[Lock.Range, null, id, "B3"]]; }],
			"a block" : [function (wb) {
				["B2", "C2", "B3", "C3"].forEach(function (name) { put(wb.getWorksheet(0), name, "7"); });
			}, function (id) { return [[Lock.Range, null, id, "B2:C3"]]; }],
			"a new row, and a cell below it" : [function (wb) {
				insertRows(wb.getWorksheet(0), 2, 1);
				put(wb.getWorksheet(0), "B3", "new");
				put(wb.getWorksheet(0), "B4", "60");
			}, function (id) { return [[Lock.Range, SubLock.InsertRows, id, "3:3"], [Lock.Range, null, id, "B3"]]; }],
			"a sheet's name" : [CASES["rename sheet"], function (id) { return [[Lock.Sheet, null, id, id]]; }],
			"a new sheet with a value" : [function (wb) {
				put(wb.createWorksheet(1, "New"), "A1", "1");
			}, function () { return [[Lock.Sheet, null, AscCommonExcel.c_oAscLockAddSheet, AscCommonExcel.c_oAscLockAddSheet]]; }],
			"hidden rows" : [CASES["hide row"], function (id) { return [[Lock.Range, SubLock.ChangeProperties, id, "A1"]]; }]
		};
		Object.keys(cases).forEach(function (name) {
			const editor = openFilled();
			const run = runScript(editor, cases[name][0]);
			assert.deepEqual(run.asked, cases[name][1](sheetId(editor)), name);
			assert.deepEqual([run.waited, run.calls, run.result, run.refusal], [true, 1, true, undefined], name + ": answered after the server did");
		});
	});
	QUnit.test("Is undone if another person holds a part of it", function (assert) {
		const editor = openFilled();
		const before = dump(editor.wb);
		holdByOther(Lock.Range, null, sheetId(editor), range("B4"));
		const run = runScript(editor, function (wb) {
			put(wb.getWorksheet(0), "C2", "other");
			insertRows(wb.getWorksheet(0), 1, 2);
			put(wb.getWorksheet(0), "B6", "lost");
		});
		assert.deepEqual(run.refusal, {"error": "locked", "locked": [{"type": "range", "sheet": "Sheet1", "range": "B4", "user": "user b"}]}, "tells what was locked, and by whom");
		assert.deepEqual([run.result, run.waited, run.calls], [false, false, 1], "without asking the server");
		assert.deepEqual(dump(editor.wb), before, "nothing is changed");
		assert.strictEqual(AscCommon.History.Can_Redo(), false, "and it can't be redone");
		const next = runScript(editor, CASES["number"]);
		assert.deepEqual(next.asked, [[Lock.Range, null, sheetId(editor), "B3"]], "the undone rows are not counted");
	});
	QUnit.test("Is undone if the row it deletes is held", function (assert) {
		const editor = openFilled();
		const before = dump(editor.wb);
		holdByOther(Lock.Range, null, sheetId(editor), range("B3"));
		assert.strictEqual(runScript(editor, function (wb) { removeRows(wb.getWorksheet(0), 2, 2); }).result, false);
		assert.deepEqual(dump(editor.wb), before);
	});
	QUnit.test("Is undone if the server refuses", function (assert) {
		const editor = openFilled();
		const before = dump(editor.wb);
		const run = runScript(editor, CASES["number"], "refuse");
		assert.deepEqual([run.result, run.refusal.error, run.calls], [false, "locked", 1]);
		assert.deepEqual(dump(editor.wb), before);
	});
	QUnit.test("Nothing is sent and no other script runs until the server has answered", function (assert) {
		const editor = openFilled();
		const run = runScript(editor, CASES["number"], "wait");
		assert.deepEqual([run.calls, api.isLongAction(), api.canRunBuilderScript()], [0, true, false]);
		run.pending(false);
		assert.deepEqual([run.calls, api.isLongAction()], [1, false]);
	});
	QUnit.test("Without changes there is nothing to lock", function (assert) {
		const run = runScript(openFilled(), nothing);
		assert.deepEqual([run.asked, run.result, run.calls], [[], true, 1]);
	});
	QUnit.test("Every kind of change has its locks", function (assert) {
		Object.keys(CASES).forEach(function (name) {
			const editor = openFilled();
			const run = runScript(editor, CASES[name]);
			// Everybody has cell watches of their own
			assert.ok(run.result && run.calls === 1 && ("cell watch" === name) !== !!run.asked.length, name + ": " + JSON.stringify(run.asked));
		});
	});
});
