/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * The locks of what a script changed. They are the same as for the same change made by hand, but a script has made its
 * changes already: the locks are read from its changes, in the order they were made, because rows and columns that the
 * script adds or deletes move the cells of the changes after them.
 */
(function (window) {
	const ElemType = AscCommonExcel.c_oAscLockTypeElem;
	const SubType = AscCommonExcel.c_oAscLockTypeElemSubType;
	const LockType = AscCommon.c_oAscLockTypes;

	function getTypes(prefix, names) {
		return new Set(names.map(function (name) {
			return AscCH[prefix + name];
		}));
	}
	// What a person sets without a lock
	const FREE = getTypes("historyitem_Worksheet_", ["Null", "SetTopLeftCell", "SetActiveNamedSheetView", "AddCellWatch", "DelCellWatch"]);
	const WHOLE_SHEET = getTypes("historyitem_Worksheet_", ["Rename", "Hide", "PivotAdd", "PivotDelete", "PivotReplace", "PivotReplaceKeepRecords"]);
	const PROPERTIES = getTypes("historyitem_Worksheet_", ["ColProp", "RowProp", "RowHide", "GroupRow", "GroupCol", "CollapsedRow", "CollapsedCol"]);
	const ROWS_AND_COLUMNS = new Map([
		[AscCH.historyitem_Worksheet_AddRows, SubType.InsertRows],
		[AscCH.historyitem_Worksheet_RemoveRows, SubType.DeleteRows],
		[AscCH.historyitem_Worksheet_AddCols, SubType.InsertColumns],
		[AscCH.historyitem_Worksheet_RemoveCols, SubType.DeleteColumns]
	]);
	const FILTERING = getTypes("historyitem_AutoFilter_", ["Apply", "Sort", "ClearFilterColumn", "CleanAutoFilter"]);

	/** Joins cells to as few ranges as rows with the same columns allow */
	function joinCells(cells) {
		const rows = new Map();
		cells.forEach(function (key) {
			const at = key.split(":");
			const row = +at[0];
			if (!rows.has(row))
				rows.set(row, []);
			rows.get(row).push(+at[1]);
		});
		const result = [];
		let open = new Map();
		Array.from(rows.keys()).sort(function (a, b) { return a - b; }).forEach(function (row) {
			const next = new Map();
			const cols = rows.get(row).sort(function (a, b) { return a - b; });
			for (let i = 0, start = 0; i < cols.length; ++i) {
				if (cols[i] + 1 === cols[i + 1])
					continue;
				const key = cols[start] + ":" + cols[i];
				let range = open.get(key);
				if (range && range.r2 === row - 1)
					range.r2 = row;
				else
					result.push(range = new Asc.Range(cols[start], row, cols[i], row));
				next.set(key, range);
				start = i + 1;
			}
			open = next;
		});
		return result;
	}

	function CScriptLocks(collaborativeEditing) {
		this.editing = collaborativeEditing;
		this.elements = new Map();
		this.cells = new Map();
		this.handlers = this.getHandlers();
		// Nobody else has these yet
		this.newSheets = new Set();
		this.newDrawings = new Set();
	}
	CScriptLocks.prototype.add = function (type, subType, sheetId, info) {
		const key = [type, subType, sheetId, info instanceof Asc.Range ? info.getName() : info].join("|");
		if (info instanceof Asc.Range)
			info = new AscCommonExcel.asc_CCollaborativeRange(info.c1, info.r1, info.c2, info.r2);
		if (!this.elements.has(key))
			this.elements.set(key, this.editing.getLockInfo(type, subType, sheetId, info));
	};
	CScriptLocks.prototype.addObject = function (sheetId, id) {
		this.add(ElemType.Object, null, sheetId, id);
	};
	CScriptLocks.prototype.addSheet = function (sheetId) {
		this.add(ElemType.Sheet, null, sheetId, sheetId);
	};
	CScriptLocks.prototype.addProperties = function (sheetId) {
		this.add(ElemType.Range, SubType.ChangeProperties, sheetId, new Asc.Range(0, 0, 0, 0));
	};
	CScriptLocks.prototype.addRange = function (sheetId, range) {
		if (!range || undefined === range.r1 || this.newSheets.has(sheetId))
			return;
		range = new Asc.Range(range.c1, range.r1, range.c2, range.r2, true);
		// Cells in rows and columns that the script added are not in the workbook of others
		if (this.editing.toSharedRange(sheetId, range))
			return;
		if (!range.isOneCell()) {
			this.add(ElemType.Range, null, sheetId, range);
			return;
		}
		if (!this.cells.has(sheetId))
			this.cells.set(sheetId, new Set());
		this.cells.get(sheetId).add(range.r1 + ":" + range.c1);
	};
	CScriptLocks.prototype.addRanges = function (sheetId, ranges) {
		(ranges || []).forEach(this.addRange.bind(this, sheetId));
	};
	/** The cells in deleted rows and columns are locked with these */
	CScriptLocks.prototype.removeCells = function (sheetId, range) {
		const cells = this.cells.get(sheetId);
		cells && cells.forEach(function (key) {
			const at = key.split(":");
			if (range.contains(+at[1], +at[0]))
				cells.delete(key);
		});
	};
	CScriptLocks.prototype.addRowsOrColumns = function (item, subType) {
		const sheetId = item.SheetId, from = item.Data.from, to = item.Data.to;
		const isRows = SubType.InsertRows === subType || SubType.DeleteRows === subType;
		const isInsert = SubType.InsertRows === subType || SubType.InsertColumns === subType;
		const range = isRows ? new Asc.Range(0, from, AscCommon.gc_nMaxCol0, to) : new Asc.Range(from, 0, to, AscCommon.gc_nMaxRow0);
		const shared = range.clone(true);
		// As by hand: the place of what is added is not moved, what is deleted is
		if (isInsert || !this.editing.toSharedRange(sheetId, shared))
			this.add(ElemType.Range, subType, sheetId, shared);
		if (!isInsert)
			this.removeCells(sheetId, shared);
		this.editing.moveRowsOrColumns(sheetId, subType, range);
	};
	CScriptLocks.prototype.addSheetChange = function (item) {
		const type = item.Type, data = item.Data, sheetId = item.SheetId;
		if (ROWS_AND_COLUMNS.has(type))
			this.addRowsOrColumns(item, ROWS_AND_COLUMNS.get(type));
		else if (WHOLE_SHEET.has(type))
			this.addSheet(sheetId);
		else if (PROPERTIES.has(type))
			this.addProperties(sheetId);
		else if (!FREE.has(type) && !this.addSheetObject(type, data, sheetId))
			this.addPlaces(item);
	};
	/** What has a lock of its own */
	CScriptLocks.prototype.addSheetObject = function (type, data, sheetId) {
		switch (type) {
			case AscCH.historyitem_Worksheet_SetTabColor:
				this.addObject(sheetId, AscCommonExcel.c_oAscLockNameTabColor);
				return true;
			case AscCH.historyitem_Worksheet_ChangeFrozenCell:
				this.addObject(sheetId, AscCommonExcel.c_oAscLockNameFrozenPane);
				return true;
			case AscCH.historyitem_Worksheet_SetFitToPage:
			case AscCH.historyitem_Worksheet_ChangeRowColBreaks:
				this.addObject(sheetId, AscCommonExcel.c_oAscLockLayoutOptions);
				return true;
			case AscCH.historyitem_Worksheet_ChangeLegacyDrawingHFDrawing:
				this.addObject(sheetId, AscCommonExcel.c_oAscHeaderFooterEdit);
				return true;
			case AscCH.historyitem_Worksheet_CFRuleAdd:
			case AscCH.historyitem_Worksheet_CFRuleDelete:
				this.addObject(AscCommonExcel.CConditionalFormattingRule.sStartLockCFId + sheetId, data.id);
				return true;
			case AscCH.historyitem_Worksheet_AddProtectedRange:
			case AscCH.historyitem_Worksheet_DelProtectedRange:
				this.addObject(Asc.CProtectedRange.sStartLock + sheetId, data.id);
				return true;
			case AscCH.historyitem_Worksheet_ChangeUserProtectedRange:
				this.add(ElemType.Object, SubType.UserProtectedRange, sheetId, data.id);
				return true;
		}
		return false;
	};
	/** The cells a change is about, or the settings of the sheet if it is not about cells */
	CScriptLocks.prototype.addPlaces = function (item) {
		const data = item.Data, sheetId = item.SheetId;
		const places = [item.Range];
		if (data)
			places.push(data.range, data.bbox, data.from, data.to);
		if (AscCH.historyitem_Worksheet_MoveRange === item.Type && AscCommonExcel.g_oUndoRedoWorksheet === item.Class) {
			this.addRange(sheetId, data.from);
			this.addRange(data.sheetIdTo || sheetId, data.to);
			return;
		}
		const ranges = places.reduce(function (all, place) {
			return place ? all.concat(place.ranges || place) : all;
		}, []).filter(function (range) {
			return Number.isInteger(range.r1);
		});
		if (ranges.length)
			this.addRanges(sheetId, ranges);
		else
			this.addProperties(sheetId);
	};
	CScriptLocks.prototype.addWorkbookChange = function (item) {
		const data = item.Data;
		switch (item.Type) {
			case AscCH.historyitem_Workbook_SheetAdd:
				this.newSheets.add(data.sheetid);
				this.add(ElemType.Sheet, null, AscCommonExcel.c_oAscLockAddSheet, AscCommonExcel.c_oAscLockAddSheet);
				break;
			case AscCH.historyitem_Workbook_SheetRemove:
				if (!this.newSheets.has(data.sheetId))
					this.addSheet(data.sheetId);
				break;
			case AscCH.historyitem_Workbook_DefinedNamesChange:
				this.addObject(-1, data.from ? AscCommonExcel.getDefNameId(data.from.sheetId, data.from.name) : null);
				break;
			case AscCH.historyitem_Workbook_ChangeColorScheme:
				this.addObject(-1, -1);
				break;
		}
	};
	CScriptLocks.prototype.addComment = function (item) {
		const comment = item.Data && item.Data.to || item.Data;
		if (AscCH.historyitem_Comment_Coords === item.Type || !comment.asc_getId)
			return;
		const sheetId = AscCommonExcel.CCellCommentator.sStartCommentId + (comment.bDocument ? "" : item.SheetId);
		this.addObject(sheetId, (comment.oParent || comment).asc_getId());
	};
	CScriptLocks.prototype.addDrawing = function (item) {
		const change = item.Class, object = change.GetClass();
		if (object instanceof AscCommonExcel.sparklineGroup) {
			const sheetId = object.worksheet ? object.worksheet.getId() : item.SheetId;
			if (!this.newSheets.has(sheetId))
				this.addObject(sheetId, object.Get_Id());
			return;
		}
		const drawing = AscCommon.ScriptLocks.getDrawingOf(object);
		if (!drawing)
			return;
		if (AscDFH.historyitem_AutoShapes_AddToDrawingObjects === change.Type)
			this.newDrawings.add(drawing.Get_Id());
		else
			this.addObject("", drawing.Get_Id());
	};
	CScriptLocks.prototype.addFilter = function (item) {
		// The filter only follows rows and columns, or what was selected
		if (null == item.Type || AscCH.historyitem_AutoFilter_Change === item.Type)
			return;
		if (FILTERING.has(item.Type))
			this.addProperties(item.SheetId);
		else
			this.addPlaces(item);
	};
	CScriptLocks.prototype.addItem = function (item) {
		// As by hand: what moves along with rows, columns or cells is not locked
		if (item.LocalChange || item.IsFollowing || AscCH.historyitem_Unknown === item.Type)
			return;
		if (item.Class instanceof AscDFH.CChangesBase)
			this.addDrawing(item);
		else if (AscCommonExcel.g_oUndoRedoWorkbook === item.Class)
			this.addWorkbookChange(item);
		else if (null != item.SheetId && !this.newSheets.has(item.SheetId))
			(this.handlers.get(item.Class) || this.addPlaces).call(this, item);
	};
	/** What to do with each class of changes. The classes are made anew for every workbook */
	CScriptLocks.prototype.getHandlers = function () {
		const object = function (name) {
			return function (item) {
				this.addObject(item.SheetId, name);
			};
		};
		const sheet = function (item) {
			this.addSheet(item.SheetId);
		};
		const rule = function (prefix) {
			return function (item) {
				this.addObject(prefix + item.SheetId, item.Data.id);
			};
		};
		const proto = CScriptLocks.prototype;
		return new Map([
			[AscCommonExcel.g_oUndoRedoCell, function (item) {
				const data = item.Data;
				this.addRange(item.SheetId, undefined !== data.nRow ? new Asc.Range(data.nCol, data.nRow, data.nCol, data.nRow) : item.Range);
			}],
			[AscCommonExcel.g_oUndoRedoWorksheet, proto.addSheetChange],
			[AscCommonExcel.g_oUndoRedoComment, proto.addComment],
			[AscCommonExcel.g_oUndoRedoAutoFilters, proto.addFilter],
			[AscCommonExcel.g_oUndoRedoLayout, object(AscCommonExcel.c_oAscLockLayoutOptions)],
			[AscCommonExcel.g_oUndoRedoHeaderFooter, object(AscCommonExcel.c_oAscHeaderFooterEdit)],
			[AscCommonExcel.g_oUndoRedoCF, rule(AscCommonExcel.CConditionalFormattingRule.sStartLockCFId)],
			[AscCommonExcel.g_oUndoRedoProtectedRange, rule(Asc.CProtectedRange.sStartLock)],
			[AscCommonExcel.g_oUndoRedoProtectedSheet, sheet],
			[AscCommonExcel.g_oUndoRedoPivotTables, sheet],
			[AscCommonExcel.g_oUndoRedoPivotFields, sheet],
			[AscCommonExcel.g_oUndoRedoPivotFieldItems, sheet],
			[AscCommonExcel.g_oUndoRedoPivotCache, sheet],
			[AscCommonExcel.g_oUndoRedoCacheFields, sheet]
		].filter(function (pair) {
			return !!pair[0];
		}));
	};
	CScriptLocks.prototype.getElements = function () {
		const t = this;
		this.cells.forEach(function (cells, sheetId) {
			joinCells(cells).forEach(function (range) {
				t.add(ElemType.Range, null, sheetId, range);
			});
		});
		this.cells.clear();
		return Array.from(this.elements.values()).filter(function (element) {
			return !("" === element["sheetId"] && t.newDrawings.has(element["rangeOrObjectId"]));
		});
	};

	const CoEditing = AscCommonExcel.CCollaborativeEditing.prototype;

	/** Between the start and the end of a script locks are not asked for: every change is made at once */
	CoEditing.startScript = function () {
		this.isScript = true;
		this.scriptPoint = AscCommon.History.Points[AscCommon.History.Index];
	};
	/** @returns {?object} The step in the history with the changes of the script, if it changed anything */
	CoEditing.endScript = function () {
		const point = this.scriptPoint;
		this.isScript = false;
		this.scriptPoint = null;
		return point;
	};
	/**
	 * Turns a range of the sheet into the same cells without the rows and columns this person has added or deleted since the
	 * last save, which is how others and the server know them
	 * @returns {boolean} true if all of the range was added, so nobody else has it
	 */
	CoEditing.toSharedRange = function (sheetId, range) {
		while (range.c1 <= range.c2 && this.isIntersectionInCols(sheetId, range.c1))
			++range.c1;
		while (range.c2 >= range.c1 && this.isIntersectionInCols(sheetId, range.c2))
			--range.c2;
		while (range.r1 <= range.r2 && this.isIntersectionInRows(sheetId, range.r1))
			++range.r1;
		while (range.r2 >= range.r1 && this.isIntersectionInRows(sheetId, range.r2))
			--range.r2;
		if (range.c1 > range.c2 || range.r1 > range.r2)
			return true;
		range.c1 = this.getLockMeColumn(sheetId, range.c1);
		range.c2 = this.getLockMeColumn(sheetId, range.c2);
		range.r1 = this.getLockMeRow(sheetId, range.r1);
		range.r2 = this.getLockMeRow(sheetId, range.r2);
		return false;
	};
	/** The reverse of toSharedRange, for the lock of another person */
	CoEditing.toOwnRange = function (sheetId, range) {
		const get = function (index, position) {
			const own = index[sheetId] ? index[sheetId].getLockOther(position, LockType.kLockTypeOther) : position;
			return null === own ? position : own;
		};
		return new Asc.Range(get(this.m_oRecalcIndexColumns, range["c1"]), get(this.m_oRecalcIndexRows, range["r1"]),
			get(this.m_oRecalcIndexColumns, range["c2"]), get(this.m_oRecalcIndexRows, range["r2"]));
	};
	CoEditing.moveRowsOrColumns = function (sheetId, subType, range) {
		switch (subType) {
			case SubType.InsertRows:
				this.addRowsRange(sheetId, range.clone(true));
				this.addRows(sheetId, range.r1, range.r2 - range.r1 + 1);
				break;
			case SubType.DeleteRows:
				this.removeRowsRange(sheetId, range.clone(true));
				this.removeRows(sheetId, range.r1, range.r2 - range.r1 + 1);
				break;
			case SubType.InsertColumns:
				this.addColsRange(sheetId, range.clone(true));
				this.addCols(sheetId, range.c1, range.c2 - range.c1 + 1);
				break;
			case SubType.DeleteColumns:
				this.removeColsRange(sheetId, range.clone(true));
				this.removeCols(sheetId, range.c1, range.c2 - range.c1 + 1);
				break;
		}
	};

	/** What the caller of the script is told about locks of others */
	CoEditing.describeLocks = function (locks) {
		const t = this, api = Asc.editor;
		return locks.map(function (lock) {
			const element = lock.Element, info = element["rangeOrObjectId"];
			const id = String(element["sheetId"]);
			const ws = api.wbModel.aWorksheets.find(function (sheet) {
				return id === sheet.getId() || id.endsWith("_" + sheet.getId()) || id.endsWith(sheet.getId()) && id !== sheet.getId();
			});
			const result = {"type": ["", "range", "object", "sheet"][element["type"]] || "", "sheet": ws ? ws.getName() : ""};
			if (ElemType.Range === element["type"] && null === element["subType"]) {
				result["range"] = t.toOwnRange(id, info).getName();
			} else if (ElemType.Object === element["type"]) {
				result["id"] = info;
			}
			result["user"] = AscCommon.ScriptLocks.getUserName(api, lock.UserId);
			return result;
		});
	};
	CoEditing.getLocksOfOthers = function (elements) {
		const t = this;
		const found = new Set();
		elements.forEach(function (element) {
			const lock = t.getLockIntersection(element, LockType.kLockTypeOther, false);
			if (lock)
				found.add(lock);
		});
		return Array.from(found);
	};
	/**
	 * Takes the locks of what the last step in the history changed
	 * @param {function(boolean, object[]=)} callback Called at once if nobody else is in the workbook or someone holds a part of
	 * it, and else when the server has answered. Nothing is sent and nobody can edit until then
	 */
	CoEditing.lockScript = function (point, callback) {
		const t = this;
		const locks = new CScriptLocks(this);
		point.Items.forEach(locks.addItem, locks);
		const elements = locks.getElements();
		const others = this.getLocksOfOthers(elements);
		if (others.length) {
			callback(false, others);
			return;
		}
		const isAlone = false === this.getCollaborativeEditing();
		this.onStartCheckLock();
		elements.forEach(function (element) {
			if (false === t.getLockIntersection(element, LockType.kLockTypeMine, false))
				t.addCheckLock(element);
		});
		if (isAlone || !this.m_arrCheckLocks.length) {
			this.onEndCheckLock();
			callback(true);
			return;
		}
		const api = Asc.editor;
		api.incrementCounterLongAction();
		this.isScriptWaiting = true;
		this.onEndCheckLock(function (isLocked) {
			t.isScriptWaiting = false;
			api.decrementCounterLongAction();
			callback(isLocked, isLocked ? [] : t.getLocksOfOthers(elements));
		});
	};

	/** Undoes what a script changed if another person holds any of it, and then tells what was locked */
	function checkScriptLocks(api, point, callback) {
		const editing = api.collaborativeEditing, history = AscCommon.History;
		// Without the point the script changed nothing, or it was undone already
		if (!point || !api.canEdit() || point !== history.Points[history.Index] || !history.IsEndTransaction()) {
			callback(true);
			return;
		}
		editing.lockScript(point, function (isLocked, others) {
			if (isLocked) {
				callback(true);
				return;
			}
			history.Undo();
			history.Clear_Redo();
			callback(false, AscCommon.ScriptLocks.getRefusal(editing.describeLocks(others)));
		});
	}

	window['AscCommonExcel'].CScriptLocks = CScriptLocks;
	window['AscCommonExcel'].checkScriptLocks = checkScriptLocks;
})(window);
