/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * Conditional formatting rules and data validations in the undo of an own step while others are in the workbook.
 *
 * Both are called rules here. Ranges and formulas of a rule belong together, and inserted or removed cells can divide a rule. So the changes of a step
 * can't be reversed one by one. Instead, the rules as they were before the step get the changes that others made since, as
 * if the step had never been made. What is different in the workbook then is changed, and sent.
 */
(function (window) {
	const sheetType = function (name) {
		return AscCH["historyitem_Worksheet_" + name];
	};

	function isSheetChange(change, names) {
		return AscCommonExcel.g_oUndoRedoWorksheet === change.oClass && names.some(function (name) {
			return sheetType(name) === change.nActionType;
		});
	}
	function isRemovedSheet(change) {
		return AscCommonExcel.g_oUndoRedoWorkbook === change.oClass && AscCH.historyitem_Workbook_SheetRemove === change.nActionType &&
			!change.oData.moveSheet;
	}
	function isRename(change) {
		return isSheetChange(change, ["Rename"]);
	}
	function isFormatChange(change) {
		return AscCommonExcel.g_oUndoRedoCF === change.oClass || isSheetChange(change, ["CFRuleAdd", "CFRuleDelete"]);
	}
	function isValidationChange(change) {
		return isSheetChange(change, ["DataValidationAdd", "DataValidationChange", "DataValidationDelete"]);
	}
	function isRuleChange(change) {
		return isFormatChange(change) || isValidationChange(change);
	}
	/** A defined name that gets another name */
	function isNameChange(change) {
		const data = change.oData;
		return AscCommonExcel.g_oUndoRedoWorkbook === change.oClass && AscCH.historyitem_Workbook_DefinedNamesChange === change.nActionType &&
			!!data.from && !!data.to && data.from.name !== data.to.name;
	}

	const FORMATS = {
		getId   : function (rule) { return rule.id; },
		clone   : cloneRule,
		forEach : function (ws, callback) { ws.forEachConditionalFormattingRules(callback); }
	};
	const VALIDATIONS = {
		getId   : function (rule) { return rule.Id; },
		clone   : function (rule) { return rule.clone(true); },
		forEach : function (ws, callback) { (ws.dataValidations ? ws.dataValidations.elems : []).forEach(callback); }
	};
	/** Rules of a kind that are not in the workbook */
	function Rules(kind) {
		this.kind = kind;
		this.items = [];
	}
	Rules.prototype.forEach = function (ws, callback) {
		this.items.filter(function (item) { return item.ws === ws; }).forEach(function (item) { callback(item.rule); });
	};
	Rules.prototype.get = function (ws, id) {
		const getId = this.kind.getId;
		const found = this.items.find(function (item) { return item.ws === ws && getId(item.rule) === id; });
		return found ? found.rule : null;
	};
	Rules.prototype.add = function (ws, rule) {
		this.items.push({ws : ws, rule : rule});
	};
	Rules.prototype.remove = function (ws, id) {
		const getId = this.kind.getId;
		this.items = this.items.filter(function (item) { return item.ws !== ws || undefined !== id && getId(item.rule) !== id; });
	};
	Rules.prototype.change = function (ws, from, to) {
		this.items.forEach(function (item) {
			if (item.rule === from)
				item.rule = to;
		});
	};
	Rules.prototype.addSheet = function (ws) {
		const t = this;
		this.kind.forEach(ws, function (rule) {
			if (rule.ranges)
				t.add(ws, t.kind.clone(rule));
		});
	};
	Rules.prototype.clone = function () {
		const copy = new Rules(this.kind);
		const kind = this.kind;
		this.items.forEach(function (item) { copy.add(item.ws, kind.clone(item.rule)); });
		return copy;
	};
	function cloneRule(rule) {
		const copy = rule.clone();
		copy.id = rule.id;
		copy.ranges = toRanges(rule.ranges);
		return copy;
	}
	function toRanges(boxes) {
		return boxes.map(function (box) { return new Asc.Range(box.c1, box.r1, box.c2, box.r2); });
	}

	/** Keeps the rules after a step, if the step has to do with them */
	function keep(range, changes) {
		const wb = window["Asc"]["editor"].wbModel;
		const isNeeded = changes.some(function (change) { return !!change && (isRuleChange(change) || isRemovedSheet(change) || isNameChange(change)); }) ||
			(range.Local || []).some(function (item) { return isRuleChange(item.change); });
		if (!isNeeded || !wb)
			return;
		const all = {formats : new Rules(FORMATS), validations : new Rules(VALIDATIONS)};
		wb.forEach(function (ws) { addSheet(all, ws); });
		range.Rules = all;
	}
	function addSheet(all, ws) {
		all.formats.addSheet(ws);
		all.validations.addSheet(ws);
	}

	/** Lets the workbook have the sheets and the names of sheets of another moment. Formulas are read and written with them */
	function withSheets(wb, callback) {
		const sheets = wb.aWorksheets, sheetsById = wb.aWorksheetsById;
		const names = [];
		const keepName = function (ws) { names.push({ws : ws, name : ws.sName}); };
		sheets.forEach(keepName);
		wb.aWorksheets = sheets.slice();
		wb.aWorksheetsById = Object.assign({}, sheetsById);
		try {
			return callback({
				get : function (id) { return wb.getWorksheetById(id); },
				addRemoved : function (id) {
					const ws = wb.getWorksheetById(id) ? null : AscCommon.g_oTableId.Get_ById(id);
					if (ws) {
						keepName(ws);
						wb.aWorksheets.push(ws);
						wb.aWorksheetsById[id] = ws;
					}
					return ws;
				},
				remove : function (ws) {
					wb.aWorksheets = wb.aWorksheets.filter(function (item) { return item !== ws; });
					delete wb.aWorksheetsById[ws.getId()];
				}
			});
		} finally {
			wb.aWorksheets = sheets;
			wb.aWorksheetsById = sheetsById;
			names.reverse().forEach(function (item) { item.ws.sName = item.name; });
		}
	}
	function rename(all, ws, name) {
		if (!ws)
			return;
		const finish = all ? [AscCommonExcel.ConditionalFormattingReferences.prepareRename(ws.workbook, all.formats),
			AscCommonExcel.DataValidationReferences.prepareRename(ws.workbook, all.validations)] : [];
		ws.sName = name;
		finish.forEach(function (action) { action(); });
	}

	/** The change with where it was between the changes of the step, the last one first */
	function getOwnChanges(range, changes) {
		const moving = [];
		const result = [];
		changes.forEach(function (change, index) {
			if (!change)
				return;
			result.push({place : index, change : change});
			if (change.oClass && change.oClass.isMovingType && change.oClass.isMovingType(change.nActionType) || isRemovedSheet(change))
				moving.push(index);
		});
		(range.Local || []).forEach(function (item) {
			if (!isRuleChange(item.change))
				return;
			let place = item.index - 0.5;
			if (undefined !== item.moves)
				place = item.moves < moving.length ? moving[item.moves] + 0.5 : changes.length;
			result.push({place : place, change : item.change});
		});
		return result.map(function (item, index) { return {place : item.place, index : index, change : item.change}; }).sort(function (a, b) {
			return b.place - a.place || b.index - a.index;
		}).map(function (item) { return item.change; });
	}

	function reverseValidationChange(validations, ws, change) {
		const data = change.oData;
		validations.remove(ws, data.id);
		if (isSheetChange(change, ["DataValidationAdd"]) || !data.from || !data.from.ranges)
			return;
		const former = data.from.clone(true);
		former.Id = data.id;
		validations.add(ws, former);
	}
	function reverseFormatChange(rules, ws, change) {
		const data = change.oData, type = change.nActionType;
		if (isSheetChange(change, ["CFRuleAdd"])) {
			rules.remove(ws, data.id);
			return;
		}
		if (isSheetChange(change, ["CFRuleDelete"])) {
			if (data.from && data.from.ranges) {
				const removed = cloneRule(data.from);
				removed.id = data.id;
				rules.remove(ws, data.id);
				rules.add(ws, removed);
			}
			return;
		}
		const rule = rules.get(ws, data.id);
		if (!rule)
			return;
		if (AscCH.historyitem_CFRule_SetRanges === type)
			rule.ranges = toRanges(data.from || []);
		else if (AscCH.historyitem_CFRule_SetRuleElements === type)
			rule.aRuleElements = (data.from || []).map(function (element) { return element && element.clone(); });
		else if (AscCH.historyitem_CFRule_SetPriority === type)
			rule.priority = data.from;
	}
	function reverse(all, sheets, change) {
		const data = change.oData;
		if (isRemovedSheet(change)) {
			const removed = sheets.addRemoved(data.sheetId);
			if (removed)
				addSheet(all, removed);
			return;
		}
		if (isNameChange(change)) {
			AscCommonExcel.DataValidationReferences.renameName(window["Asc"]["editor"].wbModel, data.to, data.from, all.validations);
			return;
		}
		const ws = sheets.get(change.nSheetId);
		if (!ws)
			return;
		if (isRename(change))
			rename(all, ws, data.from);
		else if (isFormatChange(change))
			reverseFormatChange(all.formats, ws, change);
		else if (isValidationChange(change))
			reverseValidationChange(all.validations, ws, change);
	}

	/** Inserted or removed cells of a change: {range, offset}, or null */
	function getShift(change) {
		const data = change.oData;
		const isRows = isSheetChange(change, ["AddRows", "RemoveRows"]);
		if (isRows || isSheetChange(change, ["AddCols", "RemoveCols"])) {
			const count = (data.to - data.from + 1) * (isSheetChange(change, ["AddRows", "AddCols"]) ? 1 : -1);
			return isRows ?
				{range : new Asc.Range(0, data.from, AscCommon.gc_nMaxCol0, data.to), offset : new AscCommon.CellBase(count, 0)} :
				{range : new Asc.Range(data.from, 0, data.to, AscCommon.gc_nMaxRow0), offset : new AscCommon.CellBase(0, count)};
		}
		const isTop = isSheetChange(change, ["ShiftCellsTop"]), isBottom = isSheetChange(change, ["ShiftCellsBottom"]);
		const isLeft = isSheetChange(change, ["ShiftCellsLeft"]), isRight = isSheetChange(change, ["ShiftCellsRight"]);
		if (!isTop && !isBottom && !isLeft && !isRight)
			return null;
		const height = data.r2 - data.r1 + 1, width = data.c2 - data.c1 + 1;
		return {
			range  : new Asc.Range(data.c1, data.r1, data.c2, data.r2),
			offset : new AscCommon.CellBase(isTop ? -height : isBottom ? height : 0, isLeft ? -width : isRight ? width : 0)
		};
	}
	function shiftFormats(rules, ws, range, offset) {
		const finish = AscCommonExcel.ConditionalFormattingReferences.prepareShift(ws, range, offset, rules);
		const isRemoved = offset.row < 0 || offset.col < 0;
		rules.forEach(ws, function (rule) {
			if (isRemoved && rule.containsIntoRange(range))
				rules.remove(ws, rule.id);
			else
				rule.setOffset(offset, range, ws, false);
		});
		finish();
	}
	/** Makes a change of another person to the rules */
	function apply(all, sheets, change) {
		const removed = isRemovedSheet(change) ? sheets.get(change.oData.sheetId) : null;
		if (removed) {
			AscCommonExcel.ConditionalFormattingReferences.removeSheet(removed, all.formats);
			AscCommonExcel.DataValidationReferences.removeSheet(removed, all.validations);
			all.formats.remove(removed);
			all.validations.remove(removed);
			sheets.remove(removed);
			return;
		}
		if (isNameChange(change)) {
			AscCommonExcel.DataValidationReferences.renameName(window["Asc"]["editor"].wbModel, change.oData.from, change.oData.to, all.validations);
			return;
		}
		const ws = sheets.get(change.nSheetId);
		const moved = ws ? getShift(change) : null;
		if (moved) {
			shiftFormats(all.formats, ws, moved.range, moved.offset);
			AscCommonExcel.DataValidationReferences.shift(ws, moved.range, moved.offset, all.validations);
		} else if (ws && isSheetChange(change, ["MoveRange"]) && !change.oData.copyRange) {
			const boxes = toRanges([change.oData.from, change.oData.to]);
			AscCommonExcel.DataValidationReferences.move(ws, boxes[0], boxes[1], sheets.get(change.oData.sheetIdTo) || ws, false, all.validations);
		} else if (ws && isRename(change)) {
			rename(all, ws, change.oData.to);
		}
	}

	/**
	 * The rules as they have to be after the undo of a step
	 * @param range {{Rules, Local}} the step
	 * @param own {[]} its changes
	 * @param others {[]} the changes of others since then, as if the step had never been made
	 * @returns {{formats : Rules, validations : Rules, known : Object, changed : Object} | null}
	 */
	function getRestored(range, own, others) {
		if (!range.Rules)
			return null;
		const wb = window["Asc"]["editor"].wbModel;
		const all = {formats : range.Rules.formats.clone(), validations : range.Rules.validations.clone()};
		const known = {}, changed = {};
		const addKnown = function () {
			[all.formats, all.validations].forEach(function (rules) {
				rules.items.forEach(function (item) { known[getKey(item.ws, rules.kind.getId(item.rule))] = true; });
			});
		};
		// What others changed in a rule stays
		others.forEach(function (change) {
			if (isRuleChange(change))
				changed[change.nSheetId + " " + AscCommonExcel.ConditionalFormattingReferences.getFirstId(change.oData.id)] = true;
		});
		withSheets(wb, function (sheets) {
			others.slice().reverse().forEach(function (change) {
				if (isRemovedSheet(change))
					sheets.addRemoved(change.oData.sheetId);
				else if (isRename(change))
					rename(null, sheets.get(change.nSheetId), change.oData.from);
			});
			addKnown();
			getOwnChanges(range, own).forEach(function (change) { reverse(all, sheets, change); });
			addKnown();
			others.forEach(function (change) { apply(all, sheets, change); });
		});
		return {formats : all.formats, validations : all.validations, known : known, changed : changed};
	}
	function getKey(ws, id) {
		return ws.getId() + " " + AscCommonExcel.ConditionalFormattingReferences.getFirstId(id);
	}

	function toBoxes(ranges) {
		return ranges.map(function (range) { return new AscCommonExcel.UndoRedoData_BBox(range); });
	}
	function getPlaces(ranges) {
		return ranges.map(function (range) { return [range.r1, range.c1, range.r2, range.c2].join(); }).sort().join(" ");
	}
	function isSameElements(one, two) {
		return one.length === two.length && one.every(function (element, index) {
			const other = two[index];
			return element === other || !!element && !!other && element.isEqual(other);
		});
	}
	/** Whether the undo has to do with a rule: it was there around the step, and others didn't change it themselves */
	function isManaged(restored, ws, id) {
		const key = getKey(ws, id);
		return !!restored.known[key] && !restored.changed[key];
	}
	function getValidationChanges(wb, restored) {
		const result = [];
		const add = function (ws, name, from, to) {
			result.push(new AscCommonExcel.UndoRedoItemSerializable(AscCommonExcel.g_oUndoRedoWorksheet, sheetType(name), ws.getId(), null,
				new AscCommonExcel.UndoRedoData_DataValidation((to || from).Id, from, to), false));
		};
		wb.forEach(function (ws) {
			VALIDATIONS.forEach(ws, function (validation) {
				if (isManaged(restored, ws, validation.Id) && !restored.validations.get(ws, validation.Id))
					add(ws, "DataValidationDelete", validation.clone(true), null);
			});
			restored.validations.forEach(ws, function (validation) {
				if (!isManaged(restored, ws, validation.Id))
					return;
				const found = ws.getDataValidationById(validation.Id);
				if (!found)
					add(ws, "DataValidationAdd", null, validation.clone(true));
				else if (!found.data.isEqual(validation) || getPlaces(found.data.ranges) !== getPlaces(validation.ranges))
					add(ws, "DataValidationChange", found.data.clone(true), validation.clone(true));
			});
		});
		return result;
	}
	function getFormatChanges(wb, restored) {
		const result = [];
		const add = function (ws, rule, oClass, type, from, to) {
			result.push(new AscCommonExcel.UndoRedoItemSerializable(oClass, type, ws.getId(), rule.getUnionRange(),
				new AscCommonExcel.UndoRedoData_CF(rule.id, from, to), false));
		};
		wb.forEach(function (ws) {
			ws.forEachConditionalFormattingRules(function (rule) {
				if (isManaged(restored, ws, rule.id) && !restored.formats.get(ws, rule.id))
					add(ws, rule, AscCommonExcel.g_oUndoRedoWorksheet, sheetType("CFRuleDelete"), cloneRule(rule), null);
			});
			restored.formats.forEach(ws, function (rule) {
				if (!isManaged(restored, ws, rule.id))
					return;
				const current = ws.getCFRuleById(rule.id);
				if (!current) {
					add(ws, rule, AscCommonExcel.g_oUndoRedoWorksheet, sheetType("CFRuleAdd"), null, cloneRule(rule));
					return;
				}
				const addProperty = function (type, from, to) { add(ws, rule, AscCommonExcel.g_oUndoRedoCF, type, from, to); };
				if (getPlaces(current.ranges) !== getPlaces(rule.ranges))
					addProperty(AscCH.historyitem_CFRule_SetRanges, toBoxes(current.ranges), toBoxes(rule.ranges));
				if (!isSameElements(current.aRuleElements, rule.aRuleElements))
					addProperty(AscCH.historyitem_CFRule_SetRuleElements, current.aRuleElements, rule.aRuleElements);
				if (current.priority !== rule.priority)
					addProperty(AscCH.historyitem_CFRule_SetPriority, current.priority, rule.priority);
			});
		});
		return result;
	}
	/** The changes that make the rules of the workbook what they have to be */
	function getChanges(wb, restored) {
		return getFormatChanges(wb, restored).concat(getValidationChanges(wb, restored));
	}
	/** What a change is about now, before the change */
	function keepFormer(change) {
		const data = change.oData;
		const ws = isRuleChange(change) ? window["Asc"]["editor"].wbModel.getWorksheetById(change.nSheetId) : null;
		if (ws && isValidationChange(change)) {
			const current = ws.getDataValidationById(data.id);
			data.from = current ? current.data : null;
			return;
		}
		const rule = ws ? ws.getCFRuleById(data.id) : null;
		if (!rule || isSheetChange(change, ["CFRuleAdd"]))
			return;
		if (isSheetChange(change, ["CFRuleDelete"]))
			data.from = cloneRule(rule);
		else if (AscCH.historyitem_CFRule_SetRanges === change.nActionType)
			data.from = toBoxes(rule.ranges);
		else if (AscCH.historyitem_CFRule_SetRuleElements === change.nActionType)
			data.from = rule.aRuleElements;
	}

	window['AscCommonExcel'] = window['AscCommonExcel'] || {};
	window['AscCommonExcel'].CollaborativeUndoRules = {
		isRuleChange : isRuleChange,
		keep         : keep,
		keepFormer   : keepFormer,
		getRestored  : getRestored,
		getChanges   : getChanges
	};
})(window);
