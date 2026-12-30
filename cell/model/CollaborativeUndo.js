/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * Undo of an own step while others are in the workbook.
 * The step was sent, and others may have changed the workbook since. So the undo is a list of new changes, which are sent too:
 * - the reverse of each change of the step, moved to where its cells are after the changes of the others
 * - what the reverse changes don't bring back: formulas, names, merged cells, rules, ... that the step changed because of
 *   where they were. Every editor makes those changes itself, so they are only in the own history, as local changes
 * A step that can't be undone without touching what others did stays as it is.
 *
 * Redo is the undo of an undo: each undo is kept in history.Undone until the person does something else.
 */
(function (window) {
	const CoHistory = AscCommon.CCollaborativeHistory.prototype;
	const Rules = AscCommonExcel.CollaborativeUndoRules;
	const sheetType = function (name) {
		return AscCH["historyitem_Worksheet_" + name];
	};

	// A copy in which positions and formulas can be changed. Everything else is shared with the original
	function cloneValue(value, depth) {
		if (Array.isArray(value))
			return value.map(function (item) { return cloneValue(item, depth); });
		if (!value || "object" !== typeof value)
			return value;
		if (undefined !== value.r1 || undefined !== value.formula || value instanceof AscCommonExcel.UndoRedoData_DefinedNames ||
			value instanceof AscCommonExcel.UndoRedoData_FromToRowCol) {
			return Object.assign(Object.create(Object.getPrototypeOf(value)), value);
		}
		if (depth > 0 && (value.value || value.ranges || value.sqref)) {
			const copy = Object.assign(Object.create(Object.getPrototypeOf(value)), value);
			copy.value = cloneValue(value.value, depth - 1);
			if (undefined === copy.value)
				delete copy.value;
			["ranges", "sqref"].forEach(function (name) {
				if (value[name])
					copy[name] = cloneValue(value[name], 0);
			});
			return copy;
		}
		return value;
	}
	function cloneData(data) {
		if (!data || "object" !== typeof data)
			return data;
		const copy = Object.assign(Object.create(Object.getPrototypeOf(data)), data);
		["from", "to", "bbox", "places", "oOldVal", "oNewVal", "activeCells", "moveFrom", "moveTo"].forEach(function (name) {
			if (copy[name])
				copy[name] = cloneValue(copy[name], 1);
		});
		return copy;
	}
	function cloneChange(change) {
		const copy = change.Copy();
		copy.oData = cloneData(change.oData);
		copy.oRange = change.oRange ? change.oRange.clone() : change.oRange;
		return copy;
	}

	function isSheetChange(change) {
		return AscCommonExcel.g_oUndoRedoWorksheet === change.oClass;
	}
	function isCellChange(change) {
		return AscCommonExcel.g_oUndoRedoCell === change.oClass && AscCH.historyitem_Unknown !== change.nActionType;
	}
	function isRemoveCell(change) {
		return isSheetChange(change) && sheetType("RemoveCell") === change.nActionType;
	}
	/** Whether other changes have another place after this one */
	function isMoving(change) {
		if (isSheetChange(change))
			return change.oClass.isMovingType(change.nActionType);
		return AscCommonExcel.g_oUndoRedoWorkbook === change.oClass && AscCH.historyitem_Workbook_SheetRemove === change.nActionType &&
			!change.oData.moveSheet;
	}
	/** Whether formulas have other references after this change */
	function isChangingReferences(change) {
		return isMoving(change) || isSheetChange(change) && sheetType("Rename") === change.nActionType ||
			AscCommonExcel.g_oUndoRedoAutoFilters === change.oClass && AscCH.historyitem_AutoFilter_ChangeTableName === change.nActionType;
	}
	function hasFormula(change) {
		const get = change.oClass && change.oClass.forwardTransformationGet;
		const res = get && change.oClass.forwardTransformationGet(change.nActionType, change.oData, change.nSheetId);
		return !!res && !!res.formula;
	}
	/** What was selected, and tables and filters that others move themselves because of their rows and columns */
	function isWithoutEffect(change) {
		if (AscCommonExcel.g_oUndoRedoAutoFilters === change.oClass)
			return null == change.nActionType || AscCH.historyitem_AutoFilter_Change === change.nActionType && !change.oData.displayName;
		return AscCommonExcel.g_oUndoRedoCell === change.oClass && AscCH.historyitem_Unknown === change.nActionType;
	}
	function isValueType(type) {
		return AscCH.historyitem_Cell_ChangeValue === type || AscCH.historyitem_Cell_ChangeArrayValueFormat === type;
	}

	function isValidationChange(change) {
		return isSheetChange(change) && (sheetType("DataValidationAdd") === change.nActionType ||
			sheetType("DataValidationChange") === change.nActionType || sheetType("DataValidationDelete") === change.nActionType);
	}

	/** What has a rule with ranges, which is the one in the sheet */
	function isRuleChange(change) {
		return isValidationChange(change) || isSheetChange(change) && ["CFRuleAdd", "AddProtectedRange"].some(function (name) {
			return sheetType(name) === change.nActionType;
		});
	}

	function isSameName(one, two) {
		return !!one && !!two && one.name && two.name && one.name.toLowerCase() === two.name.toLowerCase() && one.sheetId == two.sheetId;
	}
	function isBox(value) {
		return !!value && null != value.r1;
	}
	function isCrossing(one, two) {
		return isBox(one) && isBox(two) && one.r1 <= two.r2 && two.r1 <= one.r2 && one.c1 <= two.c2 && two.c1 <= one.c2;
	}
	function isSameFilter(own, other) {
		const former = own.tablePart;
		if (other.displayName || own.displayName)
			return other.displayName === own.displayName;
		const place = other.activeCells || other.moveFrom;
		return !former || !isBox(place) || isCrossing(former.Ref, place);
	}
	/** Whether there is a sheet of another person with the name that a sheet would get back */
	function isTakingSheetName(own, other) {
		if (!isSheetChange(own) || sheetType("Rename") !== own.nActionType)
			return false;
		const isRename = isSheetChange(other) && sheetType("Rename") === other.nActionType;
		const isAdd = AscCommonExcel.g_oUndoRedoWorkbook === other.oClass && AscCH.historyitem_Workbook_SheetAdd === other.nActionType;
		const name = isRename ? other.oData.to : isAdd ? other.oData.name : null;
		return !!name && name.toLowerCase() === own.oData.to.toLowerCase();
	}
	/**
	 * Whether both change the same thing: undoing the first one would also undo the second one.
	 * Both have the positions of the same moment
	 */
	function isConflict(own, other) {
		if (isTakingSheetName(own, other))
			return true;
		if (own.nSheetId != other.nSheetId)
			return false;
		const data = own.oData, otherData = other.oData;
		if (isCellChange(own) || isRemoveCell(own))
			return isCellConflict(own, other);
		if (own.oClass !== other.oClass || !data || !otherData)
			return false;
		if (AscCommonExcel.g_oUndoRedoAutoFilters === own.oClass)
			return isSameFilter(data, otherData);
		if (undefined !== data.id && undefined !== otherData.id)
			return data.id === otherData.id;
		return own.nActionType === other.nActionType && !isMoving(own) && isSameTypeConflict(own, data, otherData);
	}
	function isCellConflict(own, other) {
		if (!isCellChange(other) && !isRemoveCell(other) || own.oData.nRow !== other.oData.nRow || own.oData.nCol !== other.oData.nCol)
			return false;
		return isRemoveCell(own) || isRemoveCell(other) || own.nActionType === other.nActionType ||
			isValueType(own.nActionType) && isValueType(other.nActionType) ||
			AscCH.historyitem_Cell_SetStyle === own.nActionType && !isValueType(other.nActionType);
	}
	function isAnyPair(check, data, otherData) {
		return [data.from, data.to].some(function (one) {
			return [otherData.from, otherData.to].some(function (two) { return check(one, two); });
		});
	}
	function isSameTypeConflict(own, data, otherData) {
		const isOneOf = function (names) {
			return isSheetChange(own) && names.some(function (name) { return sheetType(name) === own.nActionType; });
		};
		if (isOneOf(["ChangeMerge", "ChangeHyperlink"]))
			return isAnyPair(isCrossing, data, otherData);
		if (AscCommonExcel.g_oUndoRedoWorkbook === own.oClass && AscCH.historyitem_Workbook_DefinedNamesChange === own.nActionType)
			return isAnyPair(isSameName, data, otherData);
		if (undefined !== data.index)
			return data.index === otherData.index;
		if (isOneOf(["RowHide"]))
			return data.from <= otherData.to && otherData.from <= data.to;
		if (undefined !== data.name || undefined !== data.pivot)
			return data.name === otherData.name && data.pivot === otherData.pivot;
		if (isOneOf(["AddCellWatch", "DelCellWatch", "ChangeUserProtectedRange", "ChangeRowColBreaks", "SetTopLeftCell"]))
			return false;
		return undefined !== data.from || undefined !== data.to;
	}

	/**
	 * Moves a change past another one
	 * @returns {boolean} false when that is impossible
	 */
	function pass(change, other, isBefore) {
		if (change.oRange && isMoving(other) && isSheetChange(other) && change.isOnSheet(other.nSheetId)) {
			const range = change.oRange;
			if (other.oClass.CommuteRelatedRange2(range.r1, range.c1, range.r2, range.c2, other)) {
				const place = other.oClass.tmpRange;
				change.oRange = new Asc.Range(place.c1, place.r1, place.c2, place.r2);
			}
		}
		if (change.CommuteRelated && false === change.CommuteRelated(change, other, isBefore))
			return false;
		return !isMoving(other) || !isSheetChange(other) || !change.isOnSheet(other.nSheetId) || passArrays(change, other);
	}
	/** The ranges of array formulas */
	function passArrays(change, other) {
		if (!isRemoveCell(change) && !isCellChange(change))
			return true;
		return [change.oData.oOldVal, change.oData.oNewVal].every(function (former) {
			const value = former && former.value && undefined !== former.value.formula ? former.value : former;
			if (!value || !value.formulaRef)
				return true;
			value.formulaRef = value.formulaRef.clone();
			return other.oClass.CommuteRelatedRange(value.formulaRef, other);
		});
	}

	/** Changes the references in the formulas of the changes to what they are after the others */
	function moveFormulas(changes, others) {
		const api = window["Asc"]["editor"];
		const param = api.collaborativeEditing.oRedoObjectParam;
		changes = changes.filter(hasFormula);
		if (!changes.length || !others.length || !param || !param.snapshot)
			return;
		AscCommon.History.TurnOff();
		api.wbModel._forwardTransformationGetTransform(param.snapshot, others, changes).modify.forEach(function (item) {
			const change = item.elem;
			change.oClass.forwardTransformationSet(change.nActionType, change.oData, change.nSheetId, item);
		});
		AscCommon.History.TurnOn();
	}

	/**
	 * The changes of others since the own step. Those that get another place are copied first
	 * @param {[]} changes of everybody
	 * @param {number} position the first one after the step
	 * @param {[]} [before] those of them that have the places of an earlier moment
	 */
	function Others(changes, position, before) {
		this.changes = changes;
		this.gone = [];
		this.list = (before || []).map(function (change) { return {index : -1, change : change, isCopy : false}; });
		for (let index = position; index < changes.length; ++index) {
			if (changes[index] && !changes[index].IsReverted() && !isWithoutEffect(changes[index]))
				this.list.push({index : index, change : changes[index], isCopy : false});
		}
		this.updateMoving();
	}
	Others.prototype.updateMoving = function () {
		this.changingReferences = this.list.filter(function (item) { return isChangingReferences(item.change); }).map(function (item) { return cloneChange(item.change); });
	};
	/**
	 * Whether another person's change of a validation only follows rows and columns of theirs.
	 * The editors don't do that themselves, unlike with everything else that has a place
	 */
	Others.prototype.isFollowing = function (own, other) {
		return isValidationChange(own) && isValidationChange(other) && own.oData.from && other.oData.to && other.oData.id === own.oData.id &&
			own.oData.from.isEqual(other.oData.to) && this.hasMoving(own.nSheetId);
	};
	Others.prototype.hasMoving = function (sheetId) {
		return this.list.some(function (item) { return isMoving(item.change) && item.change.nSheetId == sheetId; });
	};
	/** Moves a change past all others, and then them past the change */
	Others.prototype.swap = function (own) {
		const isMovingOwn = isMoving(own);
		for (let index = 0; index < this.list.length; ++index) {
			const item = this.list[index];
			if (isConflict(own, item.change) && !this.isFollowing(own, item.change))
				return false;
			const isMovingOther = isMoving(item.change);
			const before = isMovingOwn ? cloneChange(own) : null;
			if (isMovingOther && !pass(own, item.change))
				return false;
			if (isMovingOwn) {
				if (!item.isCopy && item.change.IsSpreadsheetChange && item.change.oClass && !item.change.oClass.WriteToBinary) {
					item.change = cloneChange(item.change);
					item.isCopy = true;
				}
				if (!pass(item.change, before, true)) {
					// a validation that followed their rows and columns goes with the cells of the own change
					if (!isValidationChange(item.change) || !this.hasMoving(item.change.nSheetId))
						return false;
					item.isGone = true;
				}
			}
		}
		this.gone = this.gone.concat(this.list.filter(function (item) { return item.isGone; }));
		this.list = this.list.filter(function (item) { return !item.isGone; });
		if (isMovingOwn)
			this.updateMoving();
		return true;
	};
	/** The changes of the same list. They are copies, as they get other positions, but the step may still be refused */
	Others.prototype.getRelated = function (own) {
		return this.list.filter(function (item) { return own.IsRelated(item.change); }).map(function (item) {
			if (!item.isCopy) {
				item.change = cloneChange(item.change);
				item.isCopy = true;
			}
			return item.change;
		});
	};
	Others.prototype.getChanges = function () {
		return this.list.map(function (item) { return item.change; });
	};
	Others.prototype.save = function () {
		this.list.forEach(function (item) {
			if (item.isCopy && item.index >= 0)
				this.changes[item.index] = item.change;
		}, this);
		this.gone.forEach(function (item) {
			if (item.index >= 0)
				this.changes[item.index] = null;
		}, this);
	};

	/** The parts of a drawing, as the drawings of a group or the series of a chart */
	function isDrawingList(change) {
		return change.oClass instanceof AscDFH.CChangesDrawingsContent;
	}
	function reverseContentChange(history, change, others, result) {
		const simple = change.Copy().ConvertToSimpleChanges();
		for (let index = simple.length - 1; index >= 0; --index) {
			const related = others.getRelated(simple[index]);
			if (related.length && !history.CommuteContentChange(simple[index], 0, related))
				continue;
			if (related.length && isDrawingList(simple[index])) {
				// they don't know the array of positions
				const own = simple[index].oClass;
				own.Pos = own.PosArray[0];
				own.PosArray = [];
				own.UseArray = false;
			}
			const reverse = simple[index].CreateReverseChange();
			if (undefined === reverse)
				return false;
			if (reverse)
				result.push(reverse);
		}
		return true;
	}

	/** A sheet that is removed and added again only moves: nothing that is about it changes */
	function markMovedSheets(changes) {
		const isWorkbookChange = function (change, type) {
			return AscCommonExcel.g_oUndoRedoWorkbook === change.oClass && type === change.nActionType;
		};
		changes.forEach(function (change, index) {
			if (!isWorkbookChange(change, AscCH.historyitem_Workbook_SheetRemove))
				return;
			change.oData.moveSheet = changes.slice(index + 1).some(function (next) {
				return isWorkbookChange(next, AscCH.historyitem_Workbook_SheetAdd) && next.oData.opt_sheetidToAdd === change.oData.sheetId;
			}) || undefined;
		});
	}
	/** What has the places from before the rows and columns of its step, though it's after them in the list */
	function isLate(change) {
		return isValidationChange(change) || change.oClass instanceof AscDFH.CChangesSparklinesChangeData ||
			AscCommonExcel.g_oUndoRedoAutoFilters === change.oClass && AscCH.historyitem_AutoFilter_Change === change.nActionType;
	}
	/** @returns {{changes : [], others : Others} | null} null when the step can't be undone */
	function reverseStep(history, range) {
		const end = range.Position + range.Length;
		const others = new Others(history.Changes, range.Next || end, range.Before);
		const result = [];
		const late = [];
		let moved = [];
		const flush = function () {
			moveFormulas(moved, others.changingReferences);
			moved = [];
		};
		const own = history.Changes.slice(range.Position, end);
		const isMovingCells = function (late) {
			return own.some(function (change) { return change && isSheetChange(change) && late.isOnSheet(change.nSheetId) && isMoving(change); });
		};
		for (let index = end - 1; index >= range.Position; --index) {
			const change = history.Changes[index];
			if (!change)
				continue;
			if (isLate(change) && isMovingCells(change)) {
				const reverse = cloneChange(change).CreateReverseChange();
				if (undefined === reverse)
					return null;
				if (reverse)
					late.push(reverse);
				continue;
			}
			if (change.IsContentChange() || isDrawingList(change)) {
				if (!reverseContentChange(history, change, others, result))
					return null;
			} else {
				const reverse = cloneChange(change).CreateReverseChange();
				if (undefined === reverse)
					return null;
				if (reverse)
					result.push(reverse);
			}
		}
		markMovedSheets(result);
		for (let index = 0; index < result.length; ++index) {
			if (isMoving(result[index]))
				flush();
			else
				moved.push(result[index]);
			if (!others.swap(result[index]))
				return null;
		}
		flush();
		if (!late.every(function (own) { return others.swap(own); }))
			return null;
		late.forEach(function (own) { result.push(own); });
		return {changes : result, others : others};
	}

	/** The undone steps, the last one is the first to redo: {Position, Length, Local, Snapshot, Next, Before} */
	function getUndone(history) {
		if (!history.Undone)
			history.Undone = [];
		return history.Undone;
	}
	function getLast(array) {
		return array.length ? array[array.length - 1] : null;
	}
	/** The changes of others since the last undo, for a redo after the one of the step that is now undone */
	function keepOthers(history) {
		const last = getLast(getUndone(history));
		if (last) {
			last.Before = new Others(history.Changes, last.Next, last.Before).getChanges();
			last.Next = history.Changes.length;
		}
	}

	CoHistory.GetReverseOwnChanges = function () {
		this.OwnRestore = null;
		this.OwnRules = null;
		const range = getLast(this.IsRedoingOwn ? getUndone(this) : this.OwnRanges);
		if (!range)
			return [];
		const reversed = reverseStep(this, range);
		if (!reversed) {
			window["Asc"]["editor"].sendEvent("asc_onError", Asc.c_oAscError.ID.CannotUndoChangedByOthers, Asc.c_oAscError.Level.NoCritical);
			return [];
		}
		this.OwnRestore = getRestoring(this, range, reversed.others).concat(getSheetFormulas(reversed));
		this.OwnRules = Rules.getRestored(range, this.Changes.slice(range.Position, range.Position + range.Length), reversed.others.getChanges());
		if (this.IsRedoingOwn) {
			this.Undone.pop();
			const next = getLast(this.Undone);
			if (next)
				next.Before = (next.Before || []).concat(reversed.others.getChanges());
			return reversed.changes;
		}
		keepOthers(this);
		for (let index = 0; index < range.Length; ++index) {
			if (this.Changes[range.Position + index])
				this.Changes[range.Position + index].SetReverted(true);
		}
		reversed.others.save();
		this.OwnRanges.length = this.OwnRanges.length - 1;
		return reversed.changes;
	};

	/** Removed cells come back with the formulas they had when they were removed, the former ones are restored after that */
	function setRestoredFormulas(changes, range, restored) {
		const formulas = {};
		restored.forEach(function (change) {
			if (isCellChange(change))
				formulas[[change.nSheetId, change.oData.nRow, change.oData.nCol].join()] = change.oData.oNewVal.formula;
		});
		for (let index = range.Position; index < range.Position + range.Length; ++index) {
			const data = changes[index].oData;
			const formula = isRemoveCell(changes[index]) ? formulas[[changes[index].nSheetId, data.nRow, data.nCol].join()] : null;
			if (formula && data.oNewVal && data.oNewVal.value) {
				changes[index] = cloneChange(changes[index]);
				changes[index].oData.oNewVal.value.formula = formula;
			}
		}
	}

	// The ranges are made after the changes, with what else belongs to them
	CoHistory.AddReverseRange = function () {};
	const undoOwnPoint = CoHistory.UndoOwnPoint;
	CoHistory.UndoOwnPoint = function () {
		const count = this.Changes.length;
		const undone = getUndone(this).slice();
		this.OwnLoaded = null;
		const changes = undoOwnPoint.apply(this, arguments);
		this.OwnRestore = null;
		if (!this.OwnLoaded)
			return changes;
		const range = {
			Position : count,
			Length   : this.Changes.length - count - this.OwnLoaded.restored.length,
			Local    : this.OwnLoaded.local
		};
		setRestoredFormulas(this.Changes, range, this.OwnLoaded.restored);
		Rules.keep(range, this.Changes.slice(count, count + range.Length));
		const wb = window["Asc"]["editor"].wbModel;
		wb.snapshot = wb._getSnapshot();
		if (this.IsRedoingOwn) {
			this.OwnRanges.push(range);
			const next = getLast(this.Undone);
			if (next)
				next.Next = this.Changes.length;
		} else {
			// Neither the step nor its undo is there for the undo of earlier steps
			for (let index = count; index < this.Changes.length; ++index)
				this.Changes[index].SetReverted(true);
			this.Undone = undone;
			const last = getLast(undone);
			if (last)
				last.Next = this.Changes.length;
			this.Undone.push(range);
		}
		range.Next = this.Changes.length;
		range.Snapshot = wb.snapshot;
		return changes;
	};
	const addOwnChanges = CoHistory.AddOwnChanges;
	CoHistory.AddOwnChanges = function (ownChanges) {
		if (ownChanges && ownChanges.length)
			this.Undone = [];
		// a rule that is in the sheet changes with it
		(ownChanges || []).forEach(function (change, index) {
			if (isRuleChange(change))
				ownChanges[index] = cloneChange(change);
		});
		const count = this.OwnRanges.length;
		addOwnChanges.apply(this, arguments);
		if (this.OwnRanges.length > count)
			Rules.keep(getLast(this.OwnRanges), ownChanges);
	};

	// What only the local changes know

	function newChange(change, type, data) {
		return new AscCommonExcel.UndoRedoItemSerializable(change.oClass, type, change.nSheetId, change.oRange && change.oRange.clone(), data, false);
	}
	/** Makes from a local change the change that brings back what was there before it */
	function restoreLocal(change) {
		const copy = cloneChange(change);
		const type = change.nActionType;
		const data = copy.oData;
		if (AscCommonExcel.g_oUndoRedoCell === change.oClass && (AscCH.historyitem_Cell_ChangeValueUndo === type || AscCH.historyitem_Cell_ChangeValue === type))
			return newChange(copy, AscCH.historyitem_Cell_ChangeValue, data.CreateReverseChangeSpreadsheet());
		if (AscCommonExcel.g_oUndoRedoWorkbook === change.oClass && AscCH.historyitem_Workbook_DefinedNamesChangeUndo === type)
			return newChange(copy, AscCH.historyitem_Workbook_DefinedNamesChange, data.CreateReverseChangeSpreadsheet());
		if (AscCommonExcel.g_oUndoRedoAutoFilters === change.oClass || AscCommonExcel.g_oUndoRedoCell === change.oClass ||
			AscCommonExcel.g_oUndoRedoSharedFormula === change.oClass || !copy.CreateReverseChange) {
			return null;
		}
		const reverse = copy.CreateReverseChange();
		if (reverse)
			reverse.LocalChange = false;
		return reverse || null;
	}
	function getSparkline(change) {
		const drawing = change.oClass;
		return drawing instanceof AscDFH.CChangesSparklinesRemoveData ? drawing.sparkline : null;
	}
	/** Names what a change is about. Only the first former value of each counts */
	function getKey(change) {
		if (!change.oClass.getClassType) {
			const sparkline = getSparkline(change);
			return ["drawing", change.oClass.Class.Get_Id(), change.oClass.Type, sparkline ? sparkline.sqRef.getName() : ""].join();
		}
		const data = change.oData;
		const place = [change.oClass.getClassType(), change.nSheetId];
		if (isCellChange(change))
			return place.concat("cell", data.nRow, data.nCol).join();
		if (data.to instanceof AscCommonExcel.UndoRedoData_DefinedNames)
			return place.concat("name", data.to.name.toLowerCase(), data.to.sheetId).join();
		if (undefined !== data.id)
			return place.concat("id", data.id, isSheetChange(change) ? "" : change.nActionType).join();
		if (isPlaceChange(change))
			return place.concat(change.nActionType, data.to.r1, data.to.c1, data.to.r2, data.to.c2).join();
		return place.concat(change.nActionType).join();
	}
	/** Merged cells and links: they are recorded after the rows, columns or cells are moved, but with their former place */
	function isPlaceChange(change) {
		return isSheetChange(change) && (sheetType("ChangeMerge") === change.nActionType || sheetType("ChangeHyperlink") === change.nActionType);
	}
	function getRestoring(history, range, others) {
		const local = range.Local || [];
		if (!local.length)
			return [];
		const moving = [];
		for (let index = 0; index < range.Length; ++index) {
			const change = history.Changes[range.Position + index];
			if (change && isMoving(change))
				moving.push({index : index, change : cloneChange(change).CreateReverseChange()});
		}
		const seen = {};
		const groups = {};
		const result = [];
		local.forEach(function (item) {
			const change = Rules.isRuleChange(item.change) ? null : restoreLocal(item.change);
			if (!change || isPlaceChange(change) && !isBox(change.oData.to))
				return;
			// Back to the places before the step
			const last = isPlaceChange(change) ? item.index - 1 : item.index;
			const before = moving.filter(function (own, index) {
				return undefined !== item.moves ? index < item.moves : own.index < last;
			}).reverse();
			if (!before.every(function (own) { return pass(change, own.change); }))
				return;
			const key = getKey(change);
			if (seen[key])
				return;
			seen[key] = true;
			const group = before.length;
			groups[group] = groups[group] || {before : before.map(function (own) { return own.change; }), changes : []};
			groups[group].changes.push(change);
			result.push(change);
		});
		// the sparklines that are left first, then the removed ones
		result.sort(function (one, two) { return !!getSparkline(one) - !!getSparkline(two); });
		Object.keys(groups).forEach(function (key) {
			moveFormulas(groups[key].changes, groups[key].before.concat(others.changingReferences));
		});
		// What others changed stays
		return result.filter(function (change) {
			return others.list.every(function (item) {
				return !isConflict(change, item.change) && (!isMoving(item.change) || pass(change, item.change));
			});
		});
	}

	/** The formulas of a sheet that comes back, after what others did while it was not there */
	function getSheetFormulas(reversed) {
		const references = reversed.others.changingReferences;
		const result = [];
		if (!references.length)
			return result;
		reversed.changes.forEach(function (change) {
			const isAdd = AscCommonExcel.g_oUndoRedoWorkbook === change.oClass && AscCH.historyitem_Workbook_SheetAdd === change.nActionType;
			const ws = isAdd ? AscCommon.g_oTableId.Get_ById(change.oData.opt_sheetidToAdd) : null;
			// a sheet that only moves was there all the time
			if (!ws || Asc.editor.wbModel.getWorksheetById(ws.getId()))
				return;
			ws.getRange3(0, 0, AscCommon.gc_nMaxRow0, AscCommon.gc_nMaxCol0)._foreachNoEmpty(function (cell) {
				if (!cell.isFormula() || cell.getFormulaParsed().getArrayFormulaRef())
					return;
				const value = cell.getValueData();
				value.formula = cell.getFormula();
				result.push(new AscCommonExcel.UndoRedoItemSerializable(AscCommonExcel.g_oUndoRedoCell, AscCH.historyitem_Cell_ChangeValue, ws.getId(),
					new Asc.Range(cell.nCol, cell.nRow, cell.nCol, cell.nRow),
					new AscCommonExcel.UndoRedoData_CellSimpleData(cell.nRow, cell.nCol, null, value), false));
			});
		});
		moveFormulas(result, references);
		return result;
	}

	function getPlaces(ranges) {
		return (ranges || []).map(function (range) { return [range.r1, range.c1, range.r2, range.c2].join(); }).join(" ");
	}
	const checks = {
		cell : function (wb, ws, change) {
			const data = change.oData;
			let isSame = false;
			ws._getCellNoEmpty(data.nRow, data.nCol, function (cell) {
				isSame = !!cell && cell.isFormula() && cell.getFormula() === data.oNewVal.formula;
			});
			return isSame ? null : change;
		},
		name : function (wb, change) {
			const former = change.oData.to;
			// the name of a table follows the table
			if (Asc.c_oAscDefNameType.table === former.type)
				return null;
			const sheet = former.sheetId ? wb.getWorksheetById(former.sheetId) : null;
			const current = wb.dependencyFormulas.getDefNameByName(former.name, sheet ? sheet.getId() : null, true);
			// A name that was renamed or deleted has a change of its own
			if (!current || current.ref === former.ref || current.type !== former.type)
				return null;
			change.oData.from = current.getUndoDefName();
			return change;
		},
		place : function (ws, change) {
			const isMerge = sheetType("ChangeMerge") === change.nActionType;
			const manager = isMerge ? ws.mergeManager : ws.hyperlinkManager;
			const to = change.oData.to;
			const range = new Asc.Range(to.c1, to.r1, to.c2, to.r2);
			const found = manager.get(range).all;
			if (found.some(function (item) { return item.bbox.isEqual(range); }) || isMerge && found.length > 1)
				return null;
			change.oData.from = new AscCommonExcel.UndoRedoData_BBox(found.length ? found[0].bbox : null);
			return found.length || isMerge || change.oData.hyperlink ? change : null;
		},
		protectedRange : function (ws, change) {
			const found = ws.getProtectedRangeById(change.oData.id);
			if (isSheetChange(change))
				return found ? null : change;
			return !found || getPlaces(found.val.sqref) === getPlaces(change.oData.to) ? null : change;
		},
		sparkline : function (change) {
			const group = change.oClass.Class;
			const isInSheet = !!group.worksheet && -1 !== (group.worksheet.aSparklineGroups || []).indexOf(group);
			if (change.oClass instanceof AscDFH.CChangesDrawingsSparklinesRemove)
				return isInSheet ? null : change;
			const sparkline = getSparkline(change);
			if (sparkline)
				return group.arrSparklines.some(function (item) { return item.sqRef.isEqual(sparkline.sqRef); }) ? null : change;
			const getText = function (items) {
				return (items || []).map(function (item) { return item.sqRef.getName() + item.f; }).sort().join();
			};
			return getText(group.arrSparklines) === getText(change.oClass.NewPr) ? null : change;
		}
	};
	/** @returns the change, or null when there is nothing to bring back */
	function check(wb, change) {
		if (AscCommonExcel.g_oUndoRedoWorkbook === change.oClass)
			return checks.name(wb, change);
		if (!change.oClass.getClassType)
			return change.oClass.Class instanceof AscCommonExcel.sparklineGroup ? checks.sparkline(change) : change;
		const ws = wb.getWorksheetById(change.nSheetId);
		if (!ws)
			return null;
		if (isCellChange(change))
			return checks.cell(wb, ws, change);
		if (isPlaceChange(change))
			return checks.place(ws, change);
		if (AscCommonExcel.g_oUndoRedoProtectedRange === change.oClass || isSheetChange(change) && sheetType("AddProtectedRange") === change.nActionType)
			return checks.protectedRange(ws, change);
		return change;
	}
	/** Loads a change with the history on, that's where the local changes are written to */
	function loadMoving(change) {
		AscFormat.ExecuteNoHistory(function () {
			AscCommon.History.TurnOn();
			try {
				AscCommon.History.RedoExecuteItem(change.ToHistoryItem(), window["Asc"]["editor"].collaborativeEditing.oRedoObjectParam, true);
			} finally {
				AscCommon.History.TurnOff();
			}
		}, null);
	}
	/** The change of a table or filter gets what was there before: that's what a redo or a later undo brings back */
	function keepFilter(ws, change) {
		const data = change.oData;
		if (AscCH.historyitem_AutoFilter_Move === change.nActionType)
			return;
		const name = data.displayName || data.tablePart && data.tablePart.DisplayName;
		const place = data.tablePart ? data.tablePart.Ref : data.activeCells;
		if (AscCH.historyitem_AutoFilter_ChangeColumnName === change.nActionType) {
			const table = ws.TableParts.find(function (item) { return item.Ref.contains(data.nCol, data.nRow); });
			const column = table && table.TableColumns[data.nCol - table.Ref.c1];
			data.undo = column ? {nCol : data.nCol, nRow : data.nRow, val : column.getTableColumnName()} : null;
			return;
		}
		let current = name ? ws.autoFilters._getFilterByDisplayName(name) : ws.AutoFilter;
		if (!name && place && !(current && isCrossing(current.Ref, place)))
			current = ws.TableParts.find(function (table) { return isCrossing(table.Ref, place); }) || null;
		data.undo = current ? {oldFilter : current.clone(null)} : null;
	}
	function keepDrawing(change) {
		if (change instanceof AscDFH.CChangesSparklinesChangeData)
			change.OldPr = change.Class.arrSparklines.map(function (item) { return item.clone(); });
		else if (change instanceof AscDFH.CChangesDrawingsObjectNoId && AscDFH.historyitem_AutoShapes_SetDrawingBaseCoors === change.Type)
			change.Old = AscFormat.CDrawingBasePosWritable.fromDrawing(change.Class.drawingBase) || change.Old;
	}
	/** What a change is about now, before the change. The recorded former value may be older than changes of others */
	function keepFormer(change) {
		const data = change.oData;
		const wb = window["Asc"]["editor"].wbModel;
		const ws = change.nSheetId ? wb.getWorksheetById(change.nSheetId) : null;
		if (change.oClass instanceof AscDFH.CChangesBase) {
			keepDrawing(change.oClass);
		} else if (AscCommonExcel.g_oUndoRedoWorkbook === change.oClass && AscCH.historyitem_Workbook_DefinedNamesChange === change.nActionType) {
			const sheet = data.from && data.from.sheetId ? wb.getWorksheetById(data.from.sheetId) : null;
			const name = data.from ? wb.dependencyFormulas.getDefNameByName(data.from.name, sheet ? sheet.getId() : null, true) : null;
			data.from = name ? name.getUndoDefName() : data.from;
		} else if (ws && AscCommonExcel.g_oUndoRedoAutoFilters === change.oClass) {
			keepFilter(ws, change);
		} else if (ws && isValidationChange(change)) {
			const current = ws.getDataValidationById(data.id);
			data.from = current ? current.data : null;
		} else if (ws && data.oOldVal && (isRemoveCell(change) || isCellChange(change) && AscCH.historyitem_Cell_ChangeValue === change.nActionType)) {
			ws._getCellNoEmpty(data.nRow, data.nCol, function (cell) {
				if (!cell || !cell.isFormula())
					return;
				if (isRemoveCell(change)) {
					data.oOldVal = Object.assign(Object.create(Object.getPrototypeOf(data.oOldVal)), data.oOldVal, {value : cell.getValueData()});
				} else {
					data.oOldVal = cell.getValueData();
				}
			});
		}
	}
	/** The formulas with the name of a table, before a change of tables: it may change them, but doesn't write that down */
	function getTableFormulas(change) {
		const wb = window["Asc"]["editor"].wbModel;
		const names = [];
		wb.forEach(function (ws) { ws.TableParts.forEach(function (table) { names.push(table.DisplayName.toLowerCase()); }); });
		const result = [];
		if (!names.length || AscCommonExcel.g_oUndoRedoAutoFilters !== change.oClass)
			return result;
		wb.forEach(function (ws) {
			ws.getRange3(0, 0, AscCommon.gc_nMaxRow0, AscCommon.gc_nMaxCol0)._foreachNoEmpty(function (cell) {
				const formula = cell.isFormula() ? cell.getFormula().toLowerCase() : "";
				if (formula && names.some(function (name) { return -1 !== formula.indexOf(name); }))
					result.push({ws : ws, nRow : cell.nRow, nCol : cell.nCol, value : cell.getValueData()});
			});
		});
		return result;
	}
	function getChangedFormulas(formulas) {
		const result = [];
		formulas.forEach(function (item) {
			item.ws._getCellNoEmpty(item.nRow, item.nCol, function (cell) {
				const value = cell ? cell.getValueData() : null;
				if (!value || value.formula === item.value.formula)
					return;
				result.push(new AscCommonExcel.UndoRedoItemSerializable(AscCommonExcel.g_oUndoRedoCell, AscCH.historyitem_Cell_ChangeValueUndo, item.ws.getId(),
					new Asc.Range(item.nCol, item.nRow, item.nCol, item.nRow),
					new AscCommonExcel.UndoRedoData_CellSimpleData(item.nRow, item.nCol, item.value, value), true));
			});
		});
		return result;
	}
	/** Makes the changes and keeps what they changed locally: a later undo or redo needs it */
	function loadChanges(changes) {
		const history = AscCommon.History;
		const first = history.Index + 1;
		const local = [];
		let moves = 0;
		changes.forEach(function (change) {
			keepFormer(change);
			Rules.keepFormer(change);
			if (!isMoving(change)) {
				// a rule that is in the sheet may change by the next change, but it's sent as it is now
				const formulas = getTableFormulas(change);
				(isRuleChange(change) ? cloneChange(change) : change).Load();
				change.CheckNeedRecalculate();
				getChangedFormulas(formulas).forEach(function (item) { local.push({moves : moves, change : item}); });
				return;
			}
			history.CreateNewPointToCollectChanges(AscDFH.historydescription_Collaborative_Undo);
			loadMoving(change);
			change.CheckNeedRecalculate();
			// the functions of the sheet make points of their own
			history.Points.slice(first, history.Index + 1).forEach(function (point) {
				point.Items.forEach(function (item) {
					if (item.LocalChange && item.Class)
						local.push({moves : moves, change : history.Item_ToSerializable(item)});
				});
			});
			while (history.Index >= first)
				history.Remove_LastPoint();
			++moves;
		});
		return local;
	}
	CoHistory.LoadReverseOwnChanges = function (reverseChanges) {
		const local = loadChanges(reverseChanges);
		const restored = this.LoadRestoringOwnChanges();
		// what is restored had another value, which a redo brings back
		const moves = reverseChanges.filter(isMoving).length;
		restored.forEach(function (change) { local.push({moves : moves, change : cloneChange(change)}); });
		this.OwnLoaded = {local : local, restored : restored};
		return reverseChanges.concat(restored);
	};
	CoHistory.LoadRestoringOwnChanges = function () {
		const wb = window["Asc"]["editor"].wbModel;
		const result = [];
		(this.OwnRestore || []).forEach(function (item) {
			const change = check(wb, item);
			if (change) {
				keepFormer(change);
				change.Load();
				result.push(change);
			}
		});
		(this.OwnRules ? Rules.getChanges(wb, this.OwnRules) : []).forEach(function (change) {
			// a rule that is added changes later, but it's sent as it is now
			cloneChange(change).Load();
			result.push(change);
		});
		return result;
	};

	const CoEditing = AscCommonExcel.CCollaborativeEditing.prototype;
	/** The formulas when the step to undo or redo was made */
	CoEditing.getOwnSnapshot = function () {
		const history = this.CoHistory;
		const range = getLast(history.IsRedoingOwn ? getUndone(history) : history.OwnRanges);
		const change = range && !range.Snapshot ? history.Changes[range.Position] : null;
		return range && range.Snapshot || change && change.oData && change.oData.snapshot || null;
	};
})(window);
