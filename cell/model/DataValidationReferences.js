/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * The references in the formulas of data validations, when cells are inserted, removed or moved, when a sheet is removed
 * and when a validation gets other cells. They are written for the first cell and divided as those of conditional formatting rules.
 *
 * While a validation is in the workbook, new names of sheets and defined names reach its formulas by themselves. Validations that are not in the workbook need the functions for that.
 */
(function (window) {
	function getFormulas(validation) {
		return [validation.formula1, validation.formula2];
	}
	function getTexts(validation, isOtherSheet) {
		return getFormulas(validation).map(function (formula) {
			const text = formula ? formula.text : null;
			return AscCommonExcel.ConditionalFormattingReferences.mayHaveReferences(text, isOtherSheet) ? text : null;
		});
	}
	/** Only for a validation that is not in the workbook. null leaves a formula as it is */
	function setTexts(validation, texts) {
		getFormulas(validation).forEach(function (formula, index) {
			if (formula && null !== texts[index])
				formula.text = texts[index];
		});
		return validation;
	}
	function isChanged(validation, texts) {
		return getFormulas(validation).some(function (formula, index) {
			return formula && null !== texts[index] && formula.text !== texts[index];
		});
	}

	function isOneCell(validation) {
		return 1 === validation.ranges.length && validation.ranges[0].isOneCell();
	}

	// The validations of the workbook. Others may be given instead of them
	const WORKBOOK = {
		forEach : function (ws, callback) { (ws.dataValidations ? ws.dataValidations.elems.slice() : []).forEach(callback); },
		get     : function (ws, id) { return ws.dataValidations && ws.dataValidations.getById(id); },
		add     : function (ws, validation) { ws.addDataValidation(validation, true); },
		change  : function (ws, from, to) { ws.dataValidations.change(ws, from, to, true); },
		remove  : function (ws, id) { ws.dataValidations.delete(ws, id, true); }
	};
	function forEachValidation(workbook, store, callback) {
		const found = [];
		AscCommonExcel.ConditionalFormattingReferences.forEachSheet(workbook, function (ws) {
			store.forEach(ws, function (validation) {
				if (validation.ranges && validation.ranges.length)
					found.push({ws : ws, validation : validation});
			});
		});
		found.forEach(function (item) { callback(item.ws, item.validation); });
	}

	/** @returns {Asc.Range[]} empty when all cells are removed */
	function shiftRanges(validation, range, offset) {
		const options = Asc.c_oAscInsertOptions;
		const isAllRows = 0 === range.r1 && AscCommon.gc_nMaxRow0 === range.r2;
		const isAllCols = 0 === range.c1 && AscCommon.gc_nMaxCol0 === range.c2;
		const type = offset.row ? (isAllCols ? options.InsertRows : options.InsertCellsAndShiftDown) :
			(isAllRows ? options.InsertColumns : options.InsertCellsAndShiftRight);
		const ranges = validation.shift(offset.row > 0 || offset.col > 0, type, range);
		return -1 === ranges ? [] : ranges || validation.ranges;
	}
	function getNewId(store, ws, id) {
		const first = AscCommonExcel.ConditionalFormattingReferences.getFirstId(id);
		let index = 1;
		while (store.get(ws, first + "~" + index))
			++index;
		return first + "~" + index;
	}
	/**
	 * Cells were inserted or removed: the validations go with them
	 * @param ws {AscCommonExcel.Worksheet}
	 * @param range {Asc.Range} the inserted or removed cells
	 * @param offset {AscCommon.CellBase}
	 * @param store {object} other validations than those of the workbook
	 */
	function shift(ws, range, offset, store) {
		const References = AscCommonExcel.ConditionalFormattingReferences;
		store = store || WORKBOOK;
		forEachValidation(ws.workbook, store, function (sheet, validation) {
			let ranges = sheet === ws ? shiftRanges(validation, range, offset) : validation.ranges;
			if (!ranges.length) {
				store.remove(sheet, validation.Id);
				return;
			}
			const groups = References.shiftFormulas(getTexts(validation, sheet !== ws), validation.ranges, sheet, ws, range, offset);
			const others = groups.slice(1);
			others.forEach(function (group) { ranges = References.exclude(ranges, group.ranges); });
			const texts = groups.length ? References.getTexts(groups[0].formulas, ranges, sheet) : [null, null];
			if (ranges !== validation.ranges || isChanged(validation, texts)) {
				const changed = validation.clone(true);
				changed.ranges = ranges;
				store.change(sheet, validation, setTexts(changed, texts));
			}
			others.forEach(function (group) {
				const added = validation.clone();
				added.Id = getNewId(store, sheet, validation.Id);
				added.ranges = group.ranges;
				store.add(sheet, setTexts(added, References.getTexts(group.formulas, group.ranges, sheet)));
			});
		});
	}

	/**
	 * A validation that is not in the workbook got other ranges: writes its formulas for the new first cell
	 * @param validation {AscCommonExcel.CDataValidation}
	 * @param from {Asc.Range[]} the ranges for which the formulas are written
	 * @param ws {AscCommonExcel.Worksheet}
	 */
	function anchor(validation, from, ws) {
		return setTexts(validation, AscCommonExcel.ConditionalFormattingReferences.anchorTexts(getTexts(validation, false), from,
			validation.ranges, ws));
	}

	/**
	 * @param filter {function} whether a formula has to be parsed
	 * @param change {function} changes a parsed formula. Returns false when it stays as it is
	 */
	function changeFormulas(workbook, store, filter, change) {
		const References = AscCommonExcel.ConditionalFormattingReferences;
		forEachValidation(workbook, store, function (sheet, validation) {
			const texts = getFormulas(validation).map(function (item) {
				const text = item && "string" === typeof item.text && filter(item.text, sheet) ? item.text : null;
				const formula = null === text ? null : References.parse(text, sheet);
				return formula && change(formula, validation) ? References.toText(formula) : null;
			});
			if (isChanged(validation, texts))
				store.change(sheet, validation, setTexts(validation.clone(true), texts));
		});
	}
	/**
	 * Cells are moved: what refers to them goes with them, what refers to the cells they replace has no cells left.
	 * Relative references are other cells for each cell of a validation, so they are kept unless it has one cell only
	 * @param ws {AscCommonExcel.Worksheet}
	 * @param from {Asc.Range}
	 * @param to {Asc.Range}
	 * @param wsTo {AscCommonExcel.Worksheet}
	 * @param isTableCreated {boolean}
	 * @param store {object} other validations than those of the workbook
	 */
	function move(ws, from, to, wsTo, isTableCreated, store) {
		const References = AscCommonExcel.ConditionalFormattingReferences;
		const Types = AscCommon.c_oNotifyType;
		const offset = new AscCommon.CellBase(to.r1 - from.r1, to.c1 - from.c1);
		const common = ws === wsTo ? from.intersection(to) : null;
		const replaced = common ? common.difference(to) : [to];
		const localChange = AscCommon.History.LocalChange;
		AscCommon.History.LocalChange = true;
		changeFormulas(ws.workbook, store || WORKBOOK, function (text, sheet) {
			return References.mayHaveReferences(text, sheet !== ws && sheet !== wsTo);
		}, function (formula, validation) {
			const isOne = isOneCell(validation);
			let isChanged = false;
			replaced.forEach(function (range) {
				if (isOne || !References.hasRelative(formula, function (bbox) { return range.isIntersect(bbox); }))
					isChanged = formula.shiftCells(Types.Delete, wsTo.getId(), range) || isChanged;
			});
			if (!isOne && References.hasRelative(formula, function (bbox) { return from.containsRange(bbox); }))
				return isChanged;
			return formula.shiftCells(Types.Move, ws.getId(), from, offset, wsTo.getId(), false, isTableCreated) || isChanged;
		});
		AscCommon.History.LocalChange = localChange;
	}
	/** A sheet is removed. Call it before */
	function removeSheet(ws, store) {
		// Other editors make this change themselves
		const localChange = AscCommon.History.LocalChange;
		AscCommon.History.LocalChange = true;
		changeFormulas(ws.workbook, store || WORKBOOK, function (text, sheet) {
			return sheet !== ws && -1 !== text.indexOf("!");
		}, function (formula) {
			return formula.removeSheet(ws.getId(), {});
		});
		AscCommon.History.LocalChange = localChange;
	}
	/** A defined name gets another name. Only for validations that are not in the workbook */
	function renameName(workbook, from, to, store) {
		changeFormulas(workbook, store, function () { return true; }, function (formula) {
			formula.changeDefName(from, to);
			return true;
		});
	}
	/**
	 * A sheet gets another name. Only for validations that are not in the workbook. Call it before
	 * @returns {function} to call after
	 */
	function prepareRename(workbook, store) {
		const References = AscCommonExcel.ConditionalFormattingReferences;
		const changes = [];
		forEachValidation(workbook, store, function (sheet, validation) {
			const formulas = getTexts(validation, true).map(function (text) { return null === text ? null : References.parse(text, sheet); });
			if (formulas.some(Boolean))
				changes.push({validation : validation, formulas : formulas});
		});
		return function () {
			changes.forEach(function (change) {
				setTexts(change.validation, change.formulas.map(function (formula) { return formula ? References.toText(formula) : null; }));
			});
		};
	}

	window['AscCommonExcel'] = window['AscCommonExcel'] || {};
	window['AscCommonExcel'].DataValidationReferences = {
		shift         : shift,
		move          : move,
		anchor        : anchor,
		isOneCell     : isOneCell,
		removeSheet   : removeSheet,
		renameName    : renameName,
		prepareRename : prepareRename
	};
})(window);
