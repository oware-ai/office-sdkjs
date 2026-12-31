/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

/**
 * The references in the formulas of conditional formatting rules, when cells are inserted, removed or moved and when
 * sheets are renamed or removed.
 *
 * A formula of a rule is written for the first cell of the rule. Every other cell has the same formula, moved by its
 * distance to the first one. When cells are inserted or removed, Excel changes a rule as if each cell had a formula of its
 * own. Cells whose formulas are no longer the same get a rule of their own then: with "=A2>A1" in A2:A9 and a new row 5,
 * A6 has to be compared with A4, all others still with the cell above.
 */
(function (window) {
	const cElementType = AscCommonExcel.cElementType;
	// Rules with more parts than this are not divided
	const MAX_PARTS = 1000;
	// Formulas of different cells are the same if they are the same once moved to this cell
	const COMMON_CELL = {row : 500000, col : 8000};

	function isReference(element) {
		return cElementType.cell === element.type || cElementType.cellsRange === element.type ||
			cElementType.cell3D === element.type || cElementType.cellsRange3D === element.type;
	}
	function getBBox(element) {
		if (cElementType.cellsRange3D === element.type)
			return element.getBBox0NoCheck();
		const range = element.getRange();
		return range ? range.getBBox0() : null;
	}

	function parse(text, ws) {
		const formula = new AscCommonExcel.parserFormula(text, null, ws);
		let isParsed = false;
		AscCommonExcel.executeInR1C1Mode(false, function () {
			isParsed = formula.parse();
		});
		return isParsed ? formula : null;
	}
	function toText(formula) {
		let text = "";
		AscCommonExcel.executeInR1C1Mode(false, function () {
			text = formula.assemble(true);
		});
		return text;
	}
	// The formula of a cell that is this far away. References go on at the other edge of the sheet
	function moveFormula(formula, rows, cols) {
		const offset = new AscCommon.CellBase(rows, cols);
		if (rows || cols) {
			formula.outStack = formula.outStack.map(function (element) {
				return isReference(element) ? formula.applyOffset(element, offset) : element;
			});
		}
		return formula;
	}

	function mayHaveReferences(text, isOtherSheet) {
		return "string" === typeof text && (isOtherSheet ? -1 !== text.indexOf("!") : /[A-Za-z$]\$?\d|:/.test(text));
	}
	// All formulas of a rule, as places that can be read and written
	function getPlaces(elements) {
		const places = [];
		elements.forEach(function (element) {
			if (element instanceof AscCommonExcel.CFormulaCF) {
				places.push({get : function () { return element.Text; }, set : function (text) { element.Text = text; }});
			}
			(element && element.aCFVOs || []).forEach(function (value) {
				places.push({get : function () { return value.Val; }, set : function (text) { value.Val = text; }});
			});
		});
		return places;
	}
	function getFormulas(rule, isOtherSheet) {
		return getPlaces(rule.aRuleElements).map(function (place) {
			const text = place.get();
			return mayHaveReferences(text, isOtherSheet) ? text : null;
		});
	}

	// Formulas that are calculated already listen to their cells
	function stopListening(elements) {
		(elements || []).forEach(function (element) {
			if (element && element._f) {
				element._f.removeDependencies();
				element._f = null;
			}
			(element && element.aCFVOs || []).forEach(function (value) {
				if (value.formula && value.formula._f)
					value.formula._f.removeDependencies();
				value.formula = null;
				value.formulaParent = null;
			});
		});
	}
	// texts: for each formula the new one, or null
	function cloneElements(elements, texts) {
		const copies = elements.map(function (element) { return element && element.clone(); });
		stopListening(copies);
		getPlaces(copies).forEach(function (place, index) {
			if (null !== texts[index])
				place.set(texts[index]);
		});
		return copies;
	}
	function setTexts(rule, texts, ws, addToHistory) {
		const isChanged = getPlaces(rule.aRuleElements).some(function (place, index) {
			return null !== texts[index] && place.get() !== texts[index];
		});
		if (!isChanged)
			return;
		const elements = cloneElements(rule.aRuleElements, texts);
		stopListening(rule.aRuleElements);
		if (addToHistory) {
			AscCommon.History.Add(AscCommonExcel.g_oUndoRedoCF, AscCH.historyitem_CFRule_SetRuleElements, ws.getId(),
				rule.getUnionRange(), new AscCommonExcel.UndoRedoData_CF(rule.id, rule.aRuleElements, elements));
		}
		rule.aRuleElements = elements;
		ws.setDirtyConditionalFormatting(new AscCommonExcel.MultiplyRange(rule.ranges));
	}

	// The rules of the workbook. Others may be given instead of them, which are changed without the history
	const WORKBOOK = {
		forEach : function (ws, callback) { ws.forEachConditionalFormattingRules(callback); },
		get     : function (ws, id) { return ws.getCFRuleById(id); },
		add     : function (ws, rule) { ws.addCFRule(rule, true, true); }
	};
	// A copy of a workbook, made to see what formulas become, can get back a removed sheet that isn't a copy
	function forEachSheet(workbook, callback) {
		workbook.aWorksheets.filter(function (sheet) { return sheet.workbook === workbook; }).forEach(callback);
	}
	function forEachRule(store, ws, callback) {
		const rules = [];
		store.forEach(ws, function (rule) {
			if (rule.ranges && rule.ranges.length)
				rules.push(rule);
		});
		rules.forEach(callback);
	}

	// Rows (or columns) at which the change to a formula can become another one: the edges of the changed cells, and
	// for each relative reference the cells that refer to those edges
	function getEdges(formulas, base, edges, isRows) {
		const result = {};
		edges.forEach(function (edge) {
			result[edge] = edge;
			formulas.forEach(function (formula) {
				(formula ? formula.outStack : []).forEach(function (element) {
					const bbox = isReference(element) && getBBox(element);
					if (!bbox)
						return;
					const ends = isRows ? [[bbox.r1, bbox.isAbsR1()], [bbox.r2, bbox.isAbsR2()]] :
						[[bbox.c1, bbox.isAbsC1()], [bbox.c2, bbox.isAbsC2()]];
					ends.forEach(function (end) {
						const value = edge - (end[0] - (isRows ? base.row : base.col));
						if (!end[1])
							result[value] = value;
					});
				});
			});
		});
		return Object.values(result).sort(function (a, b) { return a - b; });
	}
	function divide(range, rows, cols) {
		const cut = function (from, to, edges) {
			const parts = [];
			edges.concat(to + 1).forEach(function (edge) {
				if (edge > from && edge <= to + 1) {
					parts.push([from, edge - 1]);
					from = edge;
				}
			});
			return parts;
		};
		const result = [];
		cut(range.r1, range.r2, rows).forEach(function (row) {
			cut(range.c1, range.c2, cols).forEach(function (col) {
				result.push(new Asc.Range(col[0], row[0], col[1], row[1]));
			});
		});
		return result;
	}
	// Ranges next to each other become one
	function join(ranges) {
		const result = [];
		ranges.forEach(function (range) {
			for (let i = result.length - 1; i >= 0; --i) {
				const other = result[i];
				const isBelow = other.c1 === range.c1 && other.c2 === range.c2 && other.r2 + 1 === range.r1;
				const isRight = other.r1 === range.r1 && other.r2 === range.r2 && other.c2 + 1 === range.c1;
				if (isBelow || isRight) {
					result.splice(i, 1);
					range = new Asc.Range(other.c1, other.r1, range.c2, range.r2);
				}
			}
			result.push(range);
		});
		return result;
	}
	function getSize(ranges) {
		return ranges.reduce(function (size, range) {
			return size + (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
		}, 0);
	}

	// The formulas of a rule are written for this cell
	function getFirst(ranges) {
		return ranges.reduce(function (first, range) {
			return {row : Math.min(first.row, range.r1), col : Math.min(first.col, range.c1)};
		}, {row : Infinity, col : Infinity});
	}
	function exclude(ranges, parts) {
		return parts.reduce(function (rest, part) {
			return rest.reduce(function (result, item) {
				return result.concat(part.isIntersect(item) ? part.difference(item) : item);
			}, []);
		}, ranges);
	}

	// Inserted cells within a rule are like the cells before them
	function addInserted(cells, part, ranges, range, offset) {
		const isInside = ranges.some(function (item) {
			return item.containsRange(part) && (offset.row ? item.r2 > part.r2 : item.c2 > part.c2);
		});
		if (!isInside)
			return;
		if (offset.row && part.r2 + 1 === range.r1 && range.c1 <= part.c1 && part.c2 <= range.c2)
			cells.r2 += offset.row;
		if (offset.col && part.c2 + 1 === range.c1 && range.r1 <= part.r1 && part.r2 <= range.r2)
			cells.c2 += offset.col;
	}

	/**
	 * What becomes of the formulas of a rule when cells are inserted or removed
	 * @param texts {Array} the formulas, null for those without references
	 * @param ranges {Asc.Range[]} the cells of the rule
	 * @param wsRule {AscCommonExcel.Worksheet} the sheet of the rule
	 * @param ws {AscCommonExcel.Worksheet} the sheet with the change
	 * @param range {Asc.Range} the inserted or removed cells
	 * @param offset {AscCommon.CellBase}
	 * @returns {Array} the cells with the same formulas: {ranges, formulas (for the common cell)}, the largest first.
	 * Empty when nothing refers to cells
	 */
	function shiftFormulas(texts, ranges, wsRule, ws, range, offset) {
		const formulas = texts.map(function (text) { return null === text ? null : parse(text, wsRule); });
		const hasReferences = formulas.some(function (formula) { return formula && formula.outStack.some(isReference); });
		if (!hasReferences)
			return [];

		const isVertical = 0 !== offset.row;
		const isRemoved = offset.row < 0 || offset.col < 0;
		const rows = !isVertical || isRemoved ? [range.r1, range.r2 + 1] : [range.r1];
		const cols = isVertical || isRemoved ? [range.c1, range.c2 + 1] : [range.c1];
		const base = getFirst(ranges);
		const rowEdges = getEdges(formulas, base, rows, true), colEdges = getEdges(formulas, base, cols, false);
		let parts = [];
		ranges.forEach(function (item) { parts = parts.concat(divide(item, rowEdges, colEdges)); });
		if (parts.length > MAX_PARTS)
			parts = ranges.slice();

		const groups = {};
		parts.forEach(function (part) {
			const cells = part.clone();
			if (wsRule === ws && range.isIntersectForShift(cells, offset) && !cells.forShift(range, offset))
				return;
			if (wsRule === ws && !isRemoved)
				addInserted(cells, part, ranges, range, offset);
			const changed = formulas.map(function (formula, index) {
				if (!formula)
					return null;
				const copy = moveFormula(parse(texts[index], wsRule), part.r1 - base.row, part.c1 - base.col);
				copy.shiftCells(AscCommon.c_oNotifyType.Shift, ws.getId(), range, offset);
				return toText(moveFormula(copy, COMMON_CELL.row - cells.r1, COMMON_CELL.col - cells.c1));
			});
			const key = JSON.stringify(changed);
			groups[key] = groups[key] || {ranges : [], formulas : changed};
			groups[key].ranges.push(cells);
		});
		return Object.values(groups).map(function (group) {
			return {ranges : join(group.ranges), formulas : group.formulas};
		}).sort(function (a, b) { return getSize(b.ranges) - getSize(a.ranges); });
	}
	// The formulas of the common cell, for the first cell of these ranges
	function getTexts(formulas, ranges, ws) {
		const first = getFirst(ranges);
		return formulas.map(function (text) {
			const formula = null === text ? null : parse(text, ws);
			return formula ? toText(moveFormula(formula, first.row - COMMON_CELL.row, first.col - COMMON_CELL.col)) : null;
		});
	}

	// The same id for everyone: other editors make the same rules
	function getNewId(store, ws, id) {
		let index = 1;
		while (store.get(ws, getFirstId(id) + "~" + index))
			++index;
		return getFirstId(id) + "~" + index;
	}
	/** The id of the rule that was divided, or the id itself */
	function getFirstId(id) {
		return String(id).replace(/~\d+$/, "");
	}
	// A new rule with the next priority. Those behind it make room
	function addRule(store, ws, source, group) {
		const rule = source.clone();
		rule.id = getNewId(store, ws, source.id);
		rule.ranges = group.ranges;
		rule.aRuleElements = cloneElements(source.aRuleElements, getTexts(group.formulas, group.ranges, ws));
		if (null !== source.priority) {
			forEachRule(store, ws, function (other) {
				if (other.priority > source.priority) {
					other.priority = other.checkProperty(other.priority, other.priority + 1,
						AscCH.historyitem_CFRule_SetPriority, ws, WORKBOOK === store);
				}
			});
			rule.priority = source.priority + 1;
		}
		store.add(ws, rule);
	}

	/**
	 * Cells were inserted or removed. Call it before the ranges of the rules change
	 * @param ws {AscCommonExcel.Worksheet}
	 * @param range {Asc.Range} the inserted or removed cells
	 * @param offset {AscCommon.CellBase}
	 * @param store {object} other rules than those of the workbook
	 * @returns {function} to call after the ranges of the rules have changed
	 */
	function prepareShift(ws, range, offset, store) {
		store = store || WORKBOOK;
		const changes = [];
		forEachSheet(ws.workbook, function (sheet) {
			forEachRule(store, sheet, function (rule) {
				const groups = shiftFormulas(getFormulas(rule, sheet !== ws), rule.ranges, sheet, ws, range, offset);
				if (groups.length)
					changes.push({ws : sheet, rule : rule, groups : groups});
			});
		});
		return function () {
			changes.forEach(function (change) {
				const rule = change.rule, main = change.groups[0], others = change.groups.slice(1);
				let ranges = rule.ranges;
				others.forEach(function (group) { ranges = exclude(ranges, group.ranges); });
				if (others.length)
					rule.setLocation(ranges, change.ws, WORKBOOK === store);
				const source = rule.clone();
				source.id = rule.id;
				setTexts(rule, getTexts(main.formulas, rule.ranges, change.ws), change.ws, WORKBOOK === store);
				others.forEach(function (group) { addRule(store, change.ws, source, group); });
			});
		};
	}

	/** Whether a relative reference is one for which the check is true: it's another cell for each cell of a rule */
	function hasRelative(formula, check) {
		return formula.outStack.some(function (element) {
			const bbox = isReference(element) && getBBox(element);
			return bbox && !bbox.isAbsAll() && check(bbox);
		});
	}

	/**
	 * Cells were moved: what refers to them goes with them, relative references are kept as they are
	 * @param ws {AscCommonExcel.Worksheet}
	 * @param from {Asc.Range}
	 * @param offset {AscCommon.CellBase}
	 * @param wsTo {AscCommonExcel.Worksheet}
	 */
	function move(ws, from, offset, wsTo) {
		forEachSheet(ws.workbook, function (sheet) {
			forEachRule(WORKBOOK, sheet, function (rule) {
				const texts = getFormulas(rule, sheet !== ws).map(function (text) {
					const formula = null === text ? null : parse(text, sheet);
					const isMoved = formula && formula.outStack.some(function (element) {
						const bbox = isReference(element) && getBBox(element);
						return bbox && bbox.isAbsAll();
					}) && !hasRelative(formula, function (bbox) { return from.containsRange(bbox); });
					if (!isMoved)
						return null;
					return formula.shiftCells(AscCommon.c_oNotifyType.Move, ws.getId(), from, offset, wsTo.getId()) ?
						toText(formula) : null;
				});
				setTexts(rule, texts, sheet, true);
			});
		});
	}

	/** The formulas for the first cell of other ranges. null for those that stay as they are */
	function anchorTexts(texts, from, to, ws) {
		const first = getFirst(from), last = getFirst(to);
		const rows = last.row - first.row, cols = last.col - first.col;
		return texts.map(function (text) {
			const formula = null === text || !rows && !cols ? null : parse(text, ws);
			return formula && formula.outStack.some(isReference) ? toText(moveFormula(formula, rows, cols)) : null;
		});
	}
	/**
	 * A rule got other ranges: writes its formulas for the new first cell
	 * @param rule {AscCommonExcel.CConditionalFormattingRule}
	 * @param from {Asc.Range[]} the ranges for which the formulas are written
	 * @param ws {AscCommonExcel.Worksheet}
	 * @param addToHistory {boolean}
	 */
	function anchor(rule, from, ws, addToHistory) {
		setTexts(rule, anchorTexts(getFormulas(rule, false), from, rule.ranges, ws), ws, addToHistory);
	}

	/**
	 * A sheet gets another name, also in an undo. Call it before
	 * @returns {function} to call after
	 */
	function prepareRename(workbook, store) {
		const changes = [];
		forEachSheet(workbook, function (sheet) {
			forEachRule(store || WORKBOOK, sheet, function (rule) {
				const formulas = getFormulas(rule, true).map(function (text) {
					const formula = null === text ? null : parse(text, sheet);
					return formula ? {formula : formula, text : toText(formula)} : null;
				});
				if (formulas.some(Boolean))
					changes.push({ws : sheet, rule : rule, formulas : formulas});
			});
		});
		return function () {
			changes.forEach(function (change) {
				setTexts(change.rule, change.formulas.map(function (item) {
					const text = item ? toText(item.formula) : null;
					return item && text !== item.text ? text : null;
				}), change.ws, false);
			});
		};
	}

	/** A sheet is removed. Call it before */
	function removeSheet(ws, store) {
		// Other editors make this change themselves
		const localChange = AscCommon.History.LocalChange;
		AscCommon.History.LocalChange = true;
		forEachSheet(ws.workbook, function (sheet) {
			if (sheet === ws)
				return;
			forEachRule(store || WORKBOOK, sheet, function (rule) {
				setTexts(rule, getFormulas(rule, true).map(function (text) {
					const formula = null === text ? null : parse(text, sheet);
					return formula && formula.removeSheet(ws.getId(), {}) ? toText(formula) : null;
				}), sheet, !store);
			});
		});
		AscCommon.History.LocalChange = localChange;
	}

	window['AscCommonExcel'] = window['AscCommonExcel'] || {};
	window['AscCommonExcel'].ConditionalFormattingReferences = {
		prepareShift  : prepareShift,
		move          : move,
		anchor        : anchor,
		prepareRename : prepareRename,
		removeSheet   : removeSheet,
		stopListening : stopListening,
		getFirstId    : getFirstId,
		// What the formulas of data validations need too
		parse             : parse,
		toText            : toText,
		mayHaveReferences : mayHaveReferences,
		forEachSheet      : forEachSheet,
		shiftFormulas     : shiftFormulas,
		getTexts          : getTexts,
		anchorTexts       : anchorTexts,
		hasRelative       : hasRelative,
		exclude           : exclude
	};
})(window);
