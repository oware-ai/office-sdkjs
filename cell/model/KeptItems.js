/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";
(function(window, undefined)
{
	// Elements of a sheet that the editor doesn't use are kept as XML and saved again (CKeptItems in core): scenarios,
	// ignored errors, custom views, consolidation. Some of them name cells, and those names have to follow when rows,
	// columns or cells are inserted, removed or moved.
	//
	// Worksheet.keptItems is the binary form: for every element a zero, the length in bytes and UTF-16LE text.

	function readItems(data) {
		const items = [];
		let pos = 0;
		while (pos + 5 <= data.length) {
			const length = data[pos + 1] | data[pos + 2] << 8 | data[pos + 3] << 16 | data[pos + 4] << 24;
			pos += 5;
			const end = Math.min(pos + length, data.length);
			let text = "";
			for (let i = pos; i + 1 < end; i += 2)
				text += String.fromCharCode(data[i] | data[i + 1] << 8);
			items.push(text);
			pos = end;
		}
		return items;
	}
	function writeItems(items) {
		if (!items.length)
			return null;
		const size = items.reduce(function(sum, text) { return sum + 5 + 2 * text.length; }, 0);
		const data = new Uint8Array(size);
		let pos = 0;
		items.forEach(function(text) {
			const length = 2 * text.length;
			data[pos] = 0;
			for (let i = 0; i < 4; ++i)
				data[pos + 1 + i] = length >> 8 * i & 0xFF;
			pos += 5;
			for (let i = 0; i < text.length; ++i) {
				const code = text.charCodeAt(i);
				data[pos++] = code & 0xFF;
				data[pos++] = code >> 8;
			}
		});
		return data;
	}

	// A small tree, because there is no DOM where the server applies changes. Values stay encoded
	function parse(xml) {
		const root = {children : []};
		const stack = [root];
		const tags = /<(\/?)([^\s\/>]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|[^<]+|<[^>]*>/g;
		let match;
		while (null !== (match = tags.exec(xml))) {
			const top = stack[stack.length - 1];
			if (undefined === match[2]) {
				top.children.push(match[0]);
			} else if (match[1]) {
				if (stack.length > 1)
					stack.pop();
			} else {
				const node = {name : match[2], attributes : [], children : []};
				match[3].replace(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, function(all, name, value, other) {
					node.attributes.push([name, undefined === value ? other : value]);
					return all;
				});
				top.children.push(node);
				if (!match[4])
					stack.push(node);
			}
		}
		return root;
	}
	function toXml(node) {
		if ("string" === typeof node)
			return node;
		const content = node.children.map(toXml).join("");
		if (!node.name)
			return content;
		const attributes = node.attributes.map(function(item) {
			return " " + item[0] + "=\"" + item[1].replace(/"/g, "&quot;") + "\"";
		}).join("");
		return "<" + node.name + attributes + (content ? ">" + content + "</" + node.name + ">" : "/>");
	}
	function getAttribute(node, name) {
		const found = node.attributes.find(function(item) { return item[0] === name; });
		return found ? found[1] : null;
	}
	function setAttribute(node, name, value) {
		node.attributes.forEach(function(item) {
			if (item[0] === name)
				item[1] = value;
		});
	}
	function removeAttribute(node, name) {
		node.attributes = node.attributes.filter(function(item) { return item[0] !== name; });
	}
	function getElements(node, name) {
		return node.children.filter(function(child) { return child.name === name; });
	}

	// Attributes with cells of the sheet itself. first: an element that only says where the view was, so it moves to the
	// cells that took the place of the removed ones. Others go away with their cells
	const REFERENCES = {
		"ignoredError"    : {"sqref" : {}},
		"scenarios"       : {"sqref" : {optional : true}},
		"inputCells"      : {"r" : {}},
		"customSheetView" : {"topLeftCell" : {first : true}},
		"pane"            : {"topLeftCell" : {first : true}},
		"selection"       : {"activeCell" : {first : true}, "sqref" : {first : true}},
		"autoFilter"      : {"ref" : {}},
		"sortState"       : {"ref" : {}},
		"sortCondition"   : {"ref" : {}},
		"webPublishItem"  : {"sourceRef" : {}},
		"cellSmartTags"   : {"r" : {}}
	};

	// change(range) returns the new range, or null when its cells are gone
	function changeReference(value, change, first) {
		const parts = value.split(/\s+/).filter(Boolean);
		const result = [];
		for (let i = 0; i < parts.length; ++i) {
			const range = AscCommonExcel.g_oRangeCache.getAscRange(parts[i]);
			if (!range)
				return value;
			const changed = change(range.clone(), first);
			if (changed)
				result.push(changed.isEqual(range) ? parts[i] : changed.getName());
		}
		return result.join(" ");
	}
	// Page breaks of a view: id is the row or column after the break, max the last one across
	function changeBreaks(node, change) {
		const isRow = "rowBreaks" === node.name;
		const count = node.children.length;
		node.children = node.children.filter(function(child) {
			const id = "brk" === child.name ? parseInt(getAttribute(child, "id")) : NaN;
			if (isNaN(id))
				return true;
			const line = isRow ? new Asc.Range(0, id, AscCommon.gc_nMaxCol0, id) : new Asc.Range(id, 0, id, AscCommon.gc_nMaxRow0);
			const changed = change(line, false);
			if (changed)
				setAttribute(child, "id", String(isRow ? changed.r1 : changed.c1));
			return !!changed;
		});
		if (count === node.children.length)
			return true;
		const breaks = getElements(node, "brk");
		setAttribute(node, "count", String(breaks.length));
		setAttribute(node, "manualBreakCount", String(breaks.filter(function(item) {
			return "1" === getAttribute(item, "man") || "true" === getAttribute(item, "man");
		}).length));
		return breaks.length > 0;
	}
	// Returns false when the element has to go
	function changeOwn(node, change) {
		if ("rowBreaks" === node.name || "colBreaks" === node.name)
			return changeBreaks(node, change);
		const references = REFERENCES[node.name];
		for (let name in references) {
			const value = getAttribute(node, name);
			if (null === value)
				continue;
			const changed = changeReference(value, change, references[name].first);
			if (changed)
				setAttribute(node, name, changed);
			else if (references[name].optional)
				removeAttribute(node, name);
			else
				return false;
		}
		return true;
	}
	// What can't be there without the elements that were removed. Returns false when the element has to go
	const AFTER_REMOVAL = {
		"smartTags" : function(node) { return getElements(node, "cellSmartTags").length > 0; },
		"ignoredErrors" : function(node) { return getElements(node, "ignoredError").length > 0; },
		"webPublishItems" : function(node) {
			setAttribute(node, "count", String(getElements(node, "webPublishItem").length));
			return getElements(node, "webPublishItem").length > 0;
		},
		"scenario" : function(node) {
			setAttribute(node, "count", String(getElements(node, "inputCells").length));
			return getElements(node, "inputCells").length > 0;
		},
		"scenarios" : function(node) {
			// Positions in the list
			removeAttribute(node, "current");
			removeAttribute(node, "show");
			return getElements(node, "scenario").length > 0;
		},
		"dataRefs" : function(node) {
			setAttribute(node, "count", String(getElements(node, "dataRef").length));
			return getElements(node, "dataRef").length > 0;
		}
	};
	function walk(node, own) {
		const count = node.children.length;
		node.children = node.children.filter(function(child) {
			return "string" === typeof child || own(child) && walk(child, own);
		});
		if (count === node.children.length || !AFTER_REMOVAL[node.name])
			return true;
		return AFTER_REMOVAL[node.name](node);
	}
	function changeItems(data, own) {
		if (!data)
			return data;
		const items = readItems(data);
		const changed = items.map(function(xml) {
			const tree = parse(xml);
			// What this can't read stays as it is
			if (toXml(tree) !== toXml(parse(toXml(tree))))
				return xml;
			const before = toXml(tree);
			walk(tree, own);
			const after = toXml(tree);
			return before === after ? xml : after;
		});
		const same = changed.every(function(xml, index) { return xml === items[index]; });
		return same ? data : writeItems(changed.filter(Boolean));
	}

	function encode(text) {
		return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
	}
	function decode(text) {
		return text.replace(/&(?:#(\d+)|#x([0-9a-f]+)|(\w+));/gi, function(all, decimal, hex, name) {
			if (decimal || hex)
				return String.fromCodePoint(parseInt(decimal || hex, decimal ? 10 : 16));
			const names = {"amp" : "&", "lt" : "<", "gt" : ">", "quot" : "\"", "apos" : "'"};
			return undefined === names[name] ? all : names[name];
		});
	}
	// Cells that are consolidated can be on any sheet of this workbook
	function isDataOf(node, sheetName) {
		if ("dataRef" !== node.name || null !== getAttribute(node, "r:id"))
			return false;
		const sheet = getAttribute(node, "sheet");
		return null !== sheet && decode(sheet).toLowerCase() === sheetName.toLowerCase();
	}

	function setKeptItems(ws, data) {
		if (ws.keptItems === data)
			return;
		const oldData = ws.keptItems;
		ws.keptItems = data;
		// Other editors make this change themselves when they get the inserted or moved cells
		const localChange = AscCommon.History.LocalChange;
		AscCommon.History.LocalChange = true;
		AscCommon.History.Add(AscCommonExcel.g_oUndoRedoWorksheet, AscCH.historyitem_Worksheet_ChangeKeptItems, ws.getId(), null,
			new AscCommonExcel.UndoRedoData_FromTo(toText(oldData), toText(data)));
		AscCommon.History.LocalChange = localChange;
	}
	// The items as one string, for the history
	function toText(data) {
		return data ? JSON.stringify(readItems(data)) : "";
	}
	function fromText(text) {
		return text ? writeItems(JSON.parse(text)) : null;
	}

	function changeSheet(ws, change) {
		const name = ws.getName();
		ws.workbook.aWorksheets.forEach(function(sheet) {
			// a copy of a workbook, made to see what formulas become, can get back a removed sheet that isn't a copy
			if (sheet.workbook !== ws.workbook)
				return;
			setKeptItems(sheet, changeItems(sheet.keptItems, function(node) {
				if (isDataOf(node, name)) {
					const value = getAttribute(node, "ref");
					const changed = null === value ? "" : changeReference(value, change, false);
					if (changed)
						setAttribute(node, "ref", changed);
					return null === value || !!changed;
				}
				return sheet !== ws || changeOwn(node, change);
			}));
		});
	}

	/**
	 * Rows, columns or cells were inserted or removed
	 * @param ws {AscCommonExcel.Worksheet}
	 * @param range {Asc.Range} the inserted or removed cells
	 * @param offset {AscCommon.CellBase}
	 */
	function shift(ws, range, offset) {
		changeSheet(ws, function(cells, first) {
			if (!range.isIntersectForShift(cells, offset))
				return cells;
			if (cells.forShift(range, offset))
				return cells;
			if (!first)
				return null;
			const col = offset.col ? range.c1 : cells.c1, row = offset.col ? cells.r1 : range.r1;
			return new Asc.Range(col, row, col, row);
		});
	}
	// The errors that are ignored belong to the cells. Everything else is about the sheet where it is
	function moveIgnoredErrors(ws, from, offset, wsTo) {
		const moved = {name : "ignoredErrors", attributes : [], children : []};
		const isMoved = function(name) {
			const range = AscCommonExcel.g_oRangeCache.getAscRange(name);
			return !!range && from.containsRange(range);
		};
		setKeptItems(ws, changeItems(ws.keptItems, function(node) {
			const names = "ignoredError" === node.name ? (getAttribute(node, "sqref") || "").split(/\s+/).filter(isMoved) : [];
			if (!names.length)
				return true;
			const copy = {name : node.name, attributes : node.attributes.map(function(item) { return item.slice(); }), children : []};
			setAttribute(copy, "sqref", names.map(function(name) {
				const range = AscCommonExcel.g_oRangeCache.getAscRange(name).clone();
				range.setOffset(offset);
				return range.getName();
			}).join(" "));
			moved.children.push(copy);
			const rest = getAttribute(node, "sqref").split(/\s+/).filter(function(name) { return name && !isMoved(name); });
			setAttribute(node, "sqref", rest.join(" "));
			return rest.length > 0;
		}));
		if (!moved.children.length)
			return;
		const items = wsTo.keptItems ? readItems(wsTo.keptItems) : [];
		const index = items.findIndex(function(xml) { return /^<ignoredErrors[\s>]/.test(xml); });
		const tree = -1 === index ? {children : [moved]} : parse(items[index]);
		if (-1 !== index) {
			// Its extensions are the last
			const errors = tree.children[0];
			errors.children.splice.apply(errors.children, [getElements(errors, "ignoredError").length, 0].concat(moved.children));
		}
		items.splice(-1 === index ? items.length : index, 1, toXml(tree));
		setKeptItems(wsTo, writeItems(items));
	}
	/** Cells were moved to another place in the same sheet or in another one */
	function move(ws, from, copy, offset, wsTo) {
		const workbook = ws.workbook;
		if (copy || !workbook.isShiftingAll())
			return;
		if (wsTo && wsTo !== ws) {
			moveIgnoredErrors(ws, from, offset, wsTo);
			return;
		}
		changeSheet(ws, function(cells, first) {
			if (!first && from.containsRange(cells))
				cells.setOffset(offset);
			return cells;
		});
	}
	/** Called for undo too, with the names swapped */
	function renameSheet(workbook, from, to) {
		workbook.aWorksheets.forEach(function(sheet) {
			if (sheet.workbook !== workbook)
				return;
			sheet.keptItems = changeItems(sheet.keptItems, function(node) {
				if (isDataOf(node, from))
					setAttribute(node, "sheet", encode(to));
				return true;
			});
		});
	}

	/**
	 * What only the file knows, for a copy of a sheet. Nothing for the history: others make the same copy
	 * @param from {AscCommonExcel.Worksheet}
	 * @param to {AscCommonExcel.Worksheet}
	 */
	function copySheet(from, to) {
		const isSameWorkbook = from.workbook === to.workbook;
		if (from.keptItems) {
			to.keptItems = writeItems(readItems(from.keptItems).filter(function(xml) {
				// A page is published from one sheet. The names of custom views and the sheets with the data to
				// consolidate are in the workbook
				return !/^<webPublishItems[\s>]/.test(xml) && (isSameWorkbook || !/^<(?:customSheetViews|dataConsolidate)[\s>]/.test(xml));
			}));
		}
		to.sortState = from.sortState ? from.sortState.clone() : null;
		// The pictures are files of the workbook, see copyPictures
		if (!isSameWorkbook)
			return;
		to.picture = from.picture;
		to.legacyDrawingHF = from.legacyDrawingHF ? from.legacyDrawingHF.clone(to) : null;
	}

	/**
	 * The background and the pictures in the header and footer of a sheet from another workbook. They were downloaded
	 * for this workbook, so others need their new names
	 * @param from {AscCommonExcel.Worksheet}
	 * @param to {AscCommonExcel.Worksheet}
	 */
	function copyPictures(from, to) {
		if (from.workbook === to.workbook)
			return;
		if (from.picture) {
			AscCommon.History.Add(AscCommonExcel.g_oUndoRedoWorksheet, AscCH.historyitem_Worksheet_ChangePicture, to.getId(), null,
				new AscCommonExcel.UndoRedoData_FromTo("", from.picture));
			to.picture = from.picture;
		}
		const drawings = from.legacyDrawingHF ? from.legacyDrawingHF.drawings : [];
		// The last one that is added comes first
		drawings.slice().reverse().forEach(function(drawing) {
			if (!drawing.graphicObject)
				return;
			const copy = new AscCommonExcel.CLegacyDrawingHFDrawing();
			copy.id = drawing.id;
			copy.graphicObject = drawing.graphicObject.copy(undefined);
			copy.graphicObject.setWorksheet(to);
			if (!to.legacyDrawingHF)
				to.legacyDrawingHF = new AscCommonExcel.CLegacyDrawingHF(to);
			to.legacyDrawingHF.changePicture(null, copy, true);
		});
	}
	/**
	 * The background of a sheet that is read for another workbook is downloaded like the pictures of its drawings
	 * @param ws {AscCommonExcel.Worksheet}
	 */
	function collectPicture(ws) {
		const reader = AscCommon.pptx_content_loader.Reader;
		if (!reader || !reader.IsUseFullUrl)
			return;
		const local = AscCommon.g_oDocumentUrls.getImageLocal(ws.picture);
		if (local) {
			ws.picture = local;
			return;
		}
		reader.RebuildImages.push({
			Url            : ws.picture,
			AdditionalUrls : [],
			SetUrl         : function(url) {
				ws.picture = "error" === url ? null : url;
			}
		});
	}

	// The history items of this file. Wrapped, so that the methods with all other types don't grow
	function isOwnType(type) {
		return AscCH.historyitem_Worksheet_ChangeKeptItems === type || AscCH.historyitem_Worksheet_ChangePicture === type;
	}
	const history = AscCommonExcel.UndoRedoWoorksheet.prototype;
	const undoRedo = history.UndoRedo;
	history.UndoRedo = function(type, data, sheetId, isUndo) {
		if (!isOwnType(type))
			return undoRedo.apply(this, arguments);
		const ws = this.wb.getWorksheetById(sheetId);
		const value = isUndo ? data.from : data.to;
		if (ws && AscCH.historyitem_Worksheet_ChangePicture === type)
			ws.picture = value || null;
		else if (ws)
			ws.keptItems = fromText(value);
	};
	const createReverseChange = history.CreateReverseChangeSpreadsheet;
	history.CreateReverseChangeSpreadsheet = function(toClass, type, sheetId, range, data, localChange) {
		if (!isOwnType(type))
			return createReverseChange.apply(this, arguments);
		return new AscCommonExcel.UndoRedoItemSerializable(toClass, type, sheetId, range, data.CreateReverseChangeSpreadsheet(), localChange);
	};

	window['AscCommonExcel'] = window['AscCommonExcel'] || {};
	window['AscCommonExcel'].KeptItems = {
		shift       : shift,
		move        : move,
		renameSheet : renameSheet,
		copySheet   : copySheet,
		read        : readItems,
		write       : writeItems,
		fromText    : fromText,
		copyPictures   : copyPictures,
		collectPicture : collectPicture
	};
})(window);
