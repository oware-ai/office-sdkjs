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

$(function () {
	
	let logicDocument = AscTest.CreateLogicDocument();
	
	const charWidth = AscTest.CharWidth * AscTest.FontSize;
	
	const L_FIELD = 20 * charWidth;
	const R_FIELD = 30 * charWidth;
	const PAGE_W  = 150 * charWidth;

	
	function addFlowImageToParagraph(p, w, h, x, y)
	{
		let d = AscTest.CreateImage(w, h);
		let run = new AscWord.CRun();
		p.AddToContent(0, run);
		run.AddToContent(0, d);
		
		d.Set_DrawingType(drawing_Anchor);
		d.Set_Distance(0, 0, 0, 0);
		d.Set_WrappingType(WRAPPING_TYPE_SQUARE);
		d.Set_PositionH(Asc.c_oAscRelativeFromH.Page, false, x);
		d.Set_PositionV(Asc.c_oAscRelativeFromV.Page, false, y);
		return d;
	}
	
	function initDocument()
	{
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, AscTest.CreateParagraph());
		
		let sectPr = AscTest.GetFinalSection();
		sectPr.SetPageSize(PAGE_W, 1000);
		sectPr.SetPageMargins(L_FIELD, 50, R_FIELD, 50);
	}
	
	function checkText(assert, para, lines)
	{
		assert.strictEqual(para.getLineCount(), lines.length, "Check number of lines");
		
		for (let i = 0, lineCount = Math.min(lines.length, para.GetLinesCount()); i < lineCount; ++i)
		{
			assert.strictEqual(para.getRangeCount(i), lines[i].length, "Check number of ranges in " + (i + 1) + " line");
			for (let j = 0, rangeCount = Math.min(lines[i].length, para.getRangeCount(i)); j < rangeCount; ++j)
			{
				assert.strictEqual(para.getTextInLineRange(i, j), lines[i][j], "Check text in range " + j);
			}
		}
	}
	function checkRangeBounds(assert, para, lines)
	{
		for (let i = 0, lineCount = Math.min(lines.length, para.GetLinesCount()); i < lineCount; ++i)
		{
			for (let j = 0, rangeCount = Math.min(lines[i].length, para.getRangeCount(i)); j < rangeCount; ++j)
			{
				let range = para.getRange(i, j);
				assert.close(range.X, lines[i][j][0], 0.001, "Check x for " + j + "range");
				assert.close(range.XEnd, lines[i][j][1], 0.001, "Check x for " + j + "range");
			}
		}
	}
	
	QUnit.module("Test paragraph wrap", {
		beforeEach : function()
		{
			initDocument();
			AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
		}
	});
	
	QUnit.test("Test simple wrap", function(assert)
	{
		let imageX0 = 45 * charWidth;
		let imageX1 = imageX0 + 30 * charWidth;
		let imageY0 = 40;
		let imageY1 = imageY0 + 50;
		
		let p1 = logicDocument.GetElement(0);
		
		let p2 = AscTest.CreateParagraph();
		
		logicDocument.AddToContent(0, p2);
		
		addFlowImageToParagraph(p2, imageX1 - imageX0, imageY1 - imageY0, imageX0, imageY0);
		
		AscTest.AddTextToParagraph(p1, "VeryLongWord The quick brown fox jumps over the lazy dog");
		AscTest.Recalculate();
		
		checkText(assert, p1, [
			["VeryLongWord The quick ", "brown fox jumps over the lazy dog\r\n"]
		]);
		checkRangeBounds(assert, p1, [
			[[L_FIELD, imageX0], [imageX1, PAGE_W - R_FIELD]]
		]);
		
		// Check ranges order for RTL paragraph
		p1.SetParagraphBidi(true);
		AscTest.Recalculate();
		checkText(assert, p1, [
			["VeryLongWord The quick brown fox jumps over ", "the lazy dog\r\n"]
		]);
		checkRangeBounds(assert, p1, [
			[[imageX1, PAGE_W - R_FIELD], [L_FIELD, imageX0]]
		]);
	});
	
	QUnit.test("Test the first line indent", function(assert)
	{
		let imageX0   = 45 * charWidth;
		let imageX1   = imageX0 + 10 * charWidth;
		let imageY0   = 40;
		let imageY1   = 90;
		let firstLine = 5 * charWidth;
		let leftInd   = 5 * charWidth;
		let rightInd  = 0;
		
		let text = "VeryLongWord The quick brown fox jumps over the lazy dog. The quick brown fox jumps over the lazy dog.";
		
		function initParagraphWithImage()
		{
			initDocument();
			
			let p1 = logicDocument.GetElement(0);
			let p2 = AscTest.CreateParagraph();
			logicDocument.AddToContent(0, p2);
			
			addFlowImageToParagraph(p2, imageX1 - imageX0, imageY1 - imageY0, imageX0, imageY0);
			
			p1.SetParagraphIndent({FirstLine : firstLine, Left : leftInd, Right : rightInd});
			p1.SetParagraphSpacing({Line : 1, LineRule : Asc.linerule_Auto, Before : 0, After : 0});
			AscTest.AddTextToParagraph(p1, text);
			AscTest.Recalculate();
			return p1;
		}
		
		function test(textLines, ranges)
		{
			let p = initParagraphWithImage();
			checkText(assert, p, textLines);
			checkRangeBounds(assert, p, ranges);
		}
		
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word15);
		
		// Simple situation
		test([
			["VeryLongWord ", "The quick brown fox jumps over the lazy dog. The quick brown fox "],
			["jumps over the lazy ", "dog.\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1, PAGE_W - R_FIELD]],
			[[L_FIELD + leftInd, imageX0], [imageX1, PAGE_W - R_FIELD]]
		]);
		
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word14);
		
		text = "VeryLongWord The quick brown fox jumps over the lazy dog. The quick brown fox jumps over the lazy dog. The quick brown fox jumps over the lazy dog.";
		
		firstLine = 5 * charWidth;
		leftInd   = 15 * charWidth;
		test([
			["", "VeryLongWord The quick brown fox jumps over the lazy dog. "],
			["The quick ", "brown fox jumps over the lazy dog. The quick brown fox jumps over "],
			["the lazy dog.\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + firstLine, PAGE_W - R_FIELD]],
			[[L_FIELD + leftInd, imageX0], [imageX1, PAGE_W - R_FIELD]],
			[[L_FIELD + leftInd, PAGE_W - R_FIELD]]
		]);
		
		firstLine = 15 * charWidth;
		leftInd   = 0;
		test([
			["", "VeryLongWord The quick brown fox jumps over the "],
			["lazy dog. The quick brown ", "fox jumps over the lazy dog. The quick brown fox jumps over the "],
			["lazy dog.\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + firstLine, PAGE_W - R_FIELD]],
			[[L_FIELD + leftInd, imageX0], [imageX1, PAGE_W - R_FIELD]],
			[[L_FIELD + leftInd, PAGE_W - R_FIELD]]
		]);
		
		
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word15);
		
		firstLine = 5 * charWidth;
		leftInd   = 15 * charWidth;
		test([
			["", "VeryLongWord The quick brown fox jumps over the lazy dog. "],
			["The quick ", "brown fox jumps over the lazy dog. The quick brown fox jumps over "],
			["the lazy dog.\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + firstLine, PAGE_W - R_FIELD]],
			[[L_FIELD + leftInd, imageX0], [imageX1, PAGE_W - R_FIELD]],
			[[L_FIELD + leftInd, PAGE_W - R_FIELD]]
		]);
		
		
		// Check the indentation when the first range is empty
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word14);
		
		firstLine = 0;
		leftInd   = 0;
		text      = "VeryLongLongLongLongLongLongLongWord"
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + firstLine, PAGE_W - R_FIELD]]
		]);
		
		firstLine = 10 * charWidth;
		leftInd   = 0;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + firstLine, PAGE_W - R_FIELD]]
		]);
		
		firstLine = 10 * charWidth;
		leftInd   = 10 * charWidth;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + firstLine, PAGE_W - R_FIELD]]
		]);
		
		firstLine = -5 * charWidth;
		leftInd   = 10 * charWidth;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + leftInd + firstLine, PAGE_W - R_FIELD]]
		]);
		
		firstLine = -15 * charWidth;
		leftInd   = 10 * charWidth;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + leftInd + firstLine, PAGE_W - R_FIELD]]
		]);
		
		firstLine = -5 * charWidth;
		leftInd   = 10 * charWidth;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + leftInd + firstLine, PAGE_W - R_FIELD]]
		]);
		
		firstLine = 0;
		leftInd   = 10 * charWidth;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1, PAGE_W - R_FIELD]]
		]);

		// Check the indentation when the first range is empty
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Word15);
		
		firstLine = 0;
		leftInd   = 0;
		text      = "VeryLongLongLongLongLongLongLongWord"
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + Math.max(0, firstLine), PAGE_W - R_FIELD]]
		]);
		
		firstLine = 10 * charWidth;
		leftInd   = 0;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + Math.max(0, firstLine), PAGE_W - R_FIELD]]
		]);
		
		firstLine = 10 * charWidth;
		leftInd   = 10 * charWidth;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + Math.max(0, firstLine), PAGE_W - R_FIELD]]
		]);
		
		firstLine = -5 * charWidth;
		leftInd   = 10 * charWidth;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + Math.max(0, firstLine), PAGE_W - R_FIELD]]
		]);
		
		firstLine = -15 * charWidth;
		leftInd   = 10 * charWidth;
		test([
			["", "VeryLongLongLongLongLongLongLongWord\r\n"],
		], [
			[[L_FIELD + firstLine + leftInd, imageX0], [imageX1 + Math.max(0, firstLine), PAGE_W - R_FIELD]]
		]);
		
		AscTest.SetCompatibilityMode(AscCommon.document_compatibility_mode_Current);
		
	});

	QUnit.test("Test text on one side of a drawing", function(assert)
	{
		// The values of wrapText in the file
		const BOTH = 0, LARGEST = 1, LEFT = 2, RIGHT = 3;
		const LEFT_FIELD  = L_FIELD;
		const RIGHT_FIELD = PAGE_W - R_FIELD;
		const text = "The quick brown fox jumps over the lazy dog";

		// x0, x1: of the drawing in characters. Returns the parts of the first line that have text
		function getRanges(x0, x1, side, type)
		{
			initDocument();
			const p = logicDocument.GetElement(0);
			AscTest.AddTextToParagraph(p, text);
			const drawing = addFlowImageToParagraph(p, (x1 - x0) * charWidth, 50, x0 * charWidth, 40);
			drawing.Set_WrappingType(type || WRAPPING_TYPE_SQUARE);
			drawing.SetWrapText(side);
			drawing.wrappingPolygon.setEdited(true);
			drawing.wrappingPolygon.setArrRelPoints([{x : 0, y : 0}, {x : 0, y : 21600}, {x : 21600, y : 21600}, {x : 21600, y : 0}]);
			AscTest.Recalculate();
			const res = [];
			for (let i = 0; i < p.getRangeCount(0); ++i)
			{
				const range = p.getRange(0, i);
				if (range.XEnd - range.X > 0.001)
					res.push([range.X, range.XEnd]);
			}
			return res;
		}
		function check(x0, x1, side, expected, message, type)
		{
			const ranges = getRanges(x0, x1, side, type);
			assert.strictEqual(ranges.length, expected.length, message);
			expected.forEach(function(range, index)
			{
				assert.close(ranges[index] && ranges[index][0], range[0], 0.001, message + ", start");
				assert.close(ranges[index] && ranges[index][1], range[1], 0.001, message + ", end");
			});
		}
		const left  = x => [LEFT_FIELD, x * charWidth];
		const right = x => [x * charWidth, RIGHT_FIELD];

		check(60, 75, BOTH, [left(60), right(75)], "Both sides");
		check(60, 75, undefined, [left(60), right(75)], "Not in the file");
		[WRAPPING_TYPE_SQUARE, WRAPPING_TYPE_TIGHT, WRAPPING_TYPE_THROUGH].forEach(function(type)
		{
			check(60, 75, LEFT, [left(60)], "Left, type " + type, type);
			check(60, 75, RIGHT, [right(75)], "Right, type " + type, type);
			check(60, 75, LARGEST, [right(75)], "Largest is right, type " + type, type);
			check(80, 95, LARGEST, [left(80)], "Largest is left, type " + type, type);
		});
		check(60, 80, LARGEST, [right(80)], "Both are the same");
		check(60 + 1e-5, 80 + 1e-5, LARGEST, [right(80 + 1e-5)], "Both are the same except for rounding");
		check(0, 10, RIGHT, [[LEFT_FIELD, RIGHT_FIELD]], "Outside of the text on the left");
		check(130, 140, RIGHT, [[LEFT_FIELD, RIGHT_FIELD]], "Outside of the text on the right");

		const free = getRanges(0, 10, BOTH);
		const pushed = getRanges(20, 35, LEFT);
		assert.deepEqual(pushed, free, "No room on the left: the whole line");
	});
});
