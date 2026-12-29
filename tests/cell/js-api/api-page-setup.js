/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function (window)
{
	const Api = AscBuilder.Cell.Api;
	let activeSheet = null;
	let sheets      = [];

	function addSheet()
	{
		const sheet = AscTest.JsApi.AddSheet("Setup" + (sheets.length + 1));
		sheets.push(sheet);
		return sheet;
	}

	QUnit.module("Page setup, styles, groups and protection", {
		beforeEach : function()
		{
			activeSheet = AscTest.JsApi.GetActiveSheet();
		},
		afterEach : function()
		{
			activeSheet.SetActive();
			sheets.forEach(function(sheet)
			{
				sheet.Delete();
			});
			sheets = [];
		}
	});

	QUnit.test("Header and footer", function (assert)
	{
		const sheet = addSheet();
		assert.deepEqual(sheet.GetHeader(), ["", "", ""], "Nothing at first");

		assert.strictEqual(sheet.SetHeader("&A", "R&&D \"Left\"", "&\"Calibri,Regular\"&B&P"), true);
		assert.deepEqual(sheet.GetHeader(), ["&A", "R&&D \"Left\"", "&\"Calibri,Regular\"&B&P"], "Header");
		assert.strictEqual(sheet.worksheet.headerFooter.getOddHeader().getStr(),
			"&L&A&CR&&D \"Left\"&R&\"Calibri,Regular\"&B&P", "As in the file");
		assert.deepEqual(sheet.GetFooter(), ["", "", ""], "The footer is not touched");

		sheet.SetFooter("", "First", "", "first");
		sheet.SetFooter(undefined, undefined, "Even", "even");
		assert.deepEqual(sheet.GetFooter("first"), ["", "First", ""], "First page");
		assert.deepEqual(sheet.GetFooter("even"), ["", "", "Even"], "Even pages");
		assert.strictEqual(sheet.worksheet.headerFooter.getDifferentFirst(), true, "The first page differs");
		assert.strictEqual(sheet.worksheet.headerFooter.getDifferentOddEven(), true, "The even pages differ");

		sheet.SetHeader();
		assert.strictEqual(sheet.worksheet.headerFooter.getOddHeader(), null, "Removed");
		assert.strictEqual(sheet.SetHeader("A", "", "", "last"), false, "Unknown pages");
		assert.deepEqual(sheet.GetHeader("last"), ["", "", ""], "Unknown pages");
	});

	QUnit.test("A range from two corners", function (assert)
	{
		const sheet = addSheet();
		assert.strictEqual(sheet.GetRange("A1:C1", "B5").GetAddress(false, false), "A1:C5");
	});

	QUnit.test("Print area", function (assert)
	{
		const sheet = addSheet();
		const name  = sheet.GetName();
		assert.strictEqual(sheet.GetPrintArea(), "", "The whole sheet at first");
		assert.strictEqual(sheet.SetPrintArea("A1:C10"), true);
		assert.strictEqual(sheet.GetPrintArea(), name + "!$A$1:$C$10");
		assert.strictEqual(sheet.SetPrintArea("B2:C4, E1:F9"), true);
		assert.strictEqual(sheet.GetPrintArea(), name + "!$B$2:$C$4," + name + "!$E$1:$F$9", "Two areas replace the old one");
		assert.strictEqual(sheet.SetPrintArea("no range"), false);
		assert.strictEqual(sheet.GetPrintArea(), name + "!$B$2:$C$4," + name + "!$E$1:$F$9", "Kept after a wrong range");
		assert.strictEqual(addSheet().GetPrintArea(), "", "Only for its own sheet");
		assert.strictEqual(sheet.SetPrintArea(null), true);
		assert.strictEqual(sheet.GetPrintArea(), "", "Removed");
	});

	QUnit.test("Cell styles", function (assert)
	{
		const sheet = addSheet();
		const range = sheet.GetRange("A1:B2");
		const names = Api.GetCellStyles();
		assert.ok(names.indexOf("Normal") !== -1 && names.indexOf("Heading 1") !== -1, "Built-in styles");
		assert.strictEqual(names.length, new Set(names).size, "Every name once");
		assert.strictEqual(range.GetStyle(), "Normal");
		assert.strictEqual(range.SetStyle("Heading 1"), true);
		assert.strictEqual(sheet.GetRange("B2").GetStyle(), "Heading 1");
		assert.strictEqual(sheet.GetRange("B2").range.getFont().getBold(), true, "Looks like the style");
		assert.strictEqual(range.SetStyle("No such style"), false);
		range.Style = "Good";
		assert.strictEqual(range.Style, "Good", "Property");
		Api.private_GetRange(sheet.GetRange("F1").range, [sheet.GetRange("D1").range, sheet.GetRange("F1").range]).SetStyle("Bad");
		assert.strictEqual(sheet.GetRange("D1").GetStyle(), "Bad", "Every area");
		assert.strictEqual(sheet.GetRange("F1").GetStyle(), "Bad", "Every area");
	});

	QUnit.test("Groups of rows and columns", function (assert)
	{
		const sheet = addSheet();
		assert.strictEqual(sheet.GetRows("2:5").Group(), true);
		assert.strictEqual(sheet.GetRows("3:4").Group(), true);
		assert.deepEqual(["1:1", "2:2", "3:3", "5:5", "6:6"].map(function (rows)
		{
			return sheet.GetRows(rows).GetOutlineLevel();
		}), [0, 1, 2, 1, 0], "Rows");
		assert.strictEqual(sheet.GetRows("3:4").Ungroup(), true);
		assert.strictEqual(sheet.GetRows("3:3").GetOutlineLevel(), 1, "One level less");

		assert.strictEqual(sheet.GetCols("B:C").Group(), true);
		assert.strictEqual(sheet.GetCols("C:C").GetOutlineLevel(), 1, "Column");
		assert.strictEqual(sheet.GetCols("D:D").GetOutlineLevel(), 0, "Next column");
		assert.strictEqual(sheet.GetRange("A1:B2").Group(), false, "Not entire rows or columns");
	});

	QUnit.test("Protection", function (assert)
	{
		const sheet = addSheet();
		assert.strictEqual(sheet.IsProtected(), false);
		assert.strictEqual(sheet.Unprotect(), true, "Nothing to remove");
		assert.strictEqual(sheet.Protect({"FormatCells": true, "SelectLockedCells": false}), true);
		assert.strictEqual(sheet.IsProtected(), true);
		assert.strictEqual(sheet.Protect(), false, "Protected already");

		const protection = sheet.worksheet.sheetProtection;
		assert.strictEqual(protection.getFormatCells(), false, "Formatting is allowed");
		assert.strictEqual(protection.getSort(), true, "Sorting is not");
		assert.strictEqual(protection.getSelectLockedCells(), true, "Selecting locked cells is not");
		assert.strictEqual(protection.getSelectUnlockedCells(), false, "Selecting other cells is");
		assert.strictEqual(sheet.GetRows("2:5").Group(), false, "No groups on a protected sheet");

		assert.strictEqual(sheet.Unprotect(), true);
		assert.strictEqual(sheet.IsProtected(), false);

		sheet.Protect();
		sheet.worksheet.sheetProtection.setPasswordXL("CC1A");
		assert.strictEqual(sheet.Unprotect(), false, "A password can't be passed by");
		assert.strictEqual(sheet.IsProtected(), true);
		sheet.worksheet.sheetProtection = null;
	});
})(window);
