/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function (window)
{
	const proto = AscCommonExcel.CCellCommentator.prototype;
	const drawn = {ascCvtRatio : proto.ascCvtRatio, drawCommentCells : proto.drawCommentCells, isLockedComment : proto.isLockedComment};
	let events, plugins, activeSheet, commentator;

	const take = function ()
	{
		return events.splice(0).map(function (event)
		{
			return event[1]["Data"] ? [event[0], event[1]["Id"], event[1]["Data"]["Text"]] : [event[0], event[1]["Id"]];
		});
	};
	const addSheet = function (name)
	{
		const sheet = AscTest.JsApi.AddSheet(name);
		Asc.editor.wb.cellCommentator = Asc.editor.wb.getWorksheet(sheet.GetIndex()).cellCommentator;
		return sheet;
	};
	const getId = function (sheet, index)
	{
		return sheet.worksheet.aComments[index || 0].asc_getId();
	};

	QUnit.module("Plugins hear about comments", {
		beforeEach : function ()
		{
			events  = [];
			plugins = window.g_asc_plugins;
			window.g_asc_plugins = {onPluginEvent : function (name, data) { events.push([name, data]); }};
			activeSheet = AscTest.JsApi.GetActiveSheet();
			commentator = Asc.editor.wb.cellCommentator;
			// Nothing is drawn here
			proto.ascCvtRatio      = function () { return 1; };
			proto.drawCommentCells = function () {};
			proto.isLockedComment  = function (comment, callback) { callback(true); };
		},
		afterEach : function ()
		{
			window.g_asc_plugins = plugins;
			Object.assign(proto, drawn);
			Asc.editor.wb.cellCommentator = commentator;
			activeSheet.SetActive();
		}
	});

	QUnit.test("Add, change, delete, undo and redo", function (assert)
	{
		const sheet   = addSheet("Events 1");
		const comment = sheet.GetRange("B2").AddComment("First", "Anna");
		const id      = getId(sheet);
		assert.deepEqual(take(), [["onAddComment", id, "First"]], "Added");

		comment.SetText("Second");
		assert.deepEqual(take(), [["onChangeCommentData", id, "Second"]], "Changed");
		comment.AddReply("Yes", "Bo");
		assert.strictEqual(events[0][1]["Data"]["Replies"].length, 1, "The reply is in the data");
		assert.deepEqual(take(), [["onChangeCommentData", id, "Second"]], "Reply");
		comment.SetSolved(true);
		assert.strictEqual(events[0][1]["Data"]["Solved"], true, "Resolved in the data");
		assert.deepEqual(take(), [["onChangeCommentData", id, "Second"]], "Resolved");

		AscCommon.History.Create_NewPoint();
		comment.Delete();
		assert.deepEqual(take(), [["onRemoveComment", id]], "Deleted");
		AscCommon.History.Undo();
		assert.deepEqual(take(), [["onAddComment", id, "Second"]], "Back after undo");
		AscCommon.History.Redo();
		assert.deepEqual(take(), [["onRemoveComment", id]], "Away after redo");
		sheet.Delete();
	});

	QUnit.test("Comments that go with their row or sheet", function (assert)
	{
		const sheet = addSheet("Events 2");
		sheet.GetRange("A3").AddComment("In row 3", "Anna");
		sheet.GetRange("A5").AddComment("In row 5", "Anna");
		const row3 = getId(sheet, 0), row5 = getId(sheet, 1);
		take();

		sheet.GetRange("3:3").Delete("up");
		assert.deepEqual(take(), [["onRemoveComment", row3]], "Only the comment in the deleted row");

		sheet.Delete();
		assert.deepEqual(take(), [["onRemoveComment", row5]], "The sheet is deleted");
	});
})(window);
