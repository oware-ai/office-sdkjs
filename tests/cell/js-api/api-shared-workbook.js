/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function (window)
{
	const commentProto = AscCommonExcel.CCellCommentator.prototype;
	const viewProto = AscCommonExcel.WorksheetView.prototype;
	const stubs = [
		[commentProto, "ascCvtRatio", function () { return 1; }],
		[commentProto, "drawCommentCells", function () {}],
		[viewProto, "_updateFreezePane", function (col, row) { frozen.push([this.model.getName(), col, row]); }]
	];
	let kept, frozen, asked, trigger, useType, first, other;

	/** Runs a script while another person is in the workbook; the server answers after the script has ended */
	const run = function (script)
	{
		const api = AscTest.Editor;
		if (!api.canRunBuilderScript())
			return null;
		const askedDuring = asked.length;
		script();
		const answer = {askedByCalls : asked.length - askedDuring, value : undefined, askedAtEnd : 0};
		api._onEndBuilderScript(function (result) { answer.value = result; });
		answer.askedAtEnd = asked.length;
		asked.splice(0).forEach(function (callback) { callback({"lock" : true}); });
		return answer;
	};

	QUnit.module("Calls while others are in the workbook", {
		beforeEach : function ()
		{
			const coEditing = AscTest.Editor.collaborativeEditing;
			frozen = [];
			asked  = [];
			kept   = stubs.map(function (stub) { return stub[0][stub[1]]; });
			stubs.forEach(function (stub) { stub[0][stub[1]] = stub[2]; });
			first = AscTest.JsApi.GetActiveSheet();
			other = AscTest.JsApi.AddSheet("Other");
			first.SetActive();
			trigger = coEditing.handlers.trigger;
			coEditing.handlers.trigger = function (name, elements, callback)
			{
				if ("askLock" === name)
					asked.push(callback);
			};
			useType = coEditing.m_nUseType;
			coEditing.m_nUseType = -1;
		},
		afterEach : function ()
		{
			const coEditing = AscTest.Editor.collaborativeEditing;
			coEditing.handlers.trigger = trigger;
			coEditing.m_nUseType = useType;
			stubs.forEach(function (stub, index) { stub[0][stub[1]] = kept[index]; });
			coEditing.m_arrNeedUnlock.length = 0;
			coEditing.m_arrNeedUnlock2.length = 0;
			other.Delete();
			first.SetActive();
		}
	});

	QUnit.test("A comment on a sheet that is not active", function (assert)
	{
		let seen;
		const answer = run(function ()
		{
			const comment = other.GetRange("C3").AddComment("Remark", "Anna");
			comment.AddReply("Answer", "Bo");
			comment.SetSolved(true);
			const now = other.worksheet.aComments[0];
			seen = [now.asc_getRepliesCount(), now.asc_getSolved()];
		});
		assert.deepEqual([seen, answer], [[1, true], {askedByCalls : 0, value : true, askedAtEnd : 1}], "Changed when the calls return");
		assert.strictEqual(first.worksheet.aComments.length, 0, "Nothing on the active sheet");

		AscCommon.History.Undo();
		assert.strictEqual(other.worksheet.aComments.length, 0, "All of it is one step");

		run(function ()
		{
			const comment = other.GetRange("C3").AddComment("Remark", "Anna");
			comment.Delete();
			assert.strictEqual(other.worksheet.aComments.length, 0, "Deleted when the call returns");
		});
	});

	QUnit.test("Frozen panes of a sheet that is not active", function (assert)
	{
		const view = AscTest.Editor.wb.getWorksheetById(other.worksheet.getId());
		run(function ()
		{
			other.GetFreezePanes().FreezeAt(other.GetRange("B2"));
			other.GetFreezePanes().FreezeRows(3);
			other.GetFreezePanes().FreezeColumns(1);
			assert.deepEqual(frozen, [["Other", 2, 2], ["Other", 0, 3], ["Other", 1, 0]], "Done when the calls return");
			frozen = [];
			view.topLeftFrozenCell = {};
			other.GetFreezePanes().Unfreeze();
			assert.deepEqual(frozen, [["Other", 0, 0]], "Unfreeze");
			view.topLeftFrozenCell = null;
		});
	});

	QUnit.test("Names and sheets", function (assert)
	{
		const answer = run(function ()
		{
			AscTest.JsApi.AddDefName("Made_here", "Other!$A$2");
			assert.ok(AscTest.Editor.wbModel.getDefinesNames("Made_here"), "The name is there when the call returns");
			const sheet = AscTest.JsApi.AddSheet("Third");
			assert.ok(sheet && "Third" === sheet.GetName(), "The sheet too");
			sheet.Delete();
			assert.notOk(AscTest.JsApi.GetSheet("Third"), "And it is gone when Delete returns");
		});
		assert.deepEqual(answer, {askedByCalls : 0, value : true, askedAtEnd : 1});
		AscCommon.History.Undo();
		assert.notOk(AscTest.Editor.wbModel.getDefinesNames("Made_here"), "Undone with the script");
	});
})(window);
