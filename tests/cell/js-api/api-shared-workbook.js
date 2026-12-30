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
		[AscFormat.DrawingArea.prototype, "drawSelection", function () {}],
		[AscFormat.CChartSpace.prototype, "recalculate", function () {}],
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

	const A_CHART = "'Sheet1'!$A$10:$C$12";

	/** Where everything on the sheet is: a comment on B5, a rule on C5, a chart of A10:C12 and frozen rows */
	const prepare = function (sheet)
	{
		const api = AscTest.Editor;
		const view = api.wb.getWorksheetById(sheet.worksheet.getId());
		const loader = api.ImageLoader;
		api.ImageLoader = {LoadImagesWithCallback : function () {}};
		view.drawingGraphicCtx = {getPPIX : function () { return 96; }, getPPIY : function () { return 96; }};
		view.objectRender = new AscFormat.DrawingObjects();
		view.objectRender.init(view);
		view.objectRender.showDrawingObjects = function () {};
		api.ImageLoader = loader;
		run(fill.bind(null, sheet));
	};
	const fill = function (sheet)
	{
		sheet.GetRange("B5").AddComment("Remark", "Anna");
		sheet.GetRange("C5").GetValidation().Add("xlValidateList", "xlValidAlertStop", "xlBetween", "a,b");
		sheet.GetRange("A10:C10").SetValue("head");
		sheet.GetRange("A11:C12").SetValue("7");
		sheet.AddChart(A_CHART.replace("Sheet1", sheet.GetName()), false, "bar", 2, 60 * 36000, 50 * 36000, 8, 0, 14, 0);
	};
	const getPlaces = function (sheet)
	{
		const model = sheet.worksheet;
		const chart = model.Drawings[0];
		return {
			comment : model.aComments.map(function (comment) { return [comment.nCol, comment.nRow].join(); }).join(" "),
			rule    : model.dataValidations.elems.map(function (rule) { return rule.ranges.map(function (range) { return range.getName(); }).join(); }).join(" "),
			chart   : [chart.from.col, chart.from.row].join(),
			data    : chart.graphicObject.getAllSeries().map(function (series) { return series.val.numRef.f.replace(/^[^!]*!/, "").replace(/[$]/g, ""); }).join(" "),
			names   : chart.graphicObject.getAllSeries().map(function (series) { return series.tx.strRef.f.replace(/^[^!]*!/, "").replace(/[$]/g, ""); }).join(" ")
		};
	};

	QUnit.test("What lies on the cells moves with them", function (assert)
	{
		const start = {comment : "1,4", rule : "C5", chart : "8,14", data : "A11:A12 B11:B12 C11:C12", names : "A10 B10 C10"};
		const with_ = function (changes) { return Object.assign({}, start, changes); };
		prepare(other);
		assert.deepEqual(getPlaces(other), start, "At first");

		const check = function (name, script, expected)
		{
			const answer = run(function () { script(other); });
			assert.deepEqual(getPlaces(other), with_(expected), name);
			assert.deepEqual([answer.value, answer.askedByCalls], [true, 0], name + ": the script is kept");
			AscCommon.History.Undo();
			assert.deepEqual(getPlaces(other), start, name + ", undone");
		};
		check("A row", function (sheet) { sheet.GetRange("2:2").Insert("down"); },
			{comment : "1,5", rule : "C6", chart : "8,15", data : "A12:A13 B12:B13 C12:C13", names : "A11 B11 C11"});
		check("A row within the data", function (sheet) { sheet.GetRange("12:12").Insert("down"); },
			{chart : "8,15", data : "A11:A13 B11:B13 C11:C13"});
		check("Cells down", function (sheet) { sheet.GetRange("B2:C2").Insert("down"); },
			{comment : "1,5", rule : "C6", data : "A11:A12 B12:B13 C12:C13", names : "A10 B11 C11"});
		check("Cells to the right", function (sheet) { sheet.GetRange("A5").Insert("right"); },
			{comment : "2,4", rule : "D5"});
		check("A column", function (sheet) { sheet.GetRange("A:A").Insert("right"); },
			{comment : "2,4", rule : "D5", chart : "9,14", data : "B11:B12 C11:C12 D11:D12", names : "B10 C10 D10"});
		check("Without a row", function (sheet) { sheet.GetRange("2:2").Delete("up"); },
			{comment : "1,3", rule : "C4", chart : "8,13", data : "A10:A11 B10:B11 C10:C11", names : "A9 B9 C9"});
		check("Without a row of the data", function (sheet) { sheet.GetRange("12:12").Delete("up"); },
			{chart : "8,13", data : "A11 B11 C11"});
		check("Without cells", function (sheet) { sheet.GetRange("B2:C2").Delete("up"); },
			{comment : "1,3", rule : "C4", data : "A11:A12 B10:B11 C10:C11", names : "A10 B9 C9"});
		check("Without a series", function (sheet) { sheet.GetRange("B:B").Delete("left"); },
			{comment : "", rule : "B5", chart : "7,14", data : "A11:A12 #REF! B11:B12", names : "A10 #REF! B10"});
	});

	QUnit.test("Rows inserted by hand with one cell selected", function (assert)
	{
		prepare(other);
		const sheet = other.worksheet;
		sheet.shiftDataValidation(true, Asc.c_oAscInsertOptions.InsertRows, new Asc.Range(0, 1, 0, 1), true);
		sheet.insertRowsBefore(1, 1);
		const places = getPlaces(other);
		assert.deepEqual([places.rule, places.data], ["C6", "A12:A13 B12:B13 C12:C13"], "Everything in the other columns moves too");
	});

	QUnit.test("Charts of a name and of another sheet", function (assert)
	{
		prepare(other);
		const series = other.worksheet.Drawings[0].graphicObject.getAllSeries();
		AscTest.JsApi.AddDefName("Chart_data", "Other!$B$11:$B$12");
		series[1].val.numRef.setF("Other!Chart_data");
		run(function () { first.GetRange("1:1").Insert("down"); });
		assert.strictEqual(getPlaces(other).data, "A11:A12 Chart_data C11:C12", "Rows of another sheet change nothing");
		run(function () { first.GetRange("1:1").Delete("up"); });
		run(function () { other.GetRange("1:1").Insert("down"); });
		assert.strictEqual(getPlaces(other).data, "A12:A13 Chart_data C12:C13", "The name stays in the chart");
		AscTest.JsApi.GetDefName("Chart_data").Delete();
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
