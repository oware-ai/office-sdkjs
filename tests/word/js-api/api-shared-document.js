/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function()
{
	const coEditing = AscCommon.CollaborativeEditing;
	const history   = AscCommon.History;
	const api       = AscTest.JsApi;
	let coAuthoring, logicDocument, doc, body, kept, useType;

	const fill = function()
	{
		logicDocument = AscTest.Editor.private_GetLogicDocument();
		doc = api.GetDocument();
		// These are kept from one test to the next
		Object.keys(logicDocument.GetCommentsManager().GetAllComments()).forEach(function(id) { logicDocument.RemoveComment(id); });
		doc.GetFinalSection().SetPageMargins(2000, 2000, 2000, 2000);
		[logicDocument, logicDocument.GetStyles()].forEach(function(object) { object.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeNone, false); });
		["one", "two", "three"].forEach(function(text)
		{
			const paragraph = api.CreateParagraph();
			paragraph.AddText(text);
			doc.Push(paragraph);
		});
		const table = api.CreateTable(2, 2);
		doc.Push(table);
		table.GetCell(0, 0).GetContent().GetElement(0).AddText("cell");

		const control = api.CreateBlockLvlSdt();
		control.SetAlias("Control");
		control.GetContent().GetElement(0).AddText("inside");
		doc.Push(control);

		const shape = api.CreateShape("rect", 36000 * 40, 36000 * 20, api.CreateNoFill(), api.CreateStroke(0, api.CreateNoFill()));
		shape.GetDocContent().GetElement(0).AddText("in the shape");
		const holder = api.CreateParagraph();
		holder.AddDrawing(shape);
		doc.Push(holder);
		doc.AddComment("Remark", "Anna");

		const last = api.CreateParagraph();
		last.AddText("end");
		doc.Push(last);
	};
	const object = {
		one     : function() { return body[0]; },
		two     : function() { return body[1]; },
		table   : function() { return body[3]; },
		cell    : function() { return body[3].GetRow(0).GetCell(0).GetContent().GetElement(0); },
		lastCell: function() { return body[3].GetRow(1).GetCell(1).GetContent().GetElement(0); },
		control : function() { return body[5]; },
		inside  : function() { return body[5].GetElement(0); },
		holder  : function() { return body[7]; },
		drawing : function() { return body[7].GetAllDrawingObjects()[0]; },
		inShape : function() { return object.drawing().GraphicObj.getDocContent().GetElement(0); },
		comment : function() { return Object.values(logicDocument.GetCommentsManager().GetAllComments())[0]; },
		styles  : function() { return logicDocument.GetStyles(); },
		document: function() { return logicDocument; }
	};
	const element = function(index) { return doc.GetElement(index); };
	const drawing = function() { return doc.GetAllShapes()[0]; };

	// What each change locks
	const CASES = {
		"text"                    : [function() { element(1).AddText("!"); }, ["two"]],
		"alignment"               : [function() { element(1).SetJc("center"); }, ["two"]],
		"a removed paragraph"     : [function() { doc.RemoveElement(1); }, ["two"]],
		"a new paragraph"         : [function() { doc.AddElement(1, api.CreateParagraph()); }, []],
		"the colour of a cell"    : [function() { element(3).GetCell(0, 0).SetShd("clear", 1, 2, 3, false); }, ["table"]],
		"text in a cell"          : [function() { element(3).GetCell(0, 0).GetContent().GetElement(0).AddText("!"); }, ["cell"]],
		"a new row"               : [function() { element(3).AddRow(element(3).GetCell(0, 0)); }, ["table"]],
		"a removed row"           : [function() { element(3).RemoveRow(element(3).GetCell(0, 0)); }, ["table", "cell", "*"]],
		"a removed table"         : [function() { element(3).Delete(); }, ["table", "cell", "lastCell", "*"]],
		"a control's name"        : [function() { element(5).SetAlias("Other"); }, ["control"]],
		"text in a control"       : [function() { element(5).GetContent().GetElement(0).AddText("!"); }, ["inside"]],
		"a removed control"       : [function() { element(5).Delete(false); }, ["control", "inside"]],
		"a shape's size"          : [function() { drawing().SetSize(36000 * 50, 36000 * 30); }, ["drawing"]],
		"a shape's fill"          : [function() { drawing().SetFill(api.CreateSolidFill(AscBuilder.Word.Api.CreateRGBColor(1, 2, 3))); }, ["drawing"]],
		"text in a shape"         : [function() { drawing().GetDocContent().GetElement(0).AddText("!"); }, ["inShape", "drawing"]],
		"a removed shape"         : [function() { drawing().Delete(); }, ["holder", "drawing", "*"]],
		"a removed shape's holder": [function() { doc.RemoveElement(7); }, ["holder", "drawing", "*"]],
		"a comment"               : [function() { doc.GetAllComments()[0].SetText("Other"); }, ["comment"]],
		"a removed comment"       : [function() { doc.GetAllComments()[0].Delete(); }, ["comment", "*"]],
		"a style"                 : [function() { doc.GetStyle("Heading 1").GetTextPr().SetBold(true); }, ["styles"]],
		"the margins"             : [function() { doc.GetFinalSection().SetPageMargins(1000, 1000, 1000, 1000); }, ["document"]]
	};
	const getTexts = function()
	{
		return logicDocument.GetAllParagraphs({All : true}).map(function(paragraph) { return paragraph.GetText().trim(); });
	};
	const hold = function(target)
	{
		target.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeOther, false);
		target.Lock.Set_UserId("b");
	};
	const run = function(script, answer)
	{
		const state = {calls : 0, asked : [], onAnswer : null};
		coAuthoring.askLock = function(ids, callback)
		{
			state.asked    = ids;
			state.onAnswer = callback;
		};
		if (!AscWord.startScript(logicDocument))
			return null;
		script();
		AscWord.endScript(logicDocument, function(result, refusal)
		{
			++state.calls;
			state.result  = result;
			state.refusal = refusal;
		});
		state.waited = !state.calls;
		if (state.onAnswer && "wait" !== answer)
			state.onAnswer("refuse" === answer ? {"error" : "locked"} : {"lock" : true});
		return state;
	};
	const getCounts = function() { return [history.Index, logicDocument.GetElementsCount()]; };

	QUnit.module("Scripts while others are in the document", {
		beforeEach : function()
		{
			const editor = AscTest.Editor;
			kept = {
				CoAuthoringApi     : editor.CoAuthoringApi,
				canSendChanges     : editor.canSendChanges,
				getDrawingDocument : editor.getDrawingDocument
			};
			useType = coEditing.m_nUseType;
			["sync_AddComment", "sync_RemoveComment", "sync_ChangeCommentData", "sync_HideComment"].forEach(function(name)
			{
				kept[name]   = editor[name];
				editor[name] = function() {};
			});
			editor.getDrawingDocument = function() { return AscTest.DrawingDocument; };

			fill();
			history.Clear();
			// As when the document is opened, and not made here
			coEditing.m_aNeedUnlock2.splice(0).forEach(function(object) { object.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeNone, false); });
			body = [];
			for (let index = 0; index < logicDocument.GetElementsCount(); ++index)
				body.push(logicDocument.GetElement(index));

			coAuthoring = {getParticipantName : function(id) { return "user " + id; }};
			editor.CoAuthoringApi = coAuthoring;
			editor.canSendChanges = function() { return true; };
			coEditing.m_nUseType  = -1;
			coEditing.Set_GlobalLock(false);
		},
		afterEach : function()
		{
			Object.assign(AscTest.Editor, kept);
			coEditing.m_nUseType = useType;
			coEditing.Set_GlobalLock(false);
			coEditing.m_aNeedUnlock2.length = 0;
		}
	});

	Object.keys(CASES).forEach(function(name)
	{
		QUnit.test("Locks " + name, function(assert)
		{
			const wanted = CASES[name][1];
			const ids    = wanted.filter(function(key) { return "*" !== key; }).map(function(key) { return object[key]().Get_Id(); });
			const state  = run(CASES[name][0]);
			assert.ok(state.result && 1 === state.calls, "The change is kept");
			if (-1 !== wanted.indexOf("*"))
				assert.ok(ids.every(function(id) { return -1 !== state.asked.indexOf(id); }), "Asks for " + wanted.join());
			else
				assert.deepEqual(state.asked.slice().sort(), ids.sort(), "Asks for " + wanted.join());
		});
		CASES[name][1].forEach(function(key)
		{
			if ("*" === key)
				return;
			QUnit.test("Undoes " + name + " if another person holds " + key, function(assert)
			{
				const before = [getTexts(), getCounts()];
				hold(object[key]());
				const state = run(CASES[name][0]);
				assert.deepEqual([state.result, state.calls, state.waited, state.asked], [false, 1, false, []], "Refused at once");
				assert.deepEqual([getTexts(), getCounts()], before, "Nothing is changed");
				assert.notOk(history.Can_Redo(), "And it can't be redone");
				assert.strictEqual(state.refusal["locked"].length, 1, "One thing was locked");
				assert.strictEqual(state.refusal["locked"][0]["user"], "user b", "And by whom: " + JSON.stringify(state.refusal));
			});
		});
	});

	QUnit.test("Tells what was locked", function(assert)
	{
		hold(object.two());
		hold(object.control());
		const state = run(function()
		{
			element(1).AddText(" and more");
			element(5).SetAlias("Other");
		});
		assert.deepEqual(state.refusal, {"error" : "locked", "locked" : [
			{"type" : "paragraph", "id" : object.two().GetId(), "text" : "two", "user" : "user b"},
			{"type" : "contentControl", "id" : object.control().GetId(), "name" : "Control", "user" : "user b"}
		]});
	});
	QUnit.test("Does not lock what it only moved", function(assert)
	{
		hold(object.one());
		const state = run(function()
		{
			const paragraph = logicDocument.GetElement(2);
			logicDocument.RemoveFromContent(2, 1);
			logicDocument.AddToContent(0, paragraph);
		});
		assert.deepEqual([state.result, state.asked], [true, []]);
	});
	QUnit.test("All steps are undone if the server refuses", function(assert)
	{
		const before = [getTexts(), getCounts()];
		const state  = run(function()
		{
			element(0).AddText("!");
			history.Create_NewPoint();
			logicDocument.Action.PointsCount++;
			element(1).AddText("!");
		}, "refuse");
		assert.deepEqual([state.waited, state.calls, state.result, state.refusal], [true, 1, false, {"error" : "locked", "locked" : []}]);
		assert.deepEqual([getTexts(), getCounts()], before);
		assert.notOk(history.Can_Redo());
	});
	QUnit.test("Nothing else is changed until the server has answered", function(assert)
	{
		const state = run(CASES["text"][0], "wait");
		assert.deepEqual([state.calls, coEditing.Get_GlobalLock(), AscWord.startScript(logicDocument)], [0, true, false]);
		state.onAnswer({"lock" : true});
		assert.deepEqual([state.calls, coEditing.Get_GlobalLock()], [1, false]);
		assert.strictEqual(object.two().Lock.Get_Type(), AscCommon.c_oAscLockTypes.kLockTypeMine, "The paragraph is mine");
	});
	QUnit.test("Reads without locks", function(assert)
	{
		hold(object.two());
		const state = run(function() { return element(1).GetText(); });
		assert.deepEqual([state.result, state.calls, state.asked], [true, 1, []]);
	});
	QUnit.test("Alone it does not wait", function(assert)
	{
		coEditing.m_nUseType = 1;
		const state = run(CASES["text"][0], "wait");
		assert.deepEqual([state.result, state.waited, state.asked], [true, false, [object.two().GetId()]]);
	});
});
