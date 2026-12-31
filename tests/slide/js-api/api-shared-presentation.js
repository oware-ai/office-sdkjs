/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const history       = AscCommon.History;
	const coEditing     = AscCommon.CollaborativeEditing;
	const EMU           = 36000;
	const api           = AscTest.JsApi;

	let kept, useType, addToTable, slides, drawings, comment;

	const slide = function(index) { return api.GetPresentation().GetSlideByIndex(index); };
	const shape = function(index) { return slide(0).GetAllShapes()[index]; };
	const createShape = function(name)
	{
		const result = api.CreateShape("rect", 50 * EMU, 20 * EMU, api.CreateNoFill(), api.CreateStroke(0, api.CreateNoFill()));
		result.SetName(name);
		result.GetContent().GetElement(0).AddText(name);
		return result;
	};
	const fill = function()
	{
		while (logicDocument.Slides.length)
			slide(0).Delete();
		for (let index = 0; index < 3; ++index)
			logicDocument.addNextSlide(0);
		slides = logicDocument.Slides.slice();
		slides.forEach(function(item) { while (item.cSld.spTree.length) item.removeFromSpTreeByPos(0, 1); });

		slide(0).AddObject(createShape("one"));
		slide(0).AddObject(createShape("two"));
		const inGroup = createShape("inner"), alsoInGroup = createShape("other");
		slide(0).AddObject(inGroup);
		slide(0).AddObject(alsoInGroup);
		slide(0).GroupDrawings([inGroup, alsoInGroup]);
		const table = api.CreateTable(2, 2);
		slide(1).AddObject(table);
		slide(0).AddNotesText("note");
		slide(0).GetTimeLine().GetMainSequence().AddEffect(shape(1), "entranceFade", "onclick");
		slide(0).AddComment(0, 0, "Remark", "Anna", "a");
		logicDocument.Core = logicDocument.Core || new AscCommon.CCore();
		drawings = slides[0].cSld.spTree.slice();
		comment  = slides[0].slideComments.comments[0];
	};
	const object = {
		one        : function() { return drawings[0]; },
		two        : function() { return drawings[1]; },
		group      : function() { return drawings[2]; },
		table      : function() { return slides[1].cSld.spTree[0]; },
		note       : function() { return slides[0].notes.cSld.spTree.find(function(item) { return item.getDocContent() && /note/.test(item.getDocContent().GetText()); }); },
		comment    : function() { return comment; },
		slide      : function() { return slides[0].deleteLock; },
		second     : function() { return slides[1].deleteLock; },
		show       : function() { return slides[0].showLock; },
		background : function() { return slides[0].backgroundLock; },
		timing     : function() { return slides[0].timingLock; },
		transition : function() { return slides[0].transitionLock; },
		layout     : function() { return slides[0].layoutLock; },
		size       : function() { return logicDocument.slideSizeLock; },
		scheme     : function() { return logicDocument.schemeLock; },
		core       : function() { return logicDocument.Core; }
	};

	// A change by a script, what it locks, and what else others may not hold
	const CASES = {
		"text"                 : [function() { shape(0).GetContent().GetElement(0).AddText("!"); }, ["one"], ["slide"]],
		"a position"           : [function() { shape(0).SetPosition(EMU, EMU); }, ["one"], ["slide"]],
		"a fill"               : [function() { shape(0).SetFill(api.CreateSolidFill(api.CreateRGBColor(1, 2, 3))); }, ["one"], ["slide"]],
		"a part of a group"    : [function() { slide(0).GetAllDrawings()[2].Drawing.spTree[0].spPr.xfrm.setOffX(5); }, ["group"], ["slide"]],
		"text in a cell"       : [function() { slide(1).GetAllTables()[0].GetRow(0).GetCell(0).GetContent().GetElement(0).AddText("!"); }, ["table"], ["second"]],
		"a removed shape"      : [function() { shape(0).Delete(); }, ["one"], ["slide"]],
		"a new shape"          : [function() { slide(0).AddObject(createShape("new")); }, [], ["slide"]],
		"a new slide"          : [function() { const made = api.CreateSlide(); api.GetPresentation().AddSlide(made); made.AddObject(createShape("new")); made.SetVisible(false); }, []],
		"a note"               : [function() { new AscBuilder.ApiShape(object.note()).GetDocContent().GetElement(0).AddText("!"); }, ["note"], ["slide"]],
		"a comment"            : [function() { api.GetPresentation().GetAllComments()[0].SetText("Other"); }, ["comment"], ["slide"]],
		"a removed comment"    : [function() { api.GetPresentation().GetAllComments()[0].Delete(); }, ["comment"], ["slide"]],
		"a hidden slide"       : [function() { slide(0).SetVisible(false); }, ["show"], ["slide"]],
		"a background"         : [function() { slide(0).SetBackground(api.CreateSolidFill(api.CreateRGBColor(1, 2, 3))); }, ["background"], ["slide"]],
		"an animation"         : [function() { slide(0).GetTimeLine().GetMainSequence().AddEffect(shape(0), "entranceFade", "onclick"); }, ["timing"], ["slide"]],
		"a changed animation"  : [function() { slides[0].timing.tnLst.list[0].cTn.setDur(7); }, ["timing"], ["slide"]],
		"a transition"         : [function() { const next = new Asc.CAscSlideTransition(); next.setDefaultParams(); next.put_TransitionDuration(700); slides[0].applyTransition(next); }, ["transition"], ["slide"]],
		"a removed slide"      : [function() { slide(0).Delete(); }, ["slide"], ["one", "group", "note", "comment", "timing"]],
		"a moved slide"        : [function() { slide(0).MoveTo(2); }, ["slide"]],
		"a slide moved to the end" : [function() { logicDocument.moveSlides([0], 2); }, ["slide"]],
		"the size"             : [function() { api.GetPresentation().SetSizes(300 * EMU, 200 * EMU); }, ["size", "*"]],
		"the properties"       : [function() { api.GetPresentation().GetCore().SetTitle("Other"); }, ["core"]]
	};
	const getState = function()
	{
		return JSON.stringify([history.Index, logicDocument.Slides.map(function(item)
		{
			return [slides.indexOf(item), item.show, item.slideComments.comments.length, item.cSld.spTree.map(function(drawing)
			{
				const content = drawing.getDocContent && drawing.getDocContent();
				return [content ? content.GetText() : "", drawing.spPr && drawing.spPr.xfrm ? drawing.spPr.xfrm.offX : 0];
			})];
		})]);
	};
	// Without what another person added at the end
	const getContent = function()
	{
		const others = "of another person";
		return JSON.stringify([
			logicDocument.Slides.map(function(item, index)
			{
				return [slides.indexOf(item), item.show, item.transition, !!item.deleteLock, item.slideComments.comments.map(function(remark) { return remark.GetText ? remark.GetText() : remark.Data.m_sText; }),
					item.timing ? item.timing.getAllAnimEffects().length : 0, item.cSld.Bg ? item.cSld.Bg.bgPr.Fill.fill.color.color.RGBA.G : null,
					slide(index).GetAllDrawings().filter(function(drawing) { return drawing.GetName() !== others; }).map(function(drawing) { return JSON.parse(drawing.ToJSON(), function(key, value) { return null === value ? undefined : value; }); })];
			}),
			logicDocument.GetWidthMM(), logicDocument.Core.title
		]);
	};
	const addByOther = function() { slide(0).AddObject(createShape("of another person")); };
	const hold = function(target)
	{
		target.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeOther, false);
		target.Lock.Set_UserId("b");
	};
	const run = function(script, answer)
	{
		const state = {calls : 0, asked : [], onAnswer : null};
		editor.CoAuthoringApi.askLock = function(requests, callback)
		{
			state.asked    = requests;
			state.onAnswer = callback;
		};
		const end = AscCommonSlide.startScript(logicDocument);
		if (!end)
			return null;
		script();
		end(function(result, refusal)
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
	const getIds = function(state) { return state.asked.map(function(request) { return request["guid"]; }).sort(); };

	QUnit.module("Scripts while others are in the presentation", {
		beforeEach : function()
		{
			const drawingDocument = logicDocument.DrawingDocument;
			const own = {
				CoAuthoringApi        : {getParticipantName : function(id) { return "user " + id; }},
				canSendChanges        : function() { return true; },
				asc_GetRevisionsChangesStack : function() { return []; },
				canEdit               : function() { return true; }
			};
			["sync_AddComment", "sync_RemoveComment", "sync_ChangeCommentData", "sync_HideComment", "sync_ShowComment"].forEach(function(name) { own[name] = function() {}; });
			kept = {};
			Object.keys(own).forEach(function(name) { kept[name] = editor[name]; });
			Object.assign(editor, own);
			drawingDocument.GetCommentWidth  = drawingDocument.GetCommentWidth || function() { return 5; };
			drawingDocument.GetCommentHeight = drawingDocument.GetCommentHeight || function() { return 5; };
			editor.WordControl.m_oDrawingDocument = editor.WordControl.m_oDrawingDocument || drawingDocument;

			AscBuilder.Slide.init();
			drawingDocument.m_oWordControl.CheckLayouts = drawingDocument.m_oWordControl.CheckLayouts || function() {};
			logicDocument.GenerateThumbnails = logicDocument.SendThemesThumbnails = function() {};

			// The table of this page does not record what is made
			const table = AscCommon.g_oTableId;
			addToTable = table.Add;
			table.Add  = function(item, id)
			{
				addToTable.call(table, item, id);
				history.Add(new AscCommon.CChangesTableIdAdd(table, id, item));
			};
			table.Get_Id = function() { return "table"; };
			table.Refresh_RecalcData = function() {};
			useType = coEditing.m_nUseType;
			coEditing.Set_GlobalLock(false);
			fill();
			history.Clear();
			// As when the file is opened, and not made here
			coEditing.m_aNeedUnlock2.splice(0).concat(Object.keys(object).map(function(key) { return object[key](); })).forEach(function(item)
			{
				item.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeNone, false);
			});
			coEditing.m_nUseType = -1;
		},
		afterEach : function()
		{
			Object.assign(editor, kept);
			coEditing.m_nUseType = useType;
			delete logicDocument.GenerateThumbnails;
			delete logicDocument.SendThemesThumbnails;
			AscCommon.g_oTableId.Add = addToTable;
			coEditing.Set_GlobalLock(false);
			coEditing.m_aNeedUnlock2.length = 0;
		}
	});

	Object.keys(CASES).forEach(function(name)
	{
		const wanted  = CASES[name][1].filter(function(key) { return "*" !== key; });
		const isExact = wanted.length === CASES[name][1].length;
		QUnit.test("Locks " + name, function(assert)
		{
			const ids   = wanted.map(function(key) { return object[key]().Get_Id(); });
			const state = run(CASES[name][0]);
			assert.ok(state.result && 1 === state.calls, "The change is kept");
			assert.ok(history.Index >= 0, "There is a change");
			if (isExact)
				assert.deepEqual(getIds(state), ids.sort(), "Asks for " + wanted.join());
			else
				assert.ok(ids.every(function(id) { return -1 !== getIds(state).indexOf(id); }), "Asks for " + wanted.join());
		});
		wanted.concat(CASES[name][2] || []).forEach(function(key)
		{
			QUnit.test("Undoes " + name + " if another person holds " + key, function(assert)
			{
				const before = getState();
				hold(object[key]());
				const state = run(CASES[name][0]);
				assert.deepEqual([state.result, state.calls, state.waited, state.asked], [false, 1, false, []], "Refused at once");
				assert.strictEqual(getState(), before, "Nothing is changed");
				assert.notOk(history.Can_Redo(), "And it can't be redone");
				assert.strictEqual(state.refusal["locked"].length, 1, "One thing was locked");
				assert.strictEqual(state.refusal["locked"][0]["user"], "user b", "And by whom: " + JSON.stringify(state.refusal));
			});
		});
	});

	QUnit.test("Tells what was locked", function(assert)
	{
		hold(object.one());
		hold(object.show());
		const state = run(function()
		{
			shape(0).GetContent().GetElement(0).AddText(" and more");
			slide(0).SetVisible(false);
		});
		assert.deepEqual(state.refusal, {"error" : "locked", "locked" : [
			{"type" : "drawing", "id" : object.one().GetId(), "name" : "one", "text" : "one", "slide" : 0, "user" : "user b"},
			{"type" : "slide", "part" : "show", "slide" : 0, "user" : "user b"}
		]});
	});
	QUnit.test("Asks the server as a person does", function(assert)
	{
		const slideId = slides[0].deleteLock.Get_Id(), id = object.one().Get_Id(), showId = object.show().Get_Id();
		const state = run(function()
		{
			shape(0).SetPosition(EMU, EMU);
			slide(0).SetVisible(false);
		});
		assert.deepEqual(state.asked, [
			{"type" : c_oAscLockTypeElemPresentation.Object, "slideId" : slideId, "objId" : id, "guid" : id},
			{"type" : c_oAscLockTypeElemPresentation.Slide, "val" : showId, "guid" : showId}
		]);
	});
	QUnit.test("Others may hold what is next to the change", function(assert)
	{
		hold(object.two());
		hold(object.comment());
		hold(object.second());
		assert.ok(run(CASES["text"][0]).result);
		assert.ok(run(CASES["a new slide"][0]).result);
	});
	QUnit.test("All steps are undone if the server refuses", function(assert)
	{
		const before = getState();
		const state  = run(function()
		{
			shape(0).SetPosition(EMU, EMU);
			history.Create_NewPoint();
			shape(1).SetPosition(EMU, EMU);
		}, "refuse");
		assert.deepEqual([state.waited, state.calls, state.result, state.refusal], [true, 1, false, {"error" : "locked", "locked" : []}]);
		assert.strictEqual(getState(), before);
		assert.notOk(history.Can_Redo());
	});
	QUnit.test("Nothing else is changed until the server has answered", function(assert)
	{
		const state = run(CASES["text"][0], "wait");
		assert.deepEqual([state.calls, coEditing.Get_GlobalLock(), AscCommonSlide.startScript(logicDocument)], [0, true, null]);
		state.onAnswer({"lock" : true});
		assert.deepEqual([state.calls, coEditing.Get_GlobalLock()], [1, false]);
		assert.strictEqual(object.one().Lock.Get_Type(), AscCommon.c_oAscLockTypes.kLockTypeMine, "The shape is mine");
	});
	Object.keys(CASES).forEach(function(name)
	{
		QUnit.test("Undoes and redoes " + name + " with a change of another person in between", function(assert)
		{
			const coHistory = coEditing.CoHistory, saveChanges = coHistory.saveChanges;
			const takeChanges = function(from)
			{
				const changes = [];
				for (let index = from; index <= history.Index; ++index)
					history.Points[index].Items.forEach(function(item) { changes.push(item.Data); });
				history.Clear();
				coEditing.Clear_DCChanges();
				return changes;
			};
			coHistory.saveChanges = function() {};
			coHistory.clear();
			try
			{
				const before = getContent(0);
				assert.ok(run(CASES[name][0]).result);
				const after = getContent(0);
				coHistory.AddOwnChanges(takeChanges(0), null);

				coHistory.UndoOwnPoint();
				assert.strictEqual(getContent(0), before, "Undone");
				history.Create_NewPoint();
				addByOther();
				takeChanges(0).forEach(function(change) { coHistory.AddChange(change); });
				assert.ok(coEditing.CanRedo());
				coHistory.RedoOwnPoint();
				assert.strictEqual(getContent(1), after, "Redone");
				coHistory.UndoOwnPoint();
				assert.strictEqual(getContent(1), before, "Undone again");
				coHistory.RedoOwnPoint();
				assert.strictEqual(getContent(1), after, "Redone again");
			}
			finally
			{
				coHistory.saveChanges = saveChanges;
				coHistory.clear();
			}
		});
	});

	QUnit.test("A moved slide keeps its comments", function(assert)
	{
		assert.ok(run(CASES["a moved slide"][0]).result);
		assert.notStrictEqual(logicDocument.Slides[0], slides[0], "Moved");
		assert.deepEqual(slides[0].slideComments.comments, [comment]);
		logicDocument.Document_Undo();
		assert.strictEqual(logicDocument.Slides[0], slides[0]);
		assert.deepEqual(slides[0].slideComments.comments, [comment]);
	});
	QUnit.test("Reads without locks", function(assert)
	{
		hold(object.one());
		const state = run(function() { return shape(0).GetContent().GetElement(0).GetText(); });
		assert.deepEqual([state.result, state.calls, state.asked], [true, 1, []]);
	});
	QUnit.test("Alone it does not wait", function(assert)
	{
		coEditing.m_nUseType = 1;
		const id = object.one().Get_Id(), state = run(CASES["text"][0], "wait");
		assert.deepEqual([state.result, state.waited, getIds(state)], [true, false, [id]]);
	});
	QUnit.test("Changes nothing for a person who only reads", function(assert)
	{
		editor.canEdit = function() { return false; };
		const before = getState(), state = run(CASES["text"][0]);
		assert.deepEqual([state.result, state.refusal, getState()], [false, undefined, before]);
	});
});
