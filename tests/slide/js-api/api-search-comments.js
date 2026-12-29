/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const EMU = 36000;

	function addSlide(index)
	{
		logicDocument.addNextSlide(0);
		editor.WordControl.Thumbnails.CalculatePlaces();
		return AscTest.JsApi.GetPresentation().GetSlideByIndex(index);
	}

	function addShape(slide, text, x)
	{
		const shape = AscTest.JsApi.CreateShape("rect", 50 * EMU, 20 * EMU, AscTest.JsApi.CreateNoFill(),
			AscTest.JsApi.CreateStroke(0, AscTest.JsApi.CreateNoFill()));
		shape.SetPosition(x * EMU, 30 * EMU);
		slide.AddObject(shape);
		shape.GetContent().GetElement(0).AddText(text);
		return shape;
	}

	function getText(shape)
	{
		return shape.GetContent().GetElement(0).GetText().trim();
	}

	QUnit.module("Search, replace and comments", {
		before : function()
		{
			// The interface around the document
			const drawingDocument = logicDocument.DrawingDocument;
			drawingDocument.GetCommentWidth  = drawingDocument.GetCommentWidth || function(){return 5;};
			drawingDocument.GetCommentHeight = drawingDocument.GetCommentHeight || function(){return 5;};
			drawingDocument.ConvertCoordsToCursorWR_Comment = drawingDocument.ConvertCoordsToCursorWR_Comment || function(){return {X : 0, Y : 0};};
			editor.WordControl.m_oDrawingDocument = editor.WordControl.m_oDrawingDocument || drawingDocument;
			editor.sync_SearchEndCallback = editor.sync_SearchEndCallback || function(){};
			editor.sync_AddComment = editor.sync_AddComment || function(){};
			editor.sync_HideComment = editor.sync_HideComment || function(){};
			editor.sync_ShowComment = editor.sync_ShowComment || function(){};
		}
	});

	QUnit.test("Search and replace on one slide and on all", function (assert)
	{
		const presentation = AscTest.JsApi.GetPresentation();
		const first  = addSlide(0);
		const second = addSlide(1);
		const shape1 = addShape(first, "Budget 2026 and budget 2027", 10);
		const shape2 = addShape(second, "The Budget", 10);

		assert.strictEqual(presentation.Search("budget").length, 2, "All slides");
		assert.strictEqual(presentation.Search("budget", true).length, 1, "Only lower case");
		assert.strictEqual(first.Search("budget").length, 1, "One slide");
		assert.strictEqual(second.Search("Budget", true)[0].GetText().trim(), "The Budget", "The paragraph with the text");
		assert.deepEqual(presentation.Search(""), [], "Nothing to search");

		assert.strictEqual(second.SearchAndReplace({"searchString" : "Budget", "replaceString" : "Plan"}), true);
		assert.strictEqual(getText(shape2), "The Plan", "Second slide");
		assert.strictEqual(getText(shape1), "Budget 2026 and budget 2027", "The first slide is not touched");

		assert.strictEqual(presentation.SearchAndReplace({"searchString" : "Budget", "replaceString" : "Forecast"}), true);
		assert.strictEqual(getText(shape1), "Forecast 2026 and budget 2027", "The case matters unless told otherwise");
		assert.strictEqual(presentation.SearchAndReplace({"searchString" : "BUDGET", "replaceString" : "", "matchCase" : false}), true);
		assert.strictEqual(getText(shape1).replace(/ +/g, " "), "Forecast 2026 and 2027", "Removed");
		assert.strictEqual(presentation.SearchAndReplace({"searchString" : "missing", "replaceString" : "x"}), false, "Not found");
	});

	QUnit.test("The formatting stays when text is replaced", function (assert)
	{
		const slide = addSlide(0);
		const shape = addShape(slide, "Total: ", 10);
		shape.GetContent().GetElement(0).AddText("5 days").SetBold(true);
		assert.strictEqual(slide.SearchAndReplace({"searchString" : "5", "replaceString" : "8"}), true);
		assert.strictEqual(getText(shape), "Total: 8 days");
		const paragraph = slide.Search("8")[0];
		const bold = [];
		for (let i = 0; i < paragraph.GetElementsCount(); ++i)
		{
			const run = paragraph.GetElement(i);
			if (run && run.GetClassType() === "run" && run.Run.GetText())
				bold.push([run.Run.GetText().trim(), !!run.Run.Get_CompiledPr().Bold]);
		}
		assert.deepEqual(bold, [["Total:", false], ["8 days", true]], "Still bold");
	});

	QUnit.test("Comments go to the slide and the drawing they are made for", function (assert)
	{
		const first  = addSlide(0);
		const second = addSlide(1);
		logicDocument.Set_CurPage(0);
		const shape = addShape(second, "Text", 40);

		assert.strictEqual(second.AddComment(EMU, 2 * EMU, "On the second slide", "Anna"), true);
		assert.strictEqual(shape.AddComment("On the shape", "Bo", "id-bo"), true);
		assert.strictEqual(first.Slide.slideComments.comments.length, 0, "Not on the slide that is shown");

		const comments = second.Slide.slideComments.comments;
		assert.deepEqual(comments.map(function (comment)
		{
			return [comment.Data.m_sText, comment.Data.m_sUserName, Math.round(comment.x), Math.round(comment.y)];
		}), [["On the second slide", "Anna", 1, 2], ["On the shape", "Bo", 90, 30]], "Comments and their places");
		assert.strictEqual(shape.AddComment(""), false, "No text");
	});
});
