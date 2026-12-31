/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const builderApi = AscBuilder.Slide.Api;
	if (AscBuilder.Slide.init)
		AscBuilder.Slide.init();
	AscFormat.CHART_STYLE_MANAGER.init();

	function AddSlide()
	{
		const slideIndex = logicDocument.GetSlidesCount();
		logicDocument.addNextSlide(0);
		editor.WordControl.Thumbnails.CalculatePlaces();
		logicDocument.Set_CurPage(slideIndex);
		return logicDocument.Slides[slideIndex];
	}

	function AddTextShape(slide, sText)
	{
		const apiSlide = builderApi.GetPresentation().GetSlideByIndex(slide.num);
		const fill = builderApi.CreateSolidFill(builderApi.CreateRGBColor(200, 200, 200));
		const stroke = builderApi.CreateStroke(0, builderApi.CreateNoFill());
		const apiShape = builderApi.CreateShape("rect", 300 * 36000, 150 * 36000, fill, stroke);
		apiSlide.AddObject(apiShape);
		const apiContent = apiShape.GetDocContent();
		apiContent.RemoveAllElements();
		const apiParagraph = builderApi.CreateParagraph();
		apiParagraph.AddText(sText);
		apiContent.Push(apiParagraph);
		apiContent.RemoveElement(0);
		return apiShape.Shape;
	}

	function PutCursorAtStart(slide, shape)
	{
		slide.graphicObjects.resetSelection();
		slide.graphicObjects.selectObject(shape, 0);
		const docContent = shape.getDocContent();
		docContent.SetThisElementCurrent();
		docContent.RemoveSelection();
		docContent.CurPos.ContentPos = 0;
		docContent.Content[0].MoveCursorToStartPos(false);
		return docContent.Content[0];
	}

	function PutCursorAtEnd(slide, shape)
	{
		const paragraph = PutCursorAtStart(slide, shape);
		paragraph.MoveCursorToEndPos(false);
		return paragraph;
	}

	// Like CTextInput.addTextCodes: enter the text again when the correction is refused
	function TypeAndCorrect(paragraph)
	{
		logicDocument.EnterText("ab");
		const isCorrected = logicDocument.CorrectEnterText("b", "x");
		if (true !== isCorrected)
			logicDocument.EnterText("x");
		return {isCorrected : isCorrected, text : AscTest.GetParagraphText(paragraph)};
	}

	QUnit.module("Presentation editor fixes");

	QUnit.test("Text input corrections in shape text", function (assert)
	{
		let slide = AddSlide();
		let result = TypeAndCorrect(PutCursorAtEnd(slide, AddTextShape(slide, "q")));
		assert.deepEqual(result, {isCorrected : true, text : "qax"}, "Correction in left-to-right text");

		slide = AddSlide();
		const paragraph = PutCursorAtEnd(slide, AddTextShape(slide, "q"));
		paragraph.SetParagraphBidi(true);
		result = TypeAndCorrect(paragraph);
		assert.deepEqual(result, {isCorrected : true, text : "qax"}, "Correction in right-to-left text");
	});

	QUnit.test("Arrow keys follow the visual direction in right-to-left shape text", function (assert)
	{
		const slide = AddSlide();
		const shape = AddTextShape(slide, "abc");

		let paragraph = PutCursorAtStart(slide, shape);
		logicDocument.MoveCursorRight(false, false);
		assert.ok(!paragraph.IsCursorAtBegin(), "Right moves forward in left-to-right text");

		paragraph = PutCursorAtStart(slide, shape);
		paragraph.SetParagraphBidi(true);
		logicDocument.MoveCursorLeft(false, false);
		assert.ok(!paragraph.IsCursorAtBegin(), "Left moves forward in right-to-left text");

		paragraph = PutCursorAtEnd(slide, shape);
		logicDocument.MoveCursorRight(false, false);
		assert.ok(!paragraph.IsCursorAtEnd(), "Right moves back in right-to-left text");
	});

	QUnit.test("Switching a shape paragraph to right-to-left mirrors its alignment", function (assert)
	{
		const slide = AddSlide();
		const paragraph = PutCursorAtStart(slide, AddTextShape(slide, "abc"));
		assert.strictEqual(paragraph.GetParagraphAlign(), AscCommon.align_Left, "A new paragraph is left-aligned");

		paragraph.SetParagraphBidi(true);
		assert.strictEqual(paragraph.GetParagraphAlign(), AscCommon.align_Right, "Right-to-left aligns it right");

		paragraph.SetParagraphBidi(false);
		assert.strictEqual(paragraph.GetParagraphAlign(), AscCommon.align_Left, "Back to left-to-right aligns it left");
	});

	QUnit.test("Table borders set to none get no fill", function (assert)
	{
		AddSlide();
		const black = new Asc.asc_CColor(0, 0, 0);
		const borders = {
			Left : {Value : AscWord.BorderType.none, Color : black},
			Top  : {Value : AscWord.BorderType.single, Color : black}
		};
		Asc.asc_docs_api.prototype.tblApply.call(editor, {CellBorders : borders});
		assert.ok(borders.Left.Unifill.isNoFill(), "Border set to none has no fill");
		assert.notOk(borders.Top.Unifill.isNoFill(), "Single border keeps its color");
	});

	QUnit.test("GetSlide returns the same slide as GetSlideByIndex", function (assert)
	{
		const slide = AddSlide();
		const presentation = builderApi.GetPresentation();
		assert.ok(presentation.GetSlide(slide.num), "GetSlide returns a slide");
		assert.strictEqual(presentation.GetSlide(slide.num).Slide, presentation.GetSlideByIndex(slide.num).Slide, "Both return the same slide");
	});

	function AddChartWithTitles(slide)
	{
		const apiSlide = builderApi.GetPresentation().GetSlideByIndex(slide.num);
		const apiChart = builderApi.CreateChart("bar", [[200, 240], [250, 260]], ["A", "B"], ["2014", "2015"], 4051300, 2347595, 24);
		apiChart.SetTitle("Title", 13);
		apiChart.SetHorAxisTitle("Axis", 10);
		apiSlide.AddObject(apiChart);
		// As in the editor: the recalculation links each title to its chart
		apiChart.Chart.recalculate();
		return apiChart.Chart;
	}

	// Like a click into the title text (DrawingObjectsHandlers): the chart and the title are selected
	function PutCursorInChartTitle(slide, chartSpace, title)
	{
		const controller = slide.graphicObjects;
		controller.resetSelection();
		controller.selectObject(chartSpace, 0);
		controller.selection.chartSelection = chartSpace;
		chartSpace.selectTitle(title, 0);
		chartSpace.selection.textSelection = title;
		title.getDocContent().MoveCursorToEndPos(false);
	}

	function GetTitleText(title)
	{
		return AscTest.GetParagraphText(title.getDocContent().Content[0]);
	}

	function PasteText(assert, text, onPasted)
	{
		const done = assert.async();
		AscCommon.PasteElementsId.g_bIsDocumentCopyPaste = false;
		let isPasted = false;
		editor.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Text, text, undefined, undefined, undefined, function ()
		{
			isPasted = true;
		});
		setTimeout(function ()
		{
			assert.ok(isPasted, "Paste finished");
			onPasted();
			done();
		}, 100);
	}

	QUnit.test("Paste into a chart title", function (assert)
	{
		const slide = AddSlide();
		const chartSpace = AddChartWithTitles(slide);
		const title = chartSpace.chart.title;
		PutCursorInChartTitle(slide, chartSpace, title);
		PasteText(assert, "P", function ()
		{
			assert.strictEqual(GetTitleText(title), "TitleP", "Text is pasted at the cursor");
		});
	});

	QUnit.test("Paste into a chart axis title", function (assert)
	{
		const slide = AddSlide();
		const chartSpace = AddChartWithTitles(slide);
		const title = chartSpace.chart.plotArea.axId.find(function (axis) {return !!axis.title;}).title;
		PutCursorInChartTitle(slide, chartSpace, title);
		PasteText(assert, "P", function ()
		{
			assert.strictEqual(GetTitleText(title), "AxisP", "Text is pasted at the cursor");
		});
	});

	QUnit.test("Copy from a chart title", function (assert)
	{
		const slide = AddSlide();
		const chartSpace = AddChartWithTitles(slide);
		const title = chartSpace.chart.title;
		PutCursorInChartTitle(slide, chartSpace, title);
		title.getDocContent().SelectAll();
		const content = logicDocument.GetSelectedContent2();
		assert.ok(content, "Selected content is returned");
	});

	QUnit.test("ReplaceTextSmart in shape text", function (assert)
	{
		const slide = AddSlide();
		const docContent = PutCursorAtStart(slide, AddTextShape(slide, "first")).GetParent();
		const editorId = Asc.editor.editorId;
		Asc.editor.editorId = AscCommon.c_oEditorId.Presentation;
		try
		{
			const apiParagraph = new AscBuilder.ApiParagraph(docContent.Content[0]);
			apiParagraph.InsertParagraph("last", "after");
			const getTexts = function() {return docContent.Content.map(AscTest.GetParagraphText);};

			assert.strictEqual(builderApi.ReplaceTextSmart(["x"]), false, "Nothing is selected");
			assert.deepEqual(getTexts(), ["first", "last"], "Text without a selection");

			docContent.Selection.Use = true;
			docContent.Selection.StartPos = 0;
			docContent.Selection.EndPos = 0;
			docContent.Content[0].SelectAll(1);

			logicDocument.StartAction(0);
			assert.strictEqual(builderApi.ReplaceTextSmart(["one", "two", "three"]), true, "Text is selected");
			logicDocument.FinalizeAction();
			assert.deepEqual(getTexts(), ["one", "two", "three", "last"], "More strings than selected paragraphs");

			AscCommon.History.Undo();
			assert.deepEqual(getTexts(), ["first", "last"], "One undo step");
		}
		finally
		{
			Asc.editor.editorId = editorId;
		}
	});

	QUnit.test("Builder paragraphs in shape text", function (assert)
	{
		const slide = AddSlide();
		const docContent = PutCursorAtStart(slide, AddTextShape(slide, "first")).GetParent();
		const apiParagraph = new AscBuilder.ApiParagraph(docContent.Content[0]);

		const inserted = apiParagraph.InsertParagraph("second", "after", true);
		assert.strictEqual(inserted.Paragraph.bFromDocument, false, "Inserted paragraph is a drawing paragraph");

		const restored = builderApi.FromJSON(apiParagraph.ToJSON());
		assert.strictEqual(restored.Paragraph.GetParent(), null, "Paragraph from JSON has no parent before it is added");
		assert.strictEqual(JSON.parse(restored.ToJSON())["type"], "paragraph", "Paragraph without a parent can be written");

		assert.strictEqual(apiParagraph.Delete(), true, "Delete");
		assert.deepEqual(docContent.Content.map(AscTest.GetParagraphText), ["second"], "Text after the deletion");
	});

	function ReadBackParaPr(paraPr)
	{
		const writer = new AscCommon.CBinaryFileWriter();
		writer.WriteRecord1(0, paraPr, function (pr) {writer.WriteTextParagraphPr({pPr : pr, lvl : 0, bullet : pr.Bullet});});
		const data = writer.data.subarray ? writer.data.subarray(0, writer.pos) : writer.data.slice(0, writer.pos);
		const reader = new AscCommon.BinaryPPTYLoader();
		reader.stream = new AscCommon.FileStream(data, data.length);
		reader.stream.GetUChar();
		return reader.ReadTextParagraphPr();
	}

	function ReadBack(value, write, read)
	{
		const writer = new AscCommon.CBinaryFileWriter();
		writer.WriteRecord1(0, value, function (pr) {write(writer, pr);});
		const data = writer.data.subarray ? writer.data.subarray(0, writer.pos) : writer.data.slice(0, writer.pos);
		const reader = new AscCommon.BinaryPPTYLoader();
		reader.stream = new AscCommon.FileStream(data, data.length);
		reader.stream.GetUChar();
		return read(reader);
	}
	function ReadBackTextPr(textPr)
	{
		return ReadBack(textPr, function (writer, pr) {writer.WriteRunProperties(pr);}, function (reader) {return reader.ReadRunProperties();});
	}
	function CreateKept(values)
	{
		const kept = new AscWord.KeptValues();
		Object.keys(values).forEach(function (key) {kept.Add(key, values[key]);});
		return kept;
	}

	QUnit.test("Settings the editor doesn't use stay in the file", function (assert)
	{
		const textPr = new AscWord.CTextPr();
		textPr.FontSize  = 10.55;
		textPr.Underline = true;
		textPr.VertAlign = AscCommon.vertalign_SuperScript;
		textPr.Kept = CreateKept({"p0" : "en-US", "p2" : 12000, "p3" : "mark", "p8" : 1200, "p11" : 1, "p18" : 15});
		let result = ReadBackTextPr(textPr);
		assert.strictEqual(result.FontSize, 10.55, "The size isn't rounded");
		assert.deepEqual(result.Kept.Values, textPr.Kept.Values, "Text settings");
		assert.deepEqual(ReadBackTextPr(result).Kept.Values, textPr.Kept.Values, "After a second save");

		textPr.VertAlign = AscCommon.vertalign_SubScript;
		assert.ok(ReadBackTextPr(textPr).Kept.Get("p2") < 0, "Superscript that was changed to subscript doesn't keep its height");
		textPr.Underline = false;
		assert.notOk(ReadBackTextPr(textPr).Underline, "A removed underline doesn't come back");

		const paraPr = new AscWord.CParaPr();
		paraPr.Jc = AscCommon.align_Left;
		paraPr.Kept = CreateKept({"p2" : 0, "p3" : 2, "p4" : 1, "p6" : 0});
		const paraResult = ReadBackParaPr(paraPr);
		assert.deepEqual(paraResult.Kept.Values, paraPr.Kept.Values, "Paragraph settings");
		assert.strictEqual(ReadBackParaPr(new AscWord.CParaPr()).Kept, undefined, "Nothing is made up");
	});

	QUnit.test("Bullet font keeps its description", function (assert)
	{
		const paraPr = new AscWord.CParaPr();
		paraPr.Bullet = new AscFormat.CBullet();
		paraPr.Bullet.bulletTypeface = new AscFormat.CBulletTypeface();
		paraPr.Bullet.bulletTypeface.type = AscFormat.BULLET_TYPE_TYPEFACE_BUFONT;
		paraPr.Bullet.bulletTypeface.typeface = "Wingdings";
		paraPr.Bullet.bulletType = new AscFormat.CBulletType();
		paraPr.Bullet.bulletType.type = AscFormat.BULLET_TYPE_BULLET_CHAR;
		paraPr.Bullet.bulletType.Char = "\u00A7";
		const description = "Wingdings\n2\n05000000000000000000\n2";
		paraPr.Kept = CreateKept({"f0" : description});

		let result = ReadBackParaPr(paraPr);
		assert.strictEqual(result.Bullet.bulletTypeface.typeface, "Wingdings", "Font");
		assert.strictEqual(result.Kept.Get("f0"), description, "Charset, panose and pitch");
		paraPr.Bullet.bulletTypeface.typeface = "Arial";
		result = ReadBackParaPr(paraPr);
		assert.strictEqual(result.Bullet.bulletTypeface.typeface, "Arial", "Another font");
		assert.notOk(result.Kept && result.Kept.Get("f0"), "Doesn't get the description of the old one");
	});

	QUnit.test("Cells merged in both directions", function (assert)
	{
		function GetSpans(info)
		{
			const writer = new AscCommon.CBinaryFileWriter();
			writer.WriteEmptyTableCell(info);
			const data = writer.data.subarray ? writer.data.subarray(0, writer.pos) : writer.data.slice(0, writer.pos);
			const stream = new AscCommon.FileStream(data, data.length);
			const result = {};
			stream.GetUChar();
			for (let type = stream.GetUChar(); type !== AscCommon.g_nodeAttributeEnd; type = stream.GetUChar())
				result[type] = type <= 2 ? stream.GetULong() : stream.GetBool();
			return result;
		}
		assert.deepEqual(GetSpans({isEmpty : true, vMerge : false, row_span : 2}), {1 : 2, 3 : true}, "The covered cell in the first row has the row span");
		assert.deepEqual(GetSpans({isEmpty : true, vMerge : false, row_span : 1}), {3 : true}, "One row");
		assert.deepEqual(GetSpans({isEmpty : true, vMerge : true, row_span : 1}), {3 : true, 4 : true}, "Next row");
	});

	QUnit.test("Kinds of justified text", function (assert)
	{
		const paraPr = new AscWord.CParaPr();
		paraPr.Jc = AscCommon.align_Distributed;
		assert.strictEqual(ReadBackParaPr(paraPr).Jc, AscCommon.align_Distributed, "Distributed text");
		paraPr.Jc = AscCommon.align_Justify;
		assert.strictEqual(ReadBackParaPr(paraPr).Jc, AscCommon.align_Justify, "Justified text");
		paraPr.Kept = CreateKept({"p0" : 3});
		assert.strictEqual(ReadBackParaPr(paraPr).Kept.Get("p0"), 3, "Low kashida");
		paraPr.Jc = AscCommon.align_Right;
		assert.strictEqual(ReadBackParaPr(paraPr).Kept, undefined, "Not after the alignment was changed");
	});

	QUnit.test("Positions don't move when a file is saved", function (assert)
	{
		function ReadBackXfrm(xfrm)
		{
			return ReadBack(xfrm, function (writer, value) {writer.WriteXfrm(value);}, function (reader) {return reader.ReadXfrm();});
		}
		// Units of the file that used to lose one with each save
		[89, 107, 146, 177, 1000001, 12191999].forEach(function (emu)
		{
			const xfrm = new AscFormat.CXfrm();
			xfrm.setOffX(emu / 36000);
			xfrm.setOffY(-emu / 36000);
			xfrm.setExtX(emu / 36000);
			xfrm.setExtY(emu / 36000);
			xfrm.setRot((emu % 21600000) / 60000 * Math.PI / 180);
			const result = ReadBackXfrm(ReadBackXfrm(xfrm));
			assert.strictEqual(Math.round(result.offX * 36000), emu, "Position " + emu);
			assert.strictEqual(Math.round(result.offY * 36000), -emu, "Negative position " + emu);
			assert.strictEqual(Math.round(result.extX * 36000), emu, "Size " + emu);
			assert.strictEqual(Math.round(result.rot * 180 / Math.PI * 60000), emu, "Rotation " + emu);
		});

		const paraPr = new AscWord.CParaPr();
		paraPr.Ind.Left = 107 / 36000;
		paraPr.Spacing.Line = 0.00007;
		paraPr.Spacing.LineRule = Asc.linerule_Auto;
		paraPr.Spacing.After = 19 * 0.00352777778;
		const result = ReadBackParaPr(ReadBackParaPr(paraPr));
		assert.strictEqual(Math.round(result.Ind.Left * 36000), 107, "Indent");
		assert.strictEqual(Math.round(result.Spacing.Line * 100000), 7, "Line spacing");
		assert.strictEqual(Math.round(result.Spacing.After / 0.00352777778), 19, "Spacing after");
	});

	QUnit.test("Paragraph spacing given in percent", function (assert)
	{
		const paraPr = new AscWord.CParaPr();
		paraPr.Spacing.BeforePct = 20000;
		paraPr.Spacing.AfterPct = 35000;
		let result = ReadBackParaPr(paraPr).Spacing;
		assert.strictEqual(result.BeforePct, 20000, "Spacing before stays a percentage");
		assert.strictEqual(result.AfterPct, 35000, "Spacing after stays a percentage");
		assert.strictEqual(result.Before, undefined, "No distance before is made up");
		assert.strictEqual(result.After, undefined, "No distance after is made up");

		const slide = AddSlide();
		const paragraph = PutCursorAtStart(slide, AddTextShape(slide, "abc"));
		const pr = paragraph.Pr.Copy();
		pr.Spacing.BeforePct = 50000;
		pr.Spacing.AfterPct = 50000;
		paragraph.Set_Pr(pr);
		let compiled = paragraph.Get_CompiledPr2(false).ParaPr.Spacing;
		assert.strictEqual(compiled.BeforePct, 50000, "The percentage reaches the layout");

		logicDocument.StartAction(0);
		paragraph.Set_Spacing({Before : 0, After : 0}, false);
		logicDocument.FinalizeAction();
		compiled = paragraph.Get_CompiledPr2(false).ParaPr.Spacing;
		assert.strictEqual(compiled.Before, 0, "A person can set the spacing to 0");
		assert.strictEqual(compiled.BeforePct, undefined, "The 0 replaces the percentage before");
		assert.strictEqual(compiled.AfterPct, undefined, "The 0 replaces the percentage after");
		result = ReadBackParaPr(paragraph.Pr).Spacing;
		assert.strictEqual(result.Before, 0, "The 0 is saved");
		assert.strictEqual(result.BeforePct, undefined, "The old percentage is not saved");
	});


	function AddDrawing(slide, sPreset)
	{
		const fill = builderApi.CreateSolidFill(builderApi.CreateRGBColor(200, 200, 200));
		const stroke = builderApi.CreateStroke(12700, fill);
		const apiShape = builderApi.CreateShape(sPreset, 100 * 36000, 50 * 36000, fill, stroke);
		builderApi.GetPresentation().GetSlideByIndex(slide.num).AddObject(apiShape);
		apiShape.Shape.setTxBody(null);
		return apiShape;
	}

	QUnit.test("Paddings of a shape without text", function (assert)
	{
		// Set by the presentation editor, not by the test editor
		Asc.editor.isPresentationEditor = true;
		const slide = AddSlide();
		const apiShape = AddDrawing(slide, "rect");
		assert.strictEqual(apiShape.SetPaddings(36000, 72000, null, undefined), true, "SetPaddings returns true");
		const shape = apiShape.Shape;
		const bodyPr = shape.getBodyPr();
		assert.strictEqual(bodyPr.lIns, 1, "Left padding is set");
		assert.strictEqual(bodyPr.tIns, 2, "Top padding is set");
		assert.strictEqual(bodyPr.rIns, 2.54, "Right padding keeps the default");
		assert.strictEqual(bodyPr.anchor, AscFormat.VERTICAL_ANCHOR_TYPE_CENTER, "Text typed later is centered vertically");
		assert.strictEqual(shape.getDocContent().Content[0].GetParagraphAlign(), AscCommon.align_Center, "Text typed later is centered horizontally");

		const line = AddDrawing(slide, "line");
		line.SetPaddings(36000, 36000, 36000, 36000);
		assert.notOk(line.Shape.txBody, "A line gets no text");
		Asc.editor.isPresentationEditor = undefined;
	});

	QUnit.test("Api.Save sets the flag that is read after the macro", function (assert)
	{
		Asc.editor.SaveAfterMacros = false;
		builderApi.Save();
		assert.strictEqual(Asc.editor.SaveAfterMacros, true);
		Asc.editor.SaveAfterMacros = false;
	});

	QUnit.test("Opening progress counts the images it waits for", function (assert)
	{
		const prototype = Asc.asc_docs_api.prototype;

		function GetImagesCount(isAsync, isEmbed)
		{
			const api = Object.create(prototype);
			api.OpenDocumentProgress = new AscCommon.COpenProgress();
			api.FontLoader = {fonts_loading : []};
			api.ImageLoader = {bIsAsyncLoadDocumentImages : isAsync};
			api.WordControl = {m_oLogicDocument : {
				ImageMap : {0 : "a.png", 1 : "b.png", 2 : "c.png"},
				getFirstSlideImagesMap : function () { return {"a.png" : true}; }
			}};
			api.isEmbedVersion = isEmbed;
			api.isDocumentLoadComplete = false;
			api.isPasteFonts_Images = false;
			api.asc_IsStartDemonstrationOnOpen = function () { return false; };
			api.getLogicDocument = function () { return this.WordControl.m_oLogicDocument; };
			api.sync_StartAction = function () {};
			api.DocInfo = {get_OfflineApp : function () { return false; }};
			api.asyncFontsDocumentStartLoaded();
			return api.OpenDocumentProgress.ImagesCount;
		}

		assert.strictEqual(GetImagesCount(true, false), 0, "All images load in the background");
		assert.strictEqual(GetImagesCount(true, true), 1, "Embedded viewer waits for the first slide");
		assert.strictEqual(GetImagesCount(false, false), 3 + AscCommon.g_oUserTexturePresets.length, "All images are awaited");
	});

	QUnit.test("Previews are refreshed when the last new image is loaded", function (assert)
	{
		const slide = AddSlide();
		const loader = new AscCommon.g_image_loader.constructor();
		let refreshCount = 0;

		const drawingDocument = new AscCommon.CDrawingDocument();
		const wordControl = {
			m_oApi            : {ImageLoader : loader},
			m_oDrawingDocument: drawingDocument,
			Thumbnails        : {m_lDrawingFirst : 0, m_lDrawingEnd : -1},
			CheckLayouts      : function () {},
			m_oLogicDocument  : {
				GetCurrentSlide      : function () { return slide; },
				GetSlideIndex        : function () { return slide.num; },
				SendThemesThumbnails : function () { ++refreshCount; }
			}
		};
		drawingDocument.m_oWordControl = wordControl;
		drawingDocument.DrawImageTextureFillShape = function () {};
		drawingDocument.DrawImageTextureFillSlide = function () {};
		drawingDocument.DrawImageTextureFillTextArt = function () {};

		const api = Object.create(Asc.asc_docs_api.prototype);
		api.WordControl = wordControl;
		api.asyncImagesDocumentEndLoaded = function () {};
		loader.put_Api(api);
		loader.loadImageByUrl = function () {};

		function AddFinished(src, image)
		{
			const finished = new AscFonts.CImage(src);
			finished.Status = AscFonts.ImageLoadStatus.Complete;
			finished.Image = image;
			loader.map_image_index[src] = finished;
		}

		function Check(name, images, loadOrder)
		{
			refreshCount = 0;
			loader.LoadDocumentImages(images);
			loadOrder.forEach(function (src)
			{
				assert.strictEqual(refreshCount, 0, name + ": waits for " + src);
				loader.map_image_index[src].Image.onload();
			});
			assert.strictEqual(refreshCount, 1, name + ": refreshed once");
		}

		AddFinished("http://loaded/", {});
		AddFinished("http://failed/", null);
		Check("New images", ["http://a1/", "http://a2/"], ["http://a2/", "http://a1/"]);
		Check("Already loaded image", ["http://loaded/", "http://b1/", "http://b2/"], ["http://b1/", "http://b2/"]);
		Check("Same image twice", ["http://c1/", "http://c1/"], ["http://c1/"]);
		Check("Failed image is loaded again", ["http://failed/", "http://d1/"], ["http://d1/", "http://failed/"]);
	});

	// Keep last:the layout added here can't be recalculated by the test editor
	QUnit.test("Brightness and contrast of pictures", function (assert)
	{
		const fill = new AscFormat.CBlipFill();
		const image = document.createElement("canvas");
		image.width = 2;
		image.height = 1;
		const ctx = image.getContext("2d");
		ctx.fillStyle = "rgb(0,100,255)";
		ctx.fillRect(0, 0, 1, 1);
		const imageData = {Image: image};
		assert.strictEqual(fill.getEffectCanvas(imageData), null, "Nothing to do without effects");
		assert.strictEqual(fill.getTransparentWithLum(null), null, "The opacity is kept without effects");

		const lum = new AscFormat.CLumEffect();
		lum.bright = 70000;
		lum.contrast = -70000;
		fill.Effects.push(lum);
		const canvas = fill.getEffectCanvas(imageData);
		const pixels = canvas.getContext("2d").getImageData(0, 0, 2, 1).data;
		assert.deepEqual(Array.from(pixels), [178, 208, 255, 255, 0, 0, 0, 0], "A watermark is faded, transparent pixels stay");
		assert.strictEqual(fill.getEffectCanvas(imageData), canvas, "The result is kept");
		assert.ok(Math.abs(fill.getTransparentWithLum(null) - 76.5) < 0.01, "A faded picture is transparent in PDF");

		lum.contrast = 50000;
		lum.bright = 0;
		assert.deepEqual(fill.getLumTransform(), {gain: 2, offset: -0.5}, "More contrast");
		assert.strictEqual(fill.getTransparentWithLum(200), 200, "Other settings don't change the opacity");

		fill.Effects = [new AscFormat.CGrayscl()];
		const gray = fill.getEffectCanvas(imageData).getContext("2d").getImageData(0, 0, 1, 1).data;
		assert.deepEqual(Array.from(gray), [88, 88, 88, 255], "Grayscale");
	});

	QUnit.test("Records of a shape that the editor doesn't use", function (assert)
	{
		const slide = AddSlide();
		const shape = AddTextShape(slide, "q");
		const record = function (type) {return {type : type, data : new Uint8Array([type, 2, 3])};};
		shape.spPr.keptRecords = [record(5), record(6), record(200)];
		shape.nvSpPr.cNvPr.keptRecords = [record(2), record(200)];
		shape.nvSpPr.nvPr.keptRecords = [record(200)];
		const getTypes = function (object) {return (object.keptRecords || []).map(function (kept) {return kept.type;});};

		const spPr = ReadBack(shape.spPr, function (writer, value) {writer.WriteSpPr(value);}, function (reader)
		{
			const result = new AscFormat.CSpPr();
			reader.ReadSpPr(result);
			return result;
		});
		assert.deepEqual(getTypes(spPr), [5, 6, 200], "3D settings and extensions are saved");
		assert.deepEqual(Array.from(spPr.keptRecords[1].data), [6, 2, 3], "As they were");
		assert.ok(spPr.geometry && spPr.Fill, "The other settings are still read");

		// Word has a reader of its own
		const ofWord = ReadBack(shape.spPr, function (writer, value) {writer.WriteSpPr(value);}, function (reader)
		{
			const loader = AscCommon.pptx_content_loader;
			const old = [loader.stream, loader.Reader];
			const result = new AscFormat.CSpPr();
			loader.stream = reader.stream;
			loader.Reader = reader;
			loader.ReadSpPr(result);
			loader.stream = old[0];
			loader.Reader = old[1];
			return result;
		});
		assert.deepEqual(getTypes(ofWord), [5, 6, 200], "Also in Word");

		const nvSpPr = ReadBack(shape.nvSpPr, function (writer, value) {writer.WriteUniNvPr(value);}, function (reader)
		{
			return reader.ReadNvUniProp(shape);
		});
		assert.deepEqual(getTypes(nvSpPr.cNvPr), [2, 200], "Extensions are saved");
		assert.deepEqual(getTypes(nvSpPr.nvPr), [200], "Tags are saved");

		const copy = shape.copy();
		assert.deepEqual(getTypes(copy.spPr), [5, 6, 200], "A copy has the 3D settings and extensions");
		assert.deepEqual(getTypes(copy.nvSpPr.cNvPr), [200], "But not the id of the original");
		assert.deepEqual(getTypes(copy.nvSpPr.nvPr), [200], "And has the tags");
	});

	QUnit.test("Settings of a picture that the editor doesn't use", function (assert)
	{
		const KEPT = AscCommon.Base64.encode(new Uint8Array([1, 0, 0, 0, 65, 0, 200]));
		const unifill = AscFormat.CreateBlipFillUniFillFromUrl("image1.png");
		unifill.fill.kept = KEPT;
		const read = function (reader) {return reader.ReadUniFill();};
		const result = ReadBack(unifill, function (writer, value) {writer.WriteUniFill(value);}, read);
		assert.strictEqual(result.fill.kept, KEPT, "Saved and opened");
		assert.strictEqual(result.createDuplicate().fill.kept, KEPT, "Copied");

		const memory = new AscCommon.CMemory();
		unifill.fill.Write_ToBinary(memory);
		const received = new AscFormat.CBlipFill();
		received.Read_FromBinary(new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition()));
		assert.strictEqual(received.kept, KEPT, "For others and for the server");

		result.fill.setRasterImageId(result.fill.RasterImageId);
		assert.strictEqual(result.fill.kept, KEPT, "The same picture");
		result.fill.setRasterImageId("image2.png");
		assert.strictEqual(result.fill.kept, null, "Another picture has another original");

		const masks = AscFormat.LOCKS_MASKS;
		const lock = function (mask, value) {return AscFormat.fUpdateLocksValue(0, mask, value);};
		assert.strictEqual(AscFormat.mergeLocks(lock(masks.noChangeArrowheads, true) | lock(masks.noChangeAspect, true), lock(masks.noChangeAspect, false) | lock(masks.noMove, true)),
			lock(masks.noChangeArrowheads, true) | lock(masks.noChangeAspect, false) | lock(masks.noMove, true), "Locks of a frame and its picture");
		const isFree = function (name) {return "preferRelativeResize" === name || masks[name] * 2 < masks.preferRelativeResize;};
		assert.ok(Object.keys(masks).every(isFree), "Its bits are not those of a lock");
	});

	QUnit.test("Round adjust handles of a custom shape stay round", function (assert)
	{
		const geometry = AscFormat.ExecuteNoHistory(function ()
		{
			const result = new AscFormat.Geometry();
			result.AddHandleXY("adj1", "0", "50000", undefined, undefined, undefined, "l", "t");
			result.AddHandlePolar("adj2", "4200000", "6600000", "adj3", "0", "100", "hc", "b");
			return ReadBack(result, function (writer, value) {writer.WriteGeometry(value);}, function (reader) {return reader.ReadGeometry();});
		}, this, []);
		assert.strictEqual(geometry.ahXYLstInfo.length, 1, "Straight");
		assert.strictEqual(geometry.ahXYLstInfo[0].gdRefX, "adj1");
		assert.strictEqual(geometry.ahPolarLstInfo.length, 1, "Round");
		const handle = geometry.ahPolarLstInfo[0];
		assert.deepEqual([handle.gdRefAng, handle.minAng, handle.maxAng, handle.gdRefR, handle.minR, handle.maxR, handle.posX, handle.posY],
			["adj2", "4200000", "6600000", "adj3", "0", "100", "hc", "b"]);
	});

	QUnit.test("Objects that are shown as a picture", function (assert)
	{
		const slide = AddSlide();
		const image = AscFormat.ExecuteNoHistory(function ()
		{
			const result = AscFormat.DrawingObjectsController.prototype.createImage("media/image1.png", 0, 0, 20, 20);
			result.setParent(slide);
			return result;
		}, this, []);
		image.keptRecords = [{type : 200, data : new Uint8Array([1, 2])}];
		image.keptImage = "media/image1.png";
		const save = function (value)
		{
			const writer = new AscCommon.CBinaryFileWriter();
			writer.WriteImage(value);
			const reader = new AscCommon.BinaryPPTYLoader();
			reader.stream = new AscCommon.FileStream(writer.data, writer.pos);
			reader.TempMainObject = slide;
			return reader.ReadPic(reader.stream.GetUChar());
		};

		const result = save(image);
		assert.deepEqual(Array.from(result.keptRecords[0].data), [1, 2], "The object is saved with its picture");
		assert.ok(save(result).keptRecords, "Again");
		assert.ok(save(image.copy()).keptRecords, "And with a copy");

		image.blipFill.RasterImageId = "https://host/media/image1.png?md5=1";
		assert.ok(save(image).keptRecords, "The address of the picture doesn't matter");
		image.blipFill.RasterImageId = "media/image2.png";
		assert.strictEqual(save(image).keptRecords, undefined, "Another picture doesn't stand for the object");
	});

	QUnit.test("A video keeps its file and settings when it gets another picture", function (assert)
	{
		const slide = AddSlide();
		const video = AscFormat.ExecuteNoHistory(function ()
		{
			const result = AscFormat.DrawingObjectsController.prototype.createImage("https://host/media/image1.png?md5=1.2", 0, 0, 20, 20, "video.mp4");
			result.setParent(slide);
			return result;
		}, this, []);
		video.keptRecords = [{type : 202, data : new Uint8Array([1, 2])}, {type : 200, data : new Uint8Array([3])}];
		video.keptImage = "image1.png";
		const save = function (value)
		{
			const writer = new AscCommon.CBinaryFileWriter();
			writer.WriteImage(value);
			const reader = new AscCommon.BinaryPPTYLoader();
			reader.stream = new AscCommon.FileStream(writer.data, writer.pos);
			reader.TempMainObject = slide;
			return reader.ReadPic(reader.stream.GetUChar());
		};
		const getTypes = function (value) {return (value.keptRecords || []).map(function (record) {return record.type;});};

		assert.deepEqual(getTypes(save(video)), [202, 200], "All is saved");
		video.blipFill.RasterImageId = "image1.png";
		assert.strictEqual(video.getMediaFileName(), "image1.mp4");
		AscFormat.ExecuteNoHistory(function () {video.replacePicture("https://host/media/image2.png");}, this, []);
		assert.strictEqual(video.getImageUrl(), "https://host/media/image2.png");
		assert.strictEqual(video.getMediaFileName(), "image1.mp4", "It is still the same video");
		assert.deepEqual(getTypes(save(video)), [202], "The settings belong to the video");
		assert.strictEqual(save(video).getMediaFileName(), "image1.mp4", "Saved with its name");
		AscFormat.ExecuteNoHistory(function () {video.replacePicture("https://host/media/image3.png");}, this, []);
		assert.strictEqual(video.getMediaFileName(), "image1.mp4", "Again");

		video.nvPicPr.nvPr.unimedia = null;
		assert.deepEqual(getTypes(save(video)), [], "Without a video there is nothing to set");
	});

	QUnit.test("Name and size of an embedded object stay when it gets another picture", function (assert)
	{
		const slide = AddSlide();
		const object = AscFormat.ExecuteNoHistory(function ()
		{
			const result = new AscFormat.COleObject();
			result.setBlipFill(AscFormat.CreateBlipFillUniFillFromUrl("media/image1.png").fill);
			result.setSpPr(new AscFormat.CSpPr());
			result.setApplicationId("Excel.Chart.8");
			result.setDrawAspect(AscFormat.EOLEDrawAspect.oledrawaspectIcon);
			result.setPixSizes(100, 50);
			result.setParent(slide);
			return result;
		}, this, []);
		object.keptRecords = [{type : 201, data : new Uint8Array([1, 2])}, {type : 200, data : new Uint8Array([3])}];
		object.keptImage = "media/image1.png";
		const save = function (value)
		{
			const writer = new AscCommon.CBinaryFileWriter();
			writer.WriteImage(value);
			const reader = new AscCommon.BinaryPPTYLoader();
			reader.stream = new AscCommon.FileStream(writer.data, writer.pos);
			reader.TempMainObject = slide;
			return reader.ReadPic(reader.stream.GetUChar());
		};
		const getTypes = function (value) {return (value.keptRecords || []).map(function (record) {return record.type;});};

		const copy = object.copy();
		assert.strictEqual(copy.m_nDrawAspect, AscFormat.EOLEDrawAspect.oledrawaspectIcon, "A copy is shown as an icon too");
		assert.deepEqual(getTypes(save(copy)), [201, 200], "All is saved");
		object.blipFill.RasterImageId = "media/image2.png";
		assert.deepEqual(getTypes(save(object)), [201], "The name doesn't depend on the picture");
	});

	QUnit.test("Macro of a shape or a chart", function (assert)
	{
		const slide = AddSlide();
		const shape = AddTextShape(slide, "q");
		shape.setMacro("[0]!Macro1");
		assert.strictEqual(shape.copy().macro, "[0]!Macro1", "Copied with the shape");

		const chart = builderApi.CreateChart("bar", [[1, 2]], ["a"], [1, 2], 3600000, 3600000, 24).Drawing;
		chart.setParent(slide);
		assert.notOk(chart.copy().macro, "Nothing to copy");
		chart.setMacro("[0]!Macro2");
		assert.strictEqual(chart.copy().macro, "[0]!Macro2", "Copied with the chart");

		const writer = new AscCommon.CBinaryFileWriter();
		writer.WriteGrFrame(chart);
		const reader = new AscCommon.BinaryPPTYLoader();
		reader.stream = new AscCommon.FileStream(writer.data, writer.pos);
		reader.TempMainObject = slide;
		reader.presentation = slide.presentation;
		reader.stream.GetUChar();
		assert.strictEqual(reader.ReadGrFrame().macro, "[0]!Macro2", "Saved and opened");
	});

	QUnit.test("Animations of SmartArt parts keep their target", function (assert)
	{
		const id = "{AFBF704B-0639-4268-9020-F20199E7E4B7}";
		const slide = AddSlide();
		const shape = AddTextShape(slide, "q");
		const spTgt = new AscFormat.CSpTgt();
		spTgt.setSpid(shape.Id);
		spTgt.setGraphicEl(new AscFormat.CGraphicEl());
		spTgt.graphicEl.setDgmId(id);

		const writer = new AscCommon.CBinaryFileWriter();
		writer.WriteRecord1(0, spTgt, function (target) {target.toPPTY(writer);});
		const reader = new AscCommon.BinaryPPTYLoader();
		reader.stream = new AscCommon.FileStream(writer.data, writer.pos);
		reader.stream.GetUChar();
		const connected = [];
		reader.AddConnectedObject = function (object) {connected.push(object);};
		const result = new AscFormat.CSpTgt();
		result.fromPPTY(reader);
		assert.strictEqual(result.graphicEl.dgmId, id, "Saved and opened");
		assert.strictEqual(connected.indexOf(result.graphicEl), -1, "It is not looked up among the drawings of the slide");
		assert.strictEqual(spTgt.createDuplicate({}).graphicEl.dgmId, id, "Copied");

		const json = new AscJsonConverter.WriterToJSON().SerGraphicEl(spTgt.graphicEl);
		assert.strictEqual(new AscJsonConverter.ReaderFromJSON().GraphicElFromJSON(json).dgmId, id, "Kept in JSON");
	});

	QUnit.test("Center of a radial gradient", function (assert)
	{
		function Create(rect, rotate)
		{
			const unifill = new AscFormat.CUniFill();
			unifill.setFill(new AscFormat.CGradFill());
			[[255, 0, 0], [0, 0, 255]].forEach(function (color, index)
			{
				const stop = new AscFormat.CGs();
				stop.setPos(index * 100000);
				stop.setColor(AscFormat.CreateUniColorRGB(color[0], color[1], color[2]));
				unifill.fill.addColor(stop);
			});
			unifill.fill.setPath(new AscFormat.GradPath());
			unifill.fill.path.setPath(0);
			unifill.fill.path.setRect(rect);
			unifill.fill.rotateWithShape = rotate;
			return unifill;
		}
		function SaveAndOpen(unifill)
		{
			const writer = new AscCommon.CBinaryFileWriter();
			writer.WriteRecord1(0, unifill, writer.WriteUniFill);
			const reader = new AscCommon.BinaryPPTYLoader();
			reader.stream = new AscCommon.FileStream(writer.data, writer.pos);
			reader.stream.GetUChar();
			return reader.ReadUniFill();
		}
		function GetRect(unifill)
		{
			const rect = unifill.fill.path.rect;
			return rect && [rect.l, rect.t, rect.r, rect.b];
		}

		const unifill = Create(new AscFormat.CSrcRect(20, 50, 80, 100), true);
		const saved = SaveAndOpen(unifill);
		assert.deepEqual(GetRect(saved), [20, 50, 80, 100], "Saved and opened");
		assert.strictEqual(saved.fill.path.path, 0, "The kind of gradient is kept");
		assert.strictEqual(saved.fill.colors.length, 2, "The colors are kept");
		assert.strictEqual(saved.fill.rotateWithShape, true, "Rotation with the shape is kept");
		assert.strictEqual(SaveAndOpen(Create(null, false)).fill.rotateWithShape, false, "No rotation with the shape is kept");
		assert.notOk(GetRect(SaveAndOpen(Create(null, null))), "No center is made up");
		assert.strictEqual(SaveAndOpen(Create(null, null)).fill.rotateWithShape, null, "No rotation is made up");

		const copy = unifill.createDuplicate();
		assert.deepEqual(GetRect(copy), [20, 50, 80, 100], "Copied");
		assert.ok(copy.IsIdentical(unifill), "The copy is the same");
		copy.fill.path.setRect(new AscFormat.CSrcRect(0, 0, 0, 0));
		assert.notOk(copy.IsIdentical(unifill), "Another center is a difference");

		const json = new AscJsonConverter.WriterToJSON().SerGradFill(unifill.fill);
		assert.deepEqual(GetRect({fill : new AscJsonConverter.ReaderFromJSON().GradFillFromJSON(json)}), [20, 50, 80, 100], "Kept in JSON");

		const writer = AscCommon.History.BinaryWriter;
		const start = writer.GetCurPosition();
		unifill.fill.path.Write_ToBinary(writer);
		const reader = new AscCommon.FT_Stream2(writer.data.slice(start, writer.GetCurPosition()), writer.GetCurPosition() - start);
		const received = new AscFormat.GradPath();
		received.Read_FromBinary(reader);
		assert.deepEqual(GetRect({fill : {path : received}}), [20, 50, 80, 100], "Sent to other editors");

		const edited = saved.createDuplicate();
		AscFormat.CorrectUniFill({type : Asc.c_oAscFill.FILL_TYPE_GRAD, fill : {
			GradType : Asc.c_oAscFillGradType.GRAD_PATH, Positions : [0, 60000]
		}}, edited, Asc.editor.getEditorId());
		assert.strictEqual(edited.fill.colors[1].pos, 60000, "A stop is moved in the fill settings");
		assert.deepEqual(GetRect(edited), [20, 50, 80, 100], "The center stays there");

		assert.deepEqual(new AscFormat.GradPath().getCircle(0, 0, 40, 20), {x : 20, y : 10, r : 20}, "Without a center it is the middle");
		copy.fill.path.setRect(new AscFormat.CSrcRect(0, 0, 0, 0));
		assert.deepEqual(copy.fill.path.getCircle(10, 10, 40, 50), {x : 10, y : 10, r : 50}, "From the corner to the opposite corner");
	});

	function CreateGradient(stops, lin)
	{
		const unifill = new AscFormat.CUniFill();
		unifill.setFill(new AscFormat.CGradFill());
		stops.forEach(function (values)
		{
			const stop = new AscFormat.CGs();
			stop.setPos(values[0]);
			stop.setColor(AscFormat.CreateUniColorRGB(values[1], values[2], values[3]));
			stop.color.RGBA = {R : values[1], G : values[2], B : values[3], A : values[4] === undefined ? 255 : values[4]};
			unifill.fill.addColor(stop);
		});
		unifill.fill.setLin(lin);
		return unifill;
	}

	QUnit.test("Colors between the stops of a gradient", function (assert)
	{
		// The green value of the drawn stops at the given place
		function GetValue(unifill, pos)
		{
			const stops = unifill.fill.getDrawingStops();
			const index = Math.max(1, stops.findIndex(stop => stop.pos >= pos));
			const [start, end] = [stops[index - 1], stops[index]];
			const from = start.color.RGBA.G;
			return Math.round(from + (end.color.RGBA.G - from) * (pos - start.pos) / (end.pos - start.pos));
		}
		const black = [0, 0, 0, 0];
		const white = [100000, 255, 255, 255];
		// Measured in PowerPoint, Word and Excel
		[45, 87, 125, 157, 187, 209, 228, 242, 251].forEach(function (expected, index)
		{
			const pos = (index + 1) * 10000;
			assert.ok(Math.abs(GetValue(CreateGradient([black, white]), pos) - expected) <= 3, "From black to white at " + pos);
			const back = CreateGradient([[0, 255, 255, 255], [100000, 0, 0, 0]]);
			assert.ok(Math.abs(GetValue(back, 100000 - pos) - expected) <= 3, "From white to black at " + (100000 - pos));
		});

		const unifill = CreateGradient([black, [100000, 255, 255, 255, 0]]);
		assert.strictEqual(unifill.fill.getDrawingStops()[4].color.RGBA.A, 128, "Transparency is even");
		assert.strictEqual(unifill.fill.colors.length, 2, "The gradient itself stays");

		[
			[[black, [50000, 128, 128, 128], white], "Three stops"],
			[[[20000, 0, 0, 0], white], "Not from the edge"],
			[[black, [80000, 255, 255, 255]], "Not to the edge"],
			[[black, [100000, 0, 0, 0, 0]], "One color"]
		].forEach(function (test)
		{
			assert.strictEqual(CreateGradient(test[0]).fill.getDrawingStops().length, test[0].length, test[1]);
		});

		unifill.fill.isCellFill = true;
		assert.strictEqual(unifill.createDuplicate().fill.getDrawingStops().length, 2, "A cell in Excel");
	});

	QUnit.test("Gradient without an angle", function (assert)
	{
		function Create(angle, scale)
		{
			const lin = new AscFormat.GradLin();
			lin.setAngle(angle);
			lin.setScale(scale);
			return CreateGradient([[0, 255, 0, 0], [100000, 255, 255, 0]], lin);
		}
		function SaveAndOpen(unifill)
		{
			const writer = new AscCommon.CBinaryFileWriter();
			writer.WriteRecord1(0, unifill, writer.WriteUniFill);
			const reader = new AscCommon.BinaryPPTYLoader();
			reader.stream = new AscCommon.FileStream(writer.data, writer.pos);
			reader.stream.GetUChar();
			return reader.ReadUniFill().fill.lin;
		}
		assert.strictEqual(SaveAndOpen(Create(null, null)).angle, null, "The missing angle is not made up");
		assert.strictEqual(SaveAndOpen(Create(null, null)).scale, null, "Nor is the scale");
		assert.strictEqual(SaveAndOpen(Create(0, false)).angle, 0);
		assert.strictEqual(SaveAndOpen(Create(0, false)).scale, false);

		const slide = AddSlide();
		const shape = AddTextShape(slide, "q");
		const fills = shape.Get_Theme().themeElements.fmtScheme.fillStyleLst;
		const old = fills[2];
		fills[2] = Create(2700000, false);
		function GetAngle(lin, styleIndex)
		{
			const style = AscFormat.CreateDefaultShapeStyle();
			style.fillRef.setIdx(styleIndex);
			shape.setStyle(style);
			const fill = Create(0, false);
			fill.fill.setLin(lin);
			shape.spPr.setFill(fill);
			shape.recalcStyle && shape.recalcStyle();
			shape.recalcFill();
			shape.recalculate();
			return shape.brush.fill.lin.angle;
		}
		assert.strictEqual(GetAngle(Create(null, false).fill.lin, 3), 2700000, "From the gradient of the style");
		assert.strictEqual(GetAngle(null, 3), 2700000, "Without a direction at all");
		assert.strictEqual(shape.spPr.Fill.fill.lin, null, "The shape itself stays");
		assert.strictEqual(GetAngle(Create(null, false).fill.lin, 0), 0, "The style has no gradient");
		assert.strictEqual(GetAngle(Create(0, false).fill.lin, 3), 0, "The own angle counts");
		fills[2] = old;
	});

	QUnit.test("Fonts of a theme for other scripts", function (assert)
	{
		const scheme = new AscFormat.FontScheme();
		scheme.setName("Office");
		scheme.majorFont.setLatin("Calibri");
		scheme.majorFont.setEA("");
		scheme.majorFont.setCS("");
		const kept = new AscWord.KeptValues();
		kept.Add("f0", "Calibri\n\n020F0302020204030204\n");
		kept.Add("fonts", AscCommon.Base64.encode(new Uint8Array([1, 2, 3])));
		scheme.majorFont.setKept(kept);

		const writer = new AscCommon.CBinaryFileWriter();
		writer.StartRecord(0);
		writer.WriteFontCollection(scheme.majorFont);
		writer.EndRecord();
		const loader = new AscCommon.BinaryPPTYLoader();
		loader.stream = new AscCommon.FileStream(writer.data, writer.pos);
		loader.stream.GetUChar();
		const result = new AscFormat.FontScheme();
		loader.ReadFontCollection(result.majorFont);
		assert.strictEqual(result.majorFont.latin, "Calibri", "Latin font");
		assert.ok(kept.IsEqual(result.majorFont.kept), "Fonts and descriptions come back");
		assert.ok(kept.IsEqual(scheme.createDuplicate().majorFont.kept), "Also in a copy");
		assert.strictEqual(scheme.createDuplicate().name, "Office", "The copy has the name");
	});

	function ReadRecord(write, read)
	{
		const writer = new AscCommon.CBinaryFileWriter();
		write(writer);
		const loader = new AscCommon.BinaryPPTYLoader();
		loader.stream = new AscCommon.FileStream(writer.data, writer.pos);
		loader.presentation = logicDocument;
		return read(loader, writer.pos);
	}

	QUnit.test("Custom shows follow their slides", function (assert)
	{
		const slides = [AddSlide(), AddSlide()];
		const deleted = AddSlide();
		const presentation = {Slides : slides.slice().reverse(), custShowList : [
			{name : "Both", id : 0, slides : [slides[0], deleted, slides[1], slides[0]]},
			{name : "Deleted", id : 1, slides : [deleted]}
		]};
		const result = {custShowList : []};
		ReadRecord(function (writer) {
			writer.WriteCustomShows(presentation);
		}, function (loader, length) {
			assert.strictEqual(loader.stream.GetUChar(), AscCommon.c_nCustomShowsRecord, "Type of the record");
			loader.ReadCustomShows(result);
			assert.strictEqual(loader.stream.cur, length, "All of it is read");
		});
		assert.deepEqual(result.custShowList, [{name : "Both", id : 0, slides : [1, 0, 1]}], "New places of the slides, without a deleted slide and an empty show");
	});

	QUnit.test("The default shape of a theme keeps its text settings", function (assert)
	{
		const shape = new AscFormat.DefaultShapeDefinition();
		shape.bodyPr.lIns = 18288 / 36000;
		shape.bodyPr.upright = true;
		shape.lstStyle.levels[0] = new CParaPr();
		shape.lstStyle.levels[0].DefaultRunPr = new CTextPr();
		shape.lstStyle.levels[0].DefaultRunPr.FontSize = 13;
		const result = ReadRecord(function (writer) {
			writer.WriteRecord1(1, shape, writer.WriteDefaultShapeDefinition);
		}, function (loader, length) {
			loader.stream.GetUChar();
			const read = loader.ReadDefaultShapeProperties();
			assert.strictEqual(loader.stream.cur, length, "All of it is read");
			return read;
		});
		assert.ok(Math.abs(result.bodyPr.lIns - 18288 / 36000) < 0.001, "Margin");
		assert.strictEqual(result.bodyPr.upright, true, "Text stays upright");
		assert.strictEqual(result.lstStyle.levels[0].DefaultRunPr.FontSize, 13, "Text size");
	});

	QUnit.test("Sections follow their slides", function (assert)
	{
		const slides = [0, 1, 2, 3, 4, 5].map(AddSlide);
		const sectionList = [
			{id : "{A}", name : "First & only", slides : slides.slice(0, 2)},
			{id : "{B}", name : "Empty", slides : []},
			{id : "{C}", name : "Second", slides : slides.slice(2, 5)}
		];
		const save = function (order)
		{
			const presentation = {Slides : order, sectionList : sectionList};
			const result = {sectionList : []};
			ReadRecord(function (writer) {
				writer.WriteSections(presentation);
			}, function (loader, length) {
				assert.strictEqual(loader.stream.GetUChar(), AscCommon.c_nSectionsRecord, "Type of the record");
				loader.ReadSections(result);
				assert.strictEqual(loader.stream.cur, length, "All of it is read");
			});
			return result.sectionList.map(function (section) {return section.id + section.name + section.slides.join();});
		};
		const [a, b, c, d, e, added] = slides;
		assert.deepEqual(save([a, b, c, d, e]), ["{A}First & only0,1", "{B}Empty", "{C}Second2,3,4"], "Unchanged");
		assert.deepEqual(save([added, a, b, c, d, e]), ["{A}First & only0,1,2", "{B}Empty", "{C}Second3,4,5"], "New slide at the start");
		assert.deepEqual(save([a, b, added, c, e]), ["{A}First & only0,1,2", "{B}Empty", "{C}Second3,4"], "New and deleted slide");
		assert.deepEqual(save([b, c, d, a, e]), ["{A}First & only0", "{B}Empty", "{C}Second1,2,3,4"], "A moved slide goes to the section around it");
		assert.deepEqual(save([c, d, e, a, b]), ["{C}Second0,1,2", "{A}First & only3,4", "{B}Empty"], "Moved section");
		assert.deepEqual(save([c, d]), ["{A}First & only", "{B}Empty", "{C}Second0,1"], "All slides of a section deleted");
		assert.deepEqual(AscCommon.getSectionsForSlides([], slides), [], "No sections");
	});

	QUnit.test("Authors of comments stay as they are in the file", function (assert)
	{
		const CreateAuthor = function (name, initials, color, account) {
			const author = new AscCommon.CCommentAuthor();
			author.Name = name;
			author.Id = color + 5;
			author.LastId = 9;
			author.setFileAuthor({Initials : initials, ColorIndex : color, UserId : account, ProviderId : account && "AD"});
			return author;
		};
		const CreateComment = function (name, replies) {
			const data = new AscCommon.CCommentData();
			data.m_sUserName = name;
			data.m_aReplies = replies || [];
			return {Data : data, x : 0, y : 0};
		};
		const GetAuthors = function (presentation) {
			return Object.values(presentation.CommentAuthors).map(function (author) {
				return [author.Name, author.Initials, author.ColorIndex, author.UserId, author.ProviderId];
			});
		};
		const presentation = Object.create(AscCommonSlide.CPresentation.prototype);
		presentation.CommentAuthors = {};
		presentation.fileCommentAuthors = {
			"Anna Berg" : CreateAuthor("Anna Berg", "XY", 4, "S::anna@example.com::1"),
			"Without comments" : CreateAuthor("Without comments", "", 2, null)
		};
		presentation.comments = {comments : []};
		presentation.writecomments = [];
		presentation.Slides = [{slideComments : {comments : [CreateComment("New User", [CreateComment("Anna Berg").Data])]}}];
		presentation.CalculateComments();

		const expected = [
			["New User", "NU", null, null, null],
			["Anna Berg", "XY", 4, "S::anna@example.com::1", "AD"],
			["Without comments", "", 2, null, null]
		];
		assert.deepEqual(GetAuthors(presentation), expected, "New authors come first, authors without comments stay");
		assert.deepEqual(Object.values(presentation.CommentAuthors).map(function (author) {return author.Id;}), [1, 2, 3], "Ids");
		assert.deepEqual(presentation.Slides[0].writecomments.map(function (comment) {return comment.WriteAuthorId;}), [1, 2], "Authors of the comments");

		const saved = {CommentAuthors : {}, fileCommentAuthors : {}};
		ReadRecord(function (writer) {
			writer.WriteCommentAuthors(presentation);
		}, function (loader, length) {
			loader.stream.GetUChar();
			new AscCommon.CPres().readCommentAuthors(loader.stream, saved);
			assert.strictEqual(loader.stream.cur, length, "All of it is read");
		});
		expected[0][2] = 0;
		assert.deepEqual(GetAuthors(saved), expected, "Saved and opened again");

		presentation.keptAuthors = [];
		presentation.CalculateComments();
		assert.strictEqual(GetAuthors(presentation).length, 2, "Modern authors without comments are kept elsewhere");
	});

	QUnit.test("Replies that the interface makes anew stay the ones of the file", function (assert)
	{
		const Create = function (name, text, time, guid, replies) {
			const data = new AscCommon.CCommentData();
			data.m_sUserName = name;
			data.m_sText = text;
			data.m_sTime = time;
			data.m_sGuid = guid;
			data.m_aReplies = replies || [];
			return data;
		};
		const old = Create("Ann", "text", "1", "a", [Create("Bo", "yes", "2", "b"), Create("Bo", "yes", "3", "c"), Create("Ann", "no", "4", "d")]);
		const changed = Create("Ann", "text", "1", "new", [Create("Bo", "yes", "3", "new1"), Create("Ann", "maybe", "4", "new2"), Create("Bo", "more", "5", "new3")]);
		changed.KeepFileData(old);
		assert.deepEqual([changed.m_sGuid].concat(changed.m_aReplies.map(function (reply) {return reply.m_sGuid;})), ["a", "c", "d", "new3"], "One reply deleted, one changed, one new");
	});

	QUnit.test("Modern comments keep what the editor doesn't use", function (assert)
	{
		const ids = [1, 2, 3].map(function (n) {return "{0000000" + n + "-0000-4000-8000-000000000000}";});
		const kept = ids.map(function (id, i) {
			return [{type : AscCommon.c_nCommentIdsRecord, data : [i, 1]}, {type : AscCommon.c_nKeptCommentRecord, data : [i, 2, 3]}];
		});
		function CreateComment(index, parent)
		{
			const comment = new AscCommon.CWriteCommentData();
			comment.Data = new AscCommon.CCommentData();
			comment.Data.m_sText = "Text " + index;
			comment.Data.m_sTime = comment.Data.m_sOOTime = "1791972000000";
			comment.Data.m_sUserId = "S::user@example.com::1";
			comment.Data.m_sUserName = "User";
			comment.Data.m_sGuid = ids[index];
			comment.WriteAuthorId = 1;
			comment.WriteCommentId = index + 1;
			comment.WriteParentAuthorId = parent ? 1 : 0;
			comment.WriteParentCommentId = parent || 0;
			comment.Calculate();
			return comment;
		}
		// Reads what the slide has saved, as if the file was opened
		function Reopen(slide, keptComments)
		{
			return ReadRecord(function (writer) {
				writer.WriteComments(4, slide.writecomments, keptComments);
			}, function (loader) {
				const target = AddSlide();
				logicDocument.keptComments = undefined;
				loader.stream.GetUChar();
				loader.ReadComments(target.writecomments);
				target.Load_Comments({});
				return target;
			});
		}

		const source = {writecomments : [CreateComment(0), CreateComment(1, 1), CreateComment(2)]};
		const all = {};
		ids.forEach(function (id, i) {all[id] = kept[i];});
		const slide = Reopen(source, all);
		assert.deepEqual(logicDocument.keptComments, all, "Records of comments and of a reply");
		const comments = slide.slideComments.comments;
		assert.strictEqual(comments.length, 2, "Comments");
		assert.strictEqual(comments[0].Data.m_aReplies[0].m_sText, "Text 1", "The reply is shown with its comment");

		const changed = comments[0].Data.createDuplicate();
		changed.SetText("Changed");
		slide.changeComment(comments[0].Id, changed);
		comments.splice(1, 1); // The test editor has no interface that removeComment could tell
		logicDocument.CalculateComments();
		const result = Reopen(slide, logicDocument.keptComments);
		assert.deepEqual(Object.keys(logicDocument.keptComments), ids.slice(0, 2), "A changed comment keeps them, a deleted one doesn't");
		assert.strictEqual(result.slideComments.comments[0].Data.m_sText, "Changed", "The new text");
		logicDocument.keptComments = undefined;
	});

	QUnit.test("Hidden objects", function (assert)
	{
		const slide = AddSlide();
		const isHidden = function (shape) {return AscCommon.IsHiddenObj(shape);};
		const hide = function (shape) {shape.getCNvProps().setIsHidden(true);};
		const shapes = ["one", "hidden", "three", "four"].map(function (text) {return AddTextShape(slide, text);});
		slide.graphicObjects.resetSelection();
		slide.graphicObjects.selectObject(shapes[2], 0);
		slide.graphicObjects.selectObject(shapes[3], 0);
		slide.graphicObjects.createGroup();
		const group = shapes[2].group;
		hide(shapes[1]);
		hide(shapes[3]);

		const controller = slide.graphicObjects;
		controller.selectAll();
		assert.deepEqual(controller.selectedObjects.map(isHidden), [false, false], "Select all leaves the hidden one out");
		controller.resetSelection();
		controller.selectObject(shapes[0], 0);
		controller.selectNextObject(1);
		assert.ok(controller.selectedObjects[0] === group, "The next object is the next one that shows");
		controller.resetSelection();
		assert.strictEqual(shapes[1].canSelect() || shapes[3].canSelect(), false, "Can't be clicked on, in a group neither");

		assert.notOk(shapes[1].hitInBoundingRect(10, 10), "Not hit");

		const drawn = [];
		slide.cSld.spTree.concat(group.spTree).forEach(function (shape) {shape.draw = function () {drawn.push(shape);};});
		delete group.draw;
		group.draw({isBoundsChecker : function () {return true;}, SaveGrState : function () {}, reset : function () {}, SetIntegerGrid : function () {}});
		assert.ok(1 === drawn.length && shapes[2] === drawn[0], "Only what shows in a group is drawn");
		slide.cSld.spTree.concat(group.spTree).forEach(function (shape) {delete shape.draw;});

		const target = AddSlide();
		const count = slide.cSld.spTree.length;
		ReadRecord(function (writer) {
			writer.WriteSpTree(slide.cSld.spTree);
		}, function (loader) {
			loader.TempMainObject = target;
			loader.stream.Skip2(5); // the record of the list
			const length = loader.stream.GetULong();
			assert.strictEqual(length, count, "Written");
			const result = [];
			for (let i = 0; i < length; ++i)
			{
				loader.stream.Skip2(5); // the record of the object
				result.push(loader.ReadSpTreeElement());
			}
			assert.deepEqual(result.map(isHidden), slide.cSld.spTree.map(isHidden), "Read on a slide");
			assert.deepEqual(result[result.length - 1].spTree.map(isHidden), [false, true], "Read in a group");
		});

		assert.strictEqual(slide.createDuplicate().cSld.spTree.filter(isHidden).length, 1, "In a copy of the slide");
	});

	QUnit.test("The size of an embedded object", function (assert)
	{
		function Reopen(width, height)
		{
			return ReadRecord(function (writer) {
				writer.StartRecord(0);
				writer.WriteOleInfo({m_sApplicationId : "Equation.3", m_nPixWidth : width, m_nPixHeight : height});
				writer.EndRecord();
			}, function (loader) {
				const stream = loader.stream;
				stream.GetUChar();
				stream.GetULong();
				stream.GetUChar();
				const result = {};
				for (let type = stream.GetUChar(); type !== AscCommon.g_nodeAttributeEnd; type = stream.GetUChar())
				{
					if (type === 0)
						stream.GetString2();
					else if (type === 2 || type === 3)
						result[type] = stream.GetULong();
					else
						stream.GetUChar();
				}
				return result;
			});
		}
		for (let twips = 1; twips < 3000; twips += 7)
		{
			const result = Reopen(twips / 15, (twips + 1) / 15);
			if (result[2] !== twips || result[3] !== twips + 1)
				assert.deepEqual(result, {2 : twips, 3 : twips + 1});
		}
		assert.deepEqual(Reopen(null, null), {}, "Without a size");
	});

	QUnit.test("View settings", function (assert)
	{
		const save = function (viewPr) {
			return ReadRecord(function (writer) {
				writer.StartRecord(4);
				viewPr.toPPTY(writer);
				writer.EndRecord();
			}, function (loader) {
				return loader.ReadViewProps();
			});
		};
		const source = new AscFormat.CViewPr();
		source.setLastView(2);
		source.setShowComments(false);
		source.keptRecords = [1, 2, 3, 4, 6].map(function (type) {return {type : type, data : new Uint8Array([type, 7])};});
		source.addVerticalGuide();
		source.addHorizontalGuide();
		assert.strictEqual(save(source).slideViewPr.cSldViewPr.guideLst.length, 2, "Guides of the file");

		source.slideViewPr.cSldViewPr.markImpliedGuides();
		source.setSnapToGrid(true); // makes a copy
		const result = save(save(source.createDuplicate()));
		assert.strictEqual(result.lastView, 2, "Last view");
		assert.strictEqual(result.showComments, false, "Comments");
		assert.deepEqual(result.keptRecords.map(function (record) {return [record.type, Array.from(record.data)];}),
			[1, 2, 3, 4, 6].map(function (type) {return [type, [type, 7]];}), "Views the editor doesn't have");
		assert.strictEqual(result.slideViewPr.cSldViewPr.snapToGrid, true, "Grid");
		assert.strictEqual(result.slideViewPr.cSldViewPr.guideLst.length, 0, "Not the guides that were added on opening");

		source.slideViewPr.cSldViewPr.guideLst[0].setPos(100);
		assert.strictEqual(save(source).slideViewPr.cSldViewPr.guideLst.length, 2, "Unless one was moved");
	});

	QUnit.test("Notes that were added on opening", function (assert)
	{
		const slide = AddSlide();
		slide.setNotes(AscCommonSlide.CreateNotes());
		assert.notOk(slide.notes.isUnused(), "Empty notes of the file are saved");
		slide.notes.isImplied = true;
		assert.ok(slide.notes.isUnused(), "Added ones are not");
		slide.notes.getBodyShape().getDocContent().GetElement(0).AddToParagraph(new AscWord.CRunText(65));
		assert.notOk(slide.notes.isUnused(), "Unless they have text");
	});

	QUnit.test("Parts the editor doesn't use are saved again", function (assert)
	{
		const parts = [{name : "ext", xml : "<p:ext uri=\"{1}\"/>"}, {name : "ext", xml : "<p:ext uri=\"{2}\"/>"}];
		const master = AscCommonSlide.CreateNotesMaster();
		master.keptParts = parts;
		const result = ReadRecord(function (writer) {
			writer.WriteNoteMaster(master);
		}, function (loader) {
			return loader.ReadNoteMaster();
		});
		assert.deepEqual(result.keptParts, parts, "Both extensions of a master");

		const types = result.cSld.spTree.map(function (sp) {return sp.getPlaceholderType();});
		assert.deepEqual(types, [AscFormat.phType_hdr, AscFormat.phType_dt, AscFormat.phType_sldImg, AscFormat.phType_body, AscFormat.phType_ftr, AscFormat.phType_sldNum],
			"A new notes master has one of each placeholder");
	});

	QUnit.test("What the editor doesn't know about a theme is saved again", function (assert)
	{
		const parts = [{name : "custClrLst", xml : "<a:custClrLst/>"}, {name : "ext", xml : "<a:ext uri=\"{1}\"/>"}];
		const result = AscFormat.ExecuteNoHistory(function () {
			const theme = logicDocument.slideMasters[0].Theme.createDuplicate();
			theme.keptParts = parts;
			return ReadRecord(function (writer) {
				writer.WriteTheme(theme.createDuplicate());
			}, function (loader) {
				return loader.ReadTheme();
			});
		}, this, []);
		assert.deepEqual(result.keptParts, parts, "Also from a copy");
	});

	QUnit.test("Empty font names of a theme stay empty", function (assert)
	{
		let fontMap = null;
		const theme = AscFormat.ExecuteNoHistory(function () {
			const theme = logicDocument.slideMasters[0].Theme.createDuplicate();
			const fonts = theme.themeElements.fontScheme;
			[fonts.majorFont, fonts.minorFont].forEach(function (collection)
			{
				collection.setLatin("Georgia");
				collection.setEA("");
				collection.setCS("");
			});
			return ReadRecord(function (writer) {
				writer.WriteTheme(theme);
				fontMap = writer.font_map;
			}, function (loader) {
				return loader.ReadTheme();
			});
		}, this, []);
		const fonts = theme.themeElements.fontScheme;
		assert.deepEqual([fonts.minorFont.latin, fonts.minorFont.ea, fonts.minorFont.cs, fonts.majorFont.ea, fonts.majorFont.cs],
			["Georgia", "", "", "", ""], "Saved and read again");
		assert.strictEqual(fonts.checkFont("+mn-lt"), "Georgia");
		assert.strictEqual(fonts.checkFont("+mn-ea"), "Arial", "The editor needs a font to draw with");
		assert.strictEqual(fonts.checkFont("+mj-cs"), "Arial");
		assert.notOk("" in fontMap, "No font without a name to load");
	});

	// A record without attributes, but with one record in it
	const RECORD = AscCommon.Base64.encode(new Uint8Array([7, 0, 0, 0, 250, 251, 9, 0, 0, 0, 0]), 0, 11);

	QUnit.test("Actions, sounds and settings of links are saved again", function (assert)
	{
		const getLink = function (action)
		{
			const link = new AscFormat.CT_Hyperlink();
			link.id = "";
			link.action = action;
			link.snd = RECORD;
			link.highlightClick = true;
			return link;
		};
		const readDrawing = function (loader) {
			const cNvPr = new AscFormat.CNvPr();
			loader.ReadCNvPr(cNvPr);
			return cNvPr;
		};
		// The converter writes the action, the editor can't do anything with it
		const file = {id : 5, name : "End", hlinkClick : getLink("ppaction://hlinkshowjump?jump=endshow"), hlinkHover : getLink("ppaction://hlinkshowjump?jump=nextslide")};
		AscFormat.ExecuteNoHistory(function ()
		{
			const write   = function (writer, value) {writer.Write_cNvPr(value);};
			const drawing = ReadBack(file, write, readDrawing);
			assert.strictEqual(drawing.hlinkClick, null, "Nothing to click in the editor");
			assert.strictEqual(drawing.hlinkHover.snd, RECORD, "Sound of an action the editor knows");
			assert.deepEqual(drawing.keptRecords.map(function (record) {return record.type;}), [0], "The action is there");

			const again = ReadBack(drawing.createDuplicate(), write, readDrawing);
			assert.deepEqual(again.keptRecords, drawing.keptRecords, "Copied and saved again");
			assert.strictEqual(again.hlinkHover.highlightClick, true);

			drawing.setHlinkClick(getLink("ppaction://hlinkshowjump?jump=firstslide"));
			const replaced = ReadBack(drawing, write, readDrawing);
			assert.strictEqual(replaced.keptRecords, undefined, "A new link replaces it");
			assert.strictEqual(replaced.hlinkClick.id, "ppaction://hlinkshowjump?jump=firstslide");

			const writeRun = function (writer, link)
			{
				writer.WriteUChar(AscCommon.g_nodeAttributeStart);
				writer.WriteUChar(AscCommon.g_nodeAttributeEnd);
				writer.WriteRecord1(7, link, writer.Write_Hyperlink2);
			};
			const readRun = function (loader) {return loader.ReadRunProperties();};
			const textPr  = ReadBack(file.hlinkClick, writeRun, readRun);
			assert.strictEqual(textPr.hlink, undefined, "Text without a link in the editor");
			assert.ok(textPr.Kept.Get("r7"));
			assert.strictEqual(ReadBackTextPr(textPr).Kept.Get("r7"), textPr.Kept.Get("r7"), "Action of text");

			const known = ReadBack(file.hlinkHover, writeRun, readRun);
			const link  = {Value : known.hlink.id, tooltip : "tip"};
			const saved = ReadBack(known, function (writer, pr) {writer.WriteRunProperties(pr, link);}, readRun);
			assert.deepEqual([saved.hlink.snd, saved.hlink.highlightClick, saved.hlink.tooltip], [RECORD, true, "tip"], "Settings of the link of text");
			assert.strictEqual(ReadBackTextPr(known).hlink, undefined, "Not after the link was removed");
		}, this, []);
	});

	QUnit.test("Text in space and repeated gradients are saved again", function (assert)
	{
		const throughHistory = function (source, target)
		{
			const memory = new AscCommon.CMemory();
			source.Write_ToBinary(memory);
			const size   = memory.GetCurPosition();
			const stream = new AscCommon.FT_Stream2(memory.GetData(0, size), size);
			target.Read_FromBinary(stream);
			assert.strictEqual(stream.cur, size, "All of it is read");
			return target;
		};
		AscFormat.ExecuteNoHistory(function ()
		{
			const bodyPr = new AscFormat.CBodyPr();
			bodyPr.kept = CreateKept({"r2" : RECORD, "r3" : RECORD});
			const readBody = function (loader) {return loader.ReadBodyPr();};
			const saved = ReadBack(bodyPr.createDuplicate(), function (writer, value) {writer.WriteBodyPr(value);}, readBody);
			assert.deepEqual(saved.kept.Values, bodyPr.kept.Values, "Text in space");
			assert.deepEqual(throughHistory(bodyPr, new AscFormat.CBodyPr()).kept.Values, bodyPr.kept.Values, "History");
			const merged = new AscFormat.CBodyPr();
			merged.merge(bodyPr);
			assert.ok(merged.kept.IsEqual(bodyPr.kept));

			const fill = new AscFormat.CGradFill();
			[0, 100000].forEach(function (pos)
			{
				const stop = new AscFormat.CGs();
				stop.pos   = pos;
				stop.color = AscFormat.CreateUniColorRGB(1, 2, 3);
				fill.addColor(stop);
			});
			fill.kept = CreateKept({"flip" : 3, "tileRect" : RECORD});
			const uniFill = new AscFormat.CUniFill();
			uniFill.fill = fill.createDuplicate();
			const result = ReadBack(uniFill, function (writer, value) {writer.WriteUniFill(value);}, function (loader) {return loader.ReadUniFill();});
			assert.deepEqual(result.fill.kept.Values, fill.kept.Values, "Gradient");
			assert.ok(throughHistory(fill, new AscFormat.CGradFill()).IsIdentical(fill), "History");
			result.fill.kept = undefined;
			assert.notOk(result.fill.IsIdentical(fill));
		}, this, []);
	});

	QUnit.test("Settings of the end of a paragraph are saved again", function (assert)
	{
		const kept = CreateKept({"p3" : "mark", "f3" : "Arial\n0\n020B0604020202020204\n34"});
		const shape = AddTextShape(AddSlide(), "Text");
		const paragraph = shape.getDocContent().GetElement(0);
		const textPr = new AscWord.CTextPr();
		textPr.Kept = kept;
		textPr.RFonts.SetAll("Arial");
		AscCommon.History.Create_NewPoint();
		paragraph.TextPr.Apply_TextPr(textPr);
		const result = AscFormat.ExecuteNoHistory(function () {
			return ReadRecord(function (writer) {
				writer.WriteRecord1(0, paragraph, writer.WriteParagraph);
			}, function (loader) {
				loader.stream.GetUChar();
				return loader.ReadParagraph(shape.getDocContent());
			});
		}, this, []);
		assert.deepEqual(result.TextPr.Value.Kept.Values, kept.Values, "Saved and opened");

		const binary = AscCommon.History.Points[AscCommon.History.Index].Items.map(function (item) {return item.Data;}).filter(function (change) {
			return change.Type === AscDFH.historyitem_TextPr_KeptValues;
		});
		assert.strictEqual(binary.length, 1, "One change for the others in the document");
		AscTest.Editor.WordControl.m_oLogicDocument.Document_Undo();
		assert.strictEqual(paragraph.TextPr.Value.Kept, undefined, "Undo");
	});

	QUnit.test("Controls of a slide are saved again", function (assert)
	{
		const read = function (reader)
		{
			const cSld = new AscFormat.CSld();
			reader.ReadCSld(cSld);
			return cSld;
		};
		const cSld = new AscFormat.CSld();
		cSld.keptRecords = [{type : 2, data : new Uint8Array([0, 1, 0, 0, 0, 7])}];
		const result = AscFormat.ExecuteNoHistory(function ()
		{
			return ReadBack(cSld, function (writer, value) {writer.WriteCSld(value);}, read);
		}, this, []);
		assert.strictEqual(result.keptRecords.length, 1);
		assert.deepEqual([result.keptRecords[0].type, Array.from(result.keptRecords[0].data)], [2, [0, 1, 0, 0, 0, 7]]);
	});

	QUnit.test("A copy has the controls and kept parts of the original, also on the server", function (assert)
	{
		const slide = AddSlide();
		const shape = AddTextShape(slide, "Text");
		const record = function (type, size) {return {type : type, data : new Uint8Array(size).fill(type)};};
		const show = function (object) {return (object.keptRecords || []).map(function (kept) {return [kept.type, kept.data.length, kept.data[kept.data.length - 1]];});};
		slide.cSld.keptRecords = [record(2, 3000000)]; // more than one change can hold
		shape.spPr.keptRecords = [record(5, 3)];
		const image = new AscFormat.CImageShape();
		image.keptRecords = [record(200, 4)];
		image.keptImage   = "bl\u00e5.png";

		const logicDocument = AscTest.Editor.WordControl.m_oLogicDocument;
		logicDocument.StartAction(0);
		const copy      = slide.createDuplicate();
		const copyImage = image.copy();
		logicDocument.FinalizeAction();
		const copyShape = copy.cSld.spTree[0];
		const expected  = [[[2, 3000000, 2]], [[5, 3, 5]], [[200, 4, 200]]];
		const getAll    = function () {return [copy.cSld, copyShape.spPr, copyImage].map(show);};
		assert.deepEqual(getAll(), expected, "Copied");

		const owners  = [copy, copyShape.spPr, copyImage];
		const changes = AscCommon.History.Points[AscCommon.History.Index].Items.map(function (item) {return item.Data;}).filter(function (change) {
			return -1 !== owners.indexOf(change.Class) && (change.Type & 0xFFFF) > 100;
		});
		assert.ok(changes.length > 9, "Large ones are split");
		const clear = function () {
			[copy.cSld, copyShape.spPr, copyImage].forEach(function (object) {object.keptRecords = undefined; object.keptImage = undefined;});
		};

		// As the server does it: the changes of the file on a new object, and without what only browsers have
		clear();
		const browserOnly = {TextDecoder : window.TextDecoder, TextEncoder : window.TextEncoder};
		window.TextDecoder = window.TextEncoder = undefined;
		changes.forEach(function (change) {
			const writer = new AscCommon.CMemory();
			writer.WriteLong(change.Type);
			change.WriteToBinary(writer);
			const reader = new AscCommon.FT_Stream2(writer.data, writer.GetCurPosition());
			const loaded = new AscDFH.changesFactory[reader.GetLong()](change.Class);
			loaded.ReadFromBinary(reader);
			loaded.Load();
		});
		Object.assign(window, browserOnly);
		assert.deepEqual(getAll(), expected, "From the changes");
		assert.strictEqual(copyImage.keptImage, "bl\u00e5.png");

		changes.slice().reverse().forEach(function (change) {change.Undo();});
		assert.deepEqual(getAll(), [[], [], []], "Undo");
		changes.forEach(function (change) {change.Redo();});
		assert.deepEqual(getAll(), expected, "Redo");
	});

	QUnit.test("New shapes, lines and text boxes start with the defaults of the theme", function (assert)
	{
		const slide = AddSlide();
		AscFormat.ExecuteNoHistory(function () {
			const theme = AscFormat.GetDefaultTheme().createDuplicate();
			const createDefaults = function (color, inset, level) {
				const defaults = new AscFormat.DefaultShapeDefinition();
				const line = new AscFormat.CLn();
				line.setW(color * 1000);
				defaults.spPr.setLn(line);
				defaults.spPr.setFill(AscFormat.CreateSolidFillRGBA(color, 0, 0, 255));
				defaults.bodyPr.lIns = inset;
				if (level) {
					defaults.lstStyle.levels[0] = new AscCommonWord.CParaPr();
					defaults.lstStyle.levels[0].Jc = AscCommon.align_Right;
				}
				return defaults;
			};
			const create = function (preset) {
				const track = new AscFormat.NewShapeTrack(preset, 10, 10, theme, slide.Layout.Master, slide.Layout, slide, 0, slide.graphicObjects);
				track.track({}, 60, 60);
				return track.getShape(false, AscTest.DrawingDocument, slide.graphicObjects);
			};
			const getRed = function (shape) {return shape.spPr.Fill && shape.spPr.Fill.fill.color ? shape.spPr.Fill.fill.color.color.RGBA.R : null;};

			assert.strictEqual(create("rect").txBody, null, "Nothing to set for the text");
			theme.spDef = createDefaults(11, 0, true);
			theme.lnDef = createDefaults(12, 5);
			theme.txDef = createDefaults(13, 7, true);

			const shape = create("rect");
			assert.deepEqual([getRed(shape), shape.spPr.ln.w, shape.txBody.bodyPr.lIns, shape.txBody.lstStyle.levels[0].Jc], [11, 11000, 0, AscCommon.align_Right], "Shape");
			const line = create("line");
			assert.deepEqual([line.spPr.ln.w, !!line.txBody], [12000, false], "Line");
			const arrow = create("straightConnector1WithArrow");
			assert.deepEqual([arrow.spPr.ln.w, arrow.spPr.ln.tailEnd.type], [12000, AscFormat.LineEndType.Arrow], "Arrow");
			const box = create("textRect");
			assert.deepEqual([getRed(box), box.spPr.ln.w, box.txBody.bodyPr.lIns, box.txBody.bodyPr.wrap, box.txBody.lstStyle.levels[0].Jc],
				[13, 13000, 7, AscFormat.nTWTSquare, AscCommon.align_Right], "Text box");
			assert.strictEqual(theme.lnDef.spPr.ln.tailEnd, null, "The theme stays as it was");
		}, this, []);
	});

	QUnit.test("The creation id of a slide is saved, but not copied", function (assert)
	{
		const id = 4011969123; // Over the limit of signed numbers
		const slide = AddSlide();
		slide.cSld.creationId = id;
		const result = ReadRecord(function (writer) {
			writer.WriteSlide(slide);
		}, function (loader) {
			return loader.ReadSlide(0);
		});
		assert.strictEqual(result.cSld.creationId, id, "Saved and opened");
		assert.strictEqual(slide.createDuplicate().cSld.creationId, undefined, "The copy is another slide");
	});


	QUnit.test("Settings of tables are saved again", function (assert)
	{
		const effects = "AwAAAAECAw=="; // 3 bytes with their length
		const border = function (setLine)
		{
			const line = new AscFormat.CLn();
			line.setW(36000);
			line.setFill(AscFormat.CreateSolidFillRGB(255, 0, 0));
			setLine(line);
			const result = new CDocumentBorder();
			line.fillDocumentBorder(result);
			return result;
		};
		const dashed = border(function (line) {line.setPrstDash(0); line.setCap(1);});
		const double = border(function (line) {line.setCmpd(0);});
		const custom = border(function (line) {line.setCustDash([500000, 200000]);});
		const plain  = border(function () {});
		assert.strictEqual(plain.Line, undefined, "Nothing to keep for a plain line");
		assert.deepEqual([plain.GetDash(), plain.GetLines()], [null, null], "A plain line");
		assert.strictEqual(dashed.GetDash().length, 2, "Dashes are drawn");
		assert.strictEqual(double.GetLines().length, 3, "Two lines and the gap between them are drawn");
		assert.notOk(dashed.IsEqual(plain), "Another kind of line");

		const inHistory = function (value, empty)
		{
			const writer = new AscCommon.CMemory();
			value.WriteToBinary(writer);
			empty.ReadFromBinary(new AscCommon.FT_Stream2(writer.data, writer.pos));
			return empty;
		};
		assert.ok(inHistory(dashed, new CDocumentBorder()).IsEqual(dashed), "Dashes in the history");
		assert.ok(inHistory(custom, new CDocumentBorder()).IsEqual(custom), "Own dashes in the history");

		const cell = {Pr : new CTableCellPr(), Row : {Table : {Pr : {}}}, Content : {Content : []}};
		cell.Pr.TableCellBorders.Left  = dashed;
		cell.Pr.TableCellBorders.Top   = double;
		cell.Pr.TableCellBorders.TL2BR = custom;
		cell.Pr.TableCellBorders.TR2BL = plain;
		cell.Pr.TextDirection = Asc.c_oAscCellTextDirection.BTLR;
		cell.Pr.VAlign = AscFormat.getCellVAlign(3);
		cell.Pr.Kept = CreateKept({"a4" : 1, "a7" : 0, "vert" : 5, "anchor" : 3, "r7" : effects});
		const readCell = function ()
		{
			return ReadBack(cell, function (writer, value) {writer.WriteTableCell(value);}, function (reader)
			{
				const pr = new CTableCellPr();
				reader.stream.Skip2(5); // the length of the record around it, and the type of the properties
				reader.ReadCellProps(pr);
				return pr;
			});
		};
		let result = readCell();
		assert.ok(result.TableCellBorders.Left.IsEqual(dashed), "Dashed border");
		assert.ok(result.TableCellBorders.Top.IsEqual(double), "Double border");
		assert.ok(result.TableCellBorders.TL2BR.IsEqual(custom), "Diagonal border with own dashes");
		assert.ok(result.TableCellBorders.TR2BL.IsEqual(plain), "The other diagonal border");
		assert.ok(result.Kept.IsEqual(cell.Pr.Kept), "Settings that the editor doesn't use");

		cell.Pr.TextDirection = Asc.c_oAscCellTextDirection.LRTB;
		cell.Pr.VAlign = AscFormat.getCellVAlign(4);
		result = readCell();
		assert.deepEqual([result.Kept.Get("vert"), result.Kept.Get("anchor")], [1, 4], "Changed by the user");

		const tablePr = new CTablePr();
		tablePr.BidiVisual = true;
		tablePr.Kept = CreateKept({"effects" : effects});
		assert.ok(inHistory(tablePr, new CTablePr()).Is_Equal(tablePr), "Table in the history");
		assert.ok(tablePr.Copy().Is_Equal(tablePr), "Copied table");
		const props = ReadBack({props : tablePr, look : new AscCommon.CTableLook(true)}, function (writer, value) {writer.WriteTableProps(value);},
			function (reader) {return reader.ReadTablePr();}).props;
		assert.deepEqual([props.BidiVisual, props.Kept.Get("effects")], [true, effects], "Right-to-left table with effects");
	});
	QUnit.test("Settings of the slideshow are kept", function (assert)
	{
		const settings = new AscFormat.CShowPr();
		settings.browse = true;
		settings.showScrollbar = false;
		settings.kiosk = {restart : 5000};

		const copy = settings.Copy();
		assert.strictEqual(copy.showScrollbar, false, "No scrollbar in a copy");
		assert.strictEqual(copy.kiosk.restart, 5000, "Time until the restart in a copy");

		const writer = new AscCommon.CMemory();
		settings.Write_ToBinary(writer);
		const history = new AscFormat.CShowPr();
		history.Read_FromBinary(new AscCommon.FT_Stream2(writer.data, writer.pos));
		assert.strictEqual(history.showScrollbar, false, "No scrollbar in the history");
		assert.strictEqual(history.kiosk.restart, 5000, "Time until the restart in the history");
	});

	QUnit.test("Table styles are saved again", function (assert)
	{
		const record = "AwAAAAECAw==";
		const part = new CTableStylePr();
		part.TextPr.Bold = true;
		part.TextPr.Italic = false;
		part.TableCellPr.Kept = CreateKept({"r7" : record});
		part.TablePr.TableBorders.InsideV = new CDocumentBorder();
		part.TablePr.TableBorders.InsideV.Value = AscWord.BorderType.single;
		part.TablePr.TableBorders.InsideV.Unifill = AscFormat.CreateSolidFillRGB(1, 2, 3);
		part.TableCellPr.TableCellBorders.TL2BR = part.TablePr.TableBorders.InsideV.Copy();
		const read = function (reader) {return reader.ReadTableStylePart();};
		const result = ReadBack(part, function (writer, value) {writer.WriteTableStylePart(value);}, read);
		assert.deepEqual([result.TextPr.Bold, result.TextPr.Italic], [true, false], "Bold without a font or a color");
		assert.ok(result.TablePr.TableBorders.InsideV, "Inner borders of a part");
		assert.ok(result.TableCellPr.TableCellBorders.TL2BR, "Diagonal border");
		assert.strictEqual(result.TableCellPr.Kept.Get("r7"), record, "3D look");

		const whole = ReadBack(part, function (writer, value) {writer.WriteTableStylePartWH(value, new CTablePr());}, read);
		assert.strictEqual(whole.TextPr.Bold, true, "Bold text of the whole table");
		assert.ok(whole.TableCellPr.TableCellBorders.Left, "No line in a style of the editor");

		const ofFile = new CTablePr();
		ofFile.Kept = CreateKept({"file" : 1});
		const kept = ReadBack(part, function (writer, value) {writer.WriteTableStylePartWH(value, ofFile);}, read);
		assert.strictEqual(kept.TableCellPr.TableCellBorders.Left, undefined, "A border that the file doesn't mention");
	});

	QUnit.test("Columns of a table with merged cells", function (assert)
	{
		// Rows 1 and 2: the columns 1 and 2 are one cell
		function MergedTable()
		{
			const slide = AddSlide();
			logicDocument.Add_FlowTable(3, 4);
			const frame = slide.cSld.spTree.find(function (drawing) {return drawing.isTable && drawing.isTable();});
			const table = frame.graphicObject;
			Recalculate(frame);
			table.SelectRange(1, 1, 2, 2);
			table.MergeTableCells();
			Recalculate(frame);
			table.RemoveSelection();
			return {frame : frame, table : table};
		}
		function Recalculate(frame)
		{
			frame.recalcInfo.recalculateTable = true;
			frame.recalculate();
		}
		function Spans(table)
		{
			return table.Content.map(function (row) {return row.Content.map(function (cell) {return cell.GetGridSpan();});});
		}
		function Grid(table)
		{
			return table.TableGridCalc.map(function (width) {return Math.round(width);});
		}
		const merged = [[1, 1, 1], [1, 2], [1, 2], [1, 1, 1]];

		let {frame, table} = MergedTable();
		assert.deepEqual(Spans(table), merged, "The cells are merged");
		table.CurCell = table.GetRow(0).GetCell(0);
		table.SetColumnWidth(30);
		Recalculate(frame);
		table.CurCell = table.GetRow(1).GetCell(1);
		table.SetColumnWidth(90);
		Recalculate(frame);
		assert.deepEqual(Spans(table), merged, "They stay merged with new widths");
		assert.deepEqual(Grid(table), [30, 45, 45], "The merged cell shares its width among its columns");

		table.DistributeTableCells(true);
		Recalculate(frame);
		assert.deepEqual(Spans(table), merged, "They stay merged when the columns are distributed");
		assert.deepEqual(Grid(table), [40, 40, 40], "All columns have the same width");

		table.CurCell = table.GetRow(0).GetCell(1);
		table.RemoveTableColumn();
		Recalculate(frame);
		assert.deepEqual(Spans(table), [[1, 1], [1, 1], [1, 1], [1, 1]], "The merged cell gets narrower when one of its columns is deleted");
		assert.deepEqual(Grid(table), [40, 40]);
	});

	QUnit.test("Placeholders on a new slide follow the layout", function (assert)
	{
		const master = logicDocument.slideMasters[0];
		master.addTitleLayout();
		const layout = master.sldLayoutLst[master.sldLayoutLst.length - 1];
		assert.ok(layout.cSld.spTree.some(function (sp) {return sp.isPlaceholder() && sp.spPr.xfrm;}), "Layout placeholders have their own transform");

		// The action alone: the test editor can't recalculate thumbnails for a layout added at runtime
		const slidesBefore = logicDocument.Slides.slice();
		AscCommon.History.Create_NewPoint();
		logicDocument.addNextSlideAction(logicDocument.GetAllLayouts().indexOf(layout));
		const slide = logicDocument.Slides.find(function (slide) {return slidesBefore.indexOf(slide) === -1;});
		assert.strictEqual(slide.Layout, layout, "New slide uses the layout");
		const placeholders = slide.cSld.spTree.filter(function (sp) {return sp.isPlaceholder();});
		assert.ok(placeholders.length > 0, "New slide has placeholders");
		placeholders.forEach(function (sp)
		{
			assert.notOk(sp.spPr.xfrm, "Placeholder has no own transform");
			const levels = sp.txBody ? sp.txBody.lstStyle.levels.filter(function (level) {return !!level;}) : [];
			assert.strictEqual(levels.length, 0, "Placeholder has an empty list style");
		});
	});
});
