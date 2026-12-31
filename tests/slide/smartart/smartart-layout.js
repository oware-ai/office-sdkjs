/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	if (AscBuilder.Slide.init)
		AscBuilder.Slide.init();
	logicDocument.addNextSlide(0);
	logicDocument.DrawingDocument.CheckGuiControlColors = function () {};

	const types = Asc.c_oAscSmartArtTypes;
	const cache = AscCommon.g_oBinarySmartArts;
	const allTypes = Object.keys(types).filter(function (name) {return typeof types[name] === "number";});

	// The presets hold the drawing that Office made for the same data
	function CreatePreset(name)
	{
		const smartArt = new AscFormat.SmartArt();
		smartArt.fillByPreset(types[name]);
		const slide = logicDocument.Slides[0];
		smartArt.setParent(slide);
		slide.cSld.spTree = [smartArt];
		return smartArt;
	}

	function GetBoxes(smartArt)
	{
		return smartArt.drawing.spTree.map(function (shape)
		{
			const xfrm = shape.spPr.xfrm;
			return [xfrm.offX, xfrm.offY, xfrm.extX, xfrm.extY];
		});
	}

	// The biggest distance between two drawings, in mm
	function GetDifference(boxes, expected)
	{
		if (boxes.length !== expected.length)
			return Infinity;
		const rest = boxes.slice();
		return expected.reduce(function (result, box)
		{
			const distances = rest.map(function (other)
			{
				return Math.max.apply(null, box.map(function (value, i) {return Math.abs(value - other[i]);}));
			});
			const distance = Math.min.apply(null, distances);
			rest.splice(distances.indexOf(distance), 1);
			return Math.max(result, distance);
		}, 0);
	}

	function RemoveDrawing(smartArt)
	{
		while (smartArt.drawing.spTree.length)
			smartArt.drawing.removeFromSpTreeByPos(0);
	}

	// Texts of the data that are missing in the shapes
	function FillTexts(smartArt)
	{
		const texts = [];
		smartArt.getDataModelFromData().ptLst.list.forEach(function (point)
		{
			if (point.type === AscFormat.Point_type_node || point.type === null)
			{
				const text = "text " + texts.length;
				point.setT(AscFormat.CreateTextBodyFromString(text, logicDocument.DrawingDocument, point));
				texts.push(text);
			}
		});
		return texts;
	}

	function GetText(smartArt)
	{
		return smartArt.drawing.spTree.map(function (shape)
		{
			const content = shape.getDocContent && shape.getDocContent();
			return content ? content.GetText() : "";
		}).join("\n");
	}

	QUnit.module("SmartArt without a drawing", {
		before : function ()
		{
			return cache.checkLoadDrawing().then(function ()
			{
				return Promise.all(allTypes.map(function (name) {return cache.checkLoadData(types[name]);}));
			});
		}
	});

	QUnit.test("Layouts that are the same as in Office", function (assert)
	{
		["VerticalBlockList", "VerticalArrowList", "ChevronList", "BasicChevronProcess", "VerticalProcess", "DescendingBlockList",
			"ContinuousBlockProcess", "HorizontalPictureList", "IncreasingArrowsProcess", "ProcessArrows", "VaryingWidthList",
			"VerticalAccentList", "MultiDirectionalCycle", "BasicProcess"].forEach(function (name)
		{
			const smartArt = CreatePreset(name);
			const expected = GetBoxes(smartArt);
			RemoveDrawing(smartArt);
			smartArt.generateDrawingPart();
			assert.ok(GetDifference(GetBoxes(smartArt), expected) < 2, name);
			assert.ok(smartArt.isDrawingFromData(), name + " isn't written back");
		});
	});

	QUnit.test("Every layout shows all texts", function (assert)
	{
		const substituted = [];
		allTypes.forEach(function (name)
		{
			const smartArt = CreatePreset(name);
			const texts = FillTexts(smartArt);
			RemoveDrawing(smartArt);
			smartArt.generateDrawingPart();
			const text = GetText(smartArt);
			const missing = texts.filter(function (item) {return text.indexOf(item) === -1;});
			assert.deepEqual(missing, [], name);
			if (smartArt.getDrawingLayoutDef() !== smartArt.getLayoutDef())
				substituted.push(name);
		});
		assert.ok(substituted.length < 15, "Layouts that are shown as a block list: " + substituted.join(", "));
	});

	QUnit.test("The drawing of the file stays", function (assert)
	{
		const generated = [];
		allTypes.forEach(function (name)
		{
			const smartArt = CreatePreset(name);
			if (!smartArt.isCanGenerateSmartArt() || smartArt.isEmptyDrawing())
				return;
			const shapes = smartArt.drawing.spTree.slice();
			const boxes = GetBoxes(smartArt);
			AscFormat.ExecuteNoHistory(function () {smartArt.checkDrawingPartAfterRead();}, this, []);
			const isSame = shapes.length === smartArt.drawing.spTree.length && shapes.every(function (shape, i) {return shape === smartArt.drawing.spTree[i];});
			if (!isSame)
				generated.push(name);
			else
				assert.deepEqual(GetBoxes(smartArt), boxes, name);
		});
		assert.deepEqual(generated, [], "Layouts that are generated again");
	});

	QUnit.test("The connections of the file stay", function (assert)
	{
		function GetConnections(smartArt)
		{
			return smartArt.getDataModelFromData().cxnLst.list.map(function (cxn)
			{
				return [cxn.type || AscFormat.Cxn_type_parOf, cxn.srcId, cxn.destId].join(" ");
			});
		}
		const changed = [];
		allTypes.forEach(function (name)
		{
			const smartArt = CreatePreset(name);
			const before = GetConnections(smartArt);
			RemoveDrawing(smartArt);
			smartArt.generateDrawingFromData();
			if (smartArt.smartArtTree)
				smartArt.smartArtTree.updateData();
			const after = GetConnections(smartArt);
			const lost = before.filter(function (cxn) {return after.indexOf(cxn) === -1;});
			if (lost.length)
				changed.push(name);
		});
		// The editor ties the arrows of these to another node than Office does
		assert.deepEqual(changed, ["VerticalBendingProcess", "CircularBendingProcess", "AlternatingFlow", "PieProcess", "TargetList"],
			"Of " + allTypes.length + " layouts");
	});

	QUnit.test("Pasting a slide", function (assert)
	{
		const smartArt = CreatePreset("VerticalBlockList");
		RemoveDrawing(smartArt);
		smartArt.generateDrawingPart();

		const slide = logicDocument.Slides[0].createDuplicate();
		const pasted = slide.cSld.spTree[0];
		pasted.setDrawing(null);
		pasted.removeFromSpTreeByPos(0);
		pasted.setDrawingSource(0);

		const content = new PresentationSelectedContent();
		content.SlideObjects.push(slide);
		logicDocument.InsertContent(content);
		assert.strictEqual(logicDocument.Slides.length, 2, "The slide is there");
		assert.strictEqual(pasted.drawing.spTree.length, smartArt.drawing.spTree.length, "The SmartArt has its shapes");
	});

	QUnit.test("Saving and copying", function (assert)
	{
		function Write(smartArt)
		{
			const writer = new AscCommon.CBinaryFileWriter();
			writer.WriteRecord1(0, smartArt, function () {smartArt.toPPTY(writer);});
			const reader = new AscCommon.BinaryPPTYLoader();
			reader.stream = new AscCommon.FileStream(writer.data, writer.pos);
			reader.stream.GetUChar();
			return reader.ReadSmartArt();
		}

		let smartArt = CreatePreset("VerticalBlockList");
		assert.ok(Write(smartArt).drawing.spTree.length > 0, "The drawing of a file is written");

		RemoveDrawing(smartArt);
		smartArt.generateDrawingPart();
		const result = Write(smartArt);
		assert.ok(result && !(result.drawing && result.drawing.spTree.length), "A generated drawing is not written");
		assert.strictEqual(result.getLayoutDef().uniqueId, smartArt.getLayoutDef().uniqueId, "The layout is kept");

		smartArt = CreatePreset("CircularBendingProcess");
		RemoveDrawing(smartArt);
		smartArt.generateDrawingPart();
		const copy = smartArt.copy();
		assert.ok(copy.isDrawingFromData(), "A copy knows that its drawing was generated");
		assert.strictEqual(copy.getDrawingLayoutDef().uniqueId, smartArt.getDrawingLayoutDef().uniqueId, "A copy has the same layout");
	});
});
