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
	logicDocument.DrawingDocument.CheckGuiControlColors = function () {};

	// A SmartArt with a fade for each of the given parts. null: for the whole graphic
	function CreateSmartArt(getParts)
	{
		const index = logicDocument.GetSlidesCount();
		logicDocument.addNextSlide(index);
		editor.WordControl.Thumbnails.CalculatePlaces();
		logicDocument.Set_CurPage(index);
		const slide = logicDocument.Slides[index];
		const smartArt = new AscFormat.SmartArt();
		smartArt.fillByPreset(Asc.c_oAscSmartArtTypes.BasicProcess);
		smartArt.setParent(slide);
		slide.cSld.spTree = [smartArt];
		slide.graphicObjects.resetSelection();
		slide.graphicObjects.selectObject(smartArt, 0);

		const parts = getParts(smartArt.getAnimationParts());
		parts.forEach(function ()
		{
			logicDocument.AddAnimation(AscFormat.PRESET_CLASS_ENTR, AscFormat.ENTRANCE_FADE, 0, null, false, false);
		});
		slide.timing.getAllAnimEffects().forEach(function (effect, i)
		{
			effect.traverseTimeNodes(function (node)
			{
				if (!parts[i] || !node.cBhvr || !node.cBhvr.tgtEl)
					return;
				const element = new AscFormat.CGraphicEl();
				element.setDgmId(parts[i].id);
				element.setDgmBuildStep(parts[i].step);
				node.cBhvr.tgtEl.spTgt.setGraphicEl(element);
			});
		});
		return {slide : slide, smartArt : smartArt, drawer : new AscFormat.CAnimationPlayer(slide, null).animationDrawer};
	}
	function ToPart(shape)
	{
		return {id : shape.modelId, step : 1};
	}
	function GetHidden(test)
	{
		return [test.smartArt].concat(test.smartArt.getAnimationParts()).map(function (object)
		{
			return test.drawer.isDrawingHidden(object.GetId());
		});
	}

	QUnit.module("Animations of the parts of a SmartArt", {
		before : function ()
		{
			const cache = AscCommon.g_oBinarySmartArts;
			return cache.checkLoadDrawing().then(function ()
			{
				return cache.checkLoadData(Asc.c_oAscSmartArtTypes.BasicProcess);
			});
		}
	});

	QUnit.test("Only the animated parts are hidden before their effect", function (assert)
	{
		const test = CreateSmartArt(function (shapes) {return shapes.slice(0, 2).map(ToPart);});
		const count = test.smartArt.getAnimationParts().length;
		assert.true(count > 2, "The graphic has more parts than the animated ones");
		assert.strictEqual(test.slide.timing.getAllAnimEffects().length, 2);
		assert.deepEqual(GetHidden(test), [false, true, true].concat(new Array(count - 2).fill(false)));
		assert.deepEqual(test.drawer.getAllAnimationDrawingObjects(test.smartArt), [test.smartArt].concat(test.smartArt.getAnimationParts()), "Drawn one by one");
	});

	QUnit.test("Background and whole graphic", function (assert)
	{
		const background = CreateSmartArt(function (shapes) {return [{id : "{0}", step : 0}, ToPart(shapes[1])];});
		assert.deepEqual(GetHidden(background).slice(0, 4), [true, false, true, false]);

		const all = CreateSmartArt(function (shapes) {return [ToPart(shapes[0]), null];});
		assert.false(GetHidden(all).includes(false), "The effect of the whole graphic has all parts");

		const whole = CreateSmartArt(function () {return [null];});
		assert.true(whole.drawer.isDrawingHidden(whole.smartArt.GetId()));
		assert.deepEqual(whole.drawer.getAllAnimationDrawingObjects(whole.smartArt), [whole.smartArt], "Drawn as one picture");
	});

	QUnit.test("The background is drawn without the parts", function (assert)
	{
		const smartArt = CreateSmartArt(function (shapes) {return shapes.map(ToPart);}).smartArt;
		const drawn = [];
		const shapes = smartArt.spTree;
		const draw = AscFormat.CGroupShape.prototype.getAnimTexture;
		AscFormat.CGroupShape.prototype.getAnimTexture = function () {drawn.push(this.spTree.length);};
		smartArt.getAnimTexture(1, false, undefined, true);
		smartArt.getAnimTexture(1, false, undefined, false);
		AscFormat.CGroupShape.prototype.getAnimTexture = draw;
		assert.deepEqual(drawn, [0, 1]);
		assert.strictEqual(smartArt.spTree, shapes);
	});
});
