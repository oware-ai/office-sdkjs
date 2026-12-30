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
	AscFormat.CHART_STYLE_MANAGER.init();
	const Api = AscBuilder.Slide.Api;
	const STEP = AscCommonSlide.CHART_BUILD_STEP;
	const BACKGROUND = {step : STEP.gridLegend, series : -3, category : -3};

	// A chart of 2 series with 3 points and a fade for each of the given parts. null: for the whole chart
	function CreateChart(type, parts, change)
	{
		const index = logicDocument.GetSlidesCount();
		logicDocument.addNextSlide(index);
		editor.WordControl.Thumbnails.CalculatePlaces();
		logicDocument.Set_CurPage(index);
		const slide = logicDocument.Slides[index];
		const chart = Api.CreateChart(type, [[1, 2, 3], [3, 2, 1]], ["One", "Two"], ["a", "b", "c"], 4000000, 3000000).Drawing;
		chart.setParent(slide);
		slide.cSld.spTree = [chart];
		if (change)
			change(chart);
		chart.recalculate();
		slide.graphicObjects.resetSelection();
		slide.graphicObjects.selectObject(chart, 0);

		parts.forEach(function ()
		{
			logicDocument.AddAnimation(AscFormat.PRESET_CLASS_ENTR, AscFormat.ENTRANCE_FADE, 0, null, false, false);
		});
		(slide.timing ? slide.timing.getAllAnimEffects() : []).forEach(function (effect, i)
		{
			effect.traverseTimeNodes(function (node)
			{
				if (!parts[i] || !node.cBhvr || !node.cBhvr.tgtEl)
					return;
				const element = new AscFormat.CGraphicEl();
				element.setChartBuildStep(parts[i].step);
				element.setSeriesIdx(parts[i].series);
				element.setCategoryIdx(parts[i].category);
				node.cBhvr.tgtEl.spTgt.setGraphicEl(element);
			});
		});
		return {slide : slide, chart : chart, drawer : new AscFormat.CAnimationPlayer(slide, null).animationDrawer};
	}
	function BySeries(series)
	{
		return {step : STEP.series, series : series, category : -4};
	}
	function ByCategory(category)
	{
		return {step : STEP.category, series : -4, category : category};
	}
	function ByPoint(series, category)
	{
		return {step : STEP.ptInSeries, series : series, category : category};
	}
	// Which parts there are and whether they wait for their effect. "all": the chart is not split
	function GetState(test)
	{
		return test.drawer.getAllAnimationDrawingObjects(test.chart).map(function (object, i, objects)
		{
			const name = object !== test.chart ? object.seriesIdx + ":" + (null === object.pointIdx ? "*" : object.pointIdx) : objects.length > 1 ? "background" : "all";
			return name + (test.drawer.isDrawingHidden(object.GetId()) ? " hidden" : "");
		}).join(", ");
	}
	// The number of shapes that a part, the background or the whole chart draws
	function CountPaths(chart, part)
	{
		const drawer = chart.chartObj;
		const drawPath = drawer.drawPath;
		let count = 0;
		drawer.drawPath = function (path) {if (AscFormat.isRealNumber(path)) count++;};
		if (part)
		{
			chart.drawPart(part, new AscFormat.CSlideBoundsChecker());
		}
		else
		{
			chart.drawInternal(new AscFormat.CSlideBoundsChecker());
		}
		drawer.drawPath = drawPath;
		return count;
	}

	QUnit.module("Animations of the parts of a chart");

	QUnit.test("The parts wait for their effect", function (assert)
	{
		assert.strictEqual(GetState(CreateChart("bar", [BACKGROUND, BySeries(0), BySeries(1)])), "background hidden, 0:* hidden, 1:* hidden");
		assert.strictEqual(GetState(CreateChart("bar", [BySeries(0), BySeries(1)])), "background, 0:* hidden, 1:* hidden", "The background is not animated");
		assert.strictEqual(GetState(CreateChart("lineNormalMarker", [ByCategory(0), ByCategory(1)])), "background, 0:0 hidden, 0:1 hidden, 0:2, 1:0 hidden, 1:1 hidden, 1:2");
		assert.strictEqual(GetState(CreateChart("bar", [ByPoint(0, 1), ByPoint(1, 2)])), "background, 0:0, 0:1 hidden, 0:2, 1:0, 1:1, 1:2 hidden");
		assert.strictEqual(GetState(CreateChart("bar", [BySeries(1), null])), "background hidden, 0:* hidden, 1:* hidden", "An effect of the whole chart has all parts");
		assert.strictEqual(GetState(CreateChart("bar", [null])), "all hidden");
	});

	QUnit.test("The first point of a line without a marker shows nothing", function (assert)
	{
		assert.strictEqual(GetState(CreateChart("lineNormal", [ByCategory(0), ByCategory(1)])), "background, 0:1 hidden, 0:2, 1:1 hidden, 1:2");
	});

	QUnit.test("Series are counted as they are stored", function (assert)
	{
		const test = CreateChart("bar", [BySeries(0), BySeries(1)], function (chart)
		{
			const series = chart.chart.plotArea.charts[0].series;
			series[0].setIdx(4);
			series[0].setOrder(1);
			series[1].setIdx(2);
			series[1].setOrder(0);
		});
		const parts = test.drawer.getAnimatedParts(test.chart.GetId());
		const stored = test.chart.chart.plotArea.charts[0].series;
		[0, 1].forEach(function (i)
		{
			const found = parts.find({chartBuildStep : STEP.series, seriesIdx : i, categoryIdx : -4});
			assert.strictEqual(found.length, 1);
			assert.strictEqual(found[0].series, stored[i]);
		});
	});

	QUnit.test("Charts that are not split are animated as a whole", function (assert)
	{
		assert.strictEqual(GetState(CreateChart("area", [ByCategory(0)])), "all hidden");
		assert.strictEqual(GetState(CreateChart("area", [BySeries(0)])), "background, 0:* hidden, 1:*");
	});

	QUnit.test("All parts together draw the whole chart, each shape once", function (assert)
	{
		["bar", "barStacked", "horizontalBar", "bar3D", "horizontalBar3D", "lineNormalMarker", "scatter", "pie", "pie3D", "doughnut"].forEach(function (type)
		{
			[[BySeries(0)], [ByPoint(0, 0)]].forEach(function (targets)
			{
				const chart = CreateChart(type, []).chart;
				const parts = chart.createAnimationParts(targets.map(function (target)
				{
					return {chartBuildStep : target.step, seriesIdx : target.series, categoryIdx : target.category};
				})).all;
				const whole = CountPaths(chart);
				const background = CountPaths(chart, {isBackground : function () {return true;}, isDrawn : function () {return false;}});
				const counts = parts.map(function (part) {return CountPaths(chart, part);});
				const sum = counts.reduce(function (a, b) {return a + b;}, 0);
				assert.true(counts.length > 0 && !counts.includes(0), type + ": no part is empty");
				assert.strictEqual(background + sum, whole, type);
				assert.false(!!chart.drawnPart, "The chart is drawn as a whole again");
			});
		});
	});

	QUnit.test("A part has its own place", function (assert)
	{
		const test = CreateChart("bar", [ByCategory(0)]);
		const parts = test.drawer.getAnimatedParts(test.chart.GetId()).all;
		const bounds = parts.map(function (part) {return part.bounds;});
		assert.true(bounds[0].r < bounds[1].r && bounds[1].r < bounds[2].r, "From left to right");
		assert.true(bounds[0].h < bounds[1].h && bounds[1].h < bounds[2].h, "As high as the value");
		assert.true(bounds[2].w < test.chart.extX / 4);
	});

	QUnit.test("A line comes with the point that it leads to", function (assert)
	{
		const test = CreateChart("lineNormalMarker", [ByCategory(0)], function (chart)
		{
			chart.getAllSeries().forEach(function (series) {series.setSmooth(false);});
		});
		const parts = test.drawer.getAnimatedParts(test.chart.GetId()).all;
		const lines = parts.map(function (part)
		{
			const drawPaths = [];
			const drawer = test.chart.chartObj;
			const drawPath = drawer.drawPath;
			const paths = drawer.charts[Object.keys(drawer.charts)[0]].paths.series;
			drawer.drawPath = function (path) {drawPaths.push(path);};
			test.chart.drawPart(part, new AscFormat.CSlideBoundsChecker());
			drawer.drawPath = drawPath;
			return paths[part.seriesIdx].map(function (path) {return drawPaths.includes(path);});
		});
		assert.deepEqual(lines.slice(0, 3), [[false, false], [true, false], [false, true]]);
	});
});
