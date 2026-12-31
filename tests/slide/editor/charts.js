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

	logicDocument.addNextSlide(0);
	logicDocument.Set_CurPage(0);
	const apiSlide = builderApi.GetPresentation().GetSlideByIndex(0);

	function AddApiChart(type, seriesCount, styleIndex)
	{
		const values = [[10, 20, 30], [15, 25, 35], [12, 22, 32]].slice(0, seriesCount);
		const names = ["A", "B", "C"].slice(0, seriesCount);
		const apiChart = builderApi.CreateChart(type, values, names, ["x", "y", "z"], 4051300, 2347595, styleIndex);
		apiSlide.AddObject(apiChart);
		return apiChart;
	}

	// The builder has no waterfall charts: move the data of a bar chart into one
	function AddWaterfallChart()
	{
		const chartSpace = AddApiChart("bar", 1).Chart;
		const plotArea = chartSpace.chart.plotArea;
		const barSeries = chartSpace.getAllSeries()[0];

		const values = new AscFormat.CNumericDimension();
		values.setType(AscFormat.NUMERIC_DIMENSION_TYPE_VAL);
		values.addLevelData(barSeries.getNumLit().createDuplicate());
		const data = new AscFormat.CData();
		data.setId(0);
		data.addDimension(values);
		const chartData = new AscFormat.CChartData();
		chartData.addData(data);
		chartSpace.setChartData(chartData);

		const series = new AscFormat.CSeries();
		series.setLayoutId(AscFormat.SERIES_LAYOUT_WATERFALL);
		series.setDataId(0);
		series.setDataLabels(new AscFormat.CDataLabels());
		const region = new AscFormat.CPlotAreaRegion();
		region.addSeries(series);
		plotArea.removeCharts(0, plotArea.charts.length - 1);
		plotArea.setPlotAreaRegion(region);
		chartSpace.recalculate();
		return chartSpace;
	}

	QUnit.module("Colors of the points");

	QUnit.test("Points have their own colors only if the chart has one series", function (assert)
	{
		function GetColors(chartSpace)
		{
			chartSpace.recalculate();
			return chartSpace.chart.plotArea.charts[0].series[0].getNumPts().map(function (pt)
			{
				const color = pt.brush.fill.color.RGBA;
				return [color.R, color.G, color.B].join();
			});
		}
		function IsVaried(chartSpace)
		{
			const colors = GetColors(chartSpace);
			return colors.some(function (color) {return color !== colors[0];});
		}
		const chartSpace = AddApiChart("bar", 1).Chart;
		const plotArea = chartSpace.chart.plotArea;
		plotArea.charts[0].setVaryColors(true);
		// The builder gives the series a color of its own
		plotArea.charts[0].series[0].setSpPr(null);
		plotArea.charts[0].series[0].removeAllDPts();
		assert.true(IsVaried(chartSpace), "One series");

		const line = AddApiChart("lineNormal", 1).Chart.chart.plotArea.charts[0].createDuplicate();
		plotArea.axId.forEach(function (axis) {line.addAxId(axis);});
		plotArea.addChart(line);
		assert.false(IsVaried(chartSpace), "Columns with a line");
	});

	function GetLabels(chartSpace)
	{
		return chartSpace.getAllSeries()[0].getNumPts().map(function (pt) {return pt.compiledDlb;});
	}

	function GetVisibleLabels(chartSpace)
	{
		return GetLabels(chartSpace).map(function (label) {return !!label;});
	}

	function GetFontSize(content)
	{
		content.SetApplyToAll(true);
		const fontSize = content.GetCalculatedTextPr().FontSize;
		content.SetApplyToAll(false);
		return fontSize;
	}

	function GetLabelFontSizes(chartSpace)
	{
		return GetLabels(chartSpace).map(function (label) {return GetFontSize(label.txBody.content);});
	}

	// labelIndex null: all labels of the series
	function ChangeLabels(chartSpace, labelIndex, change)
	{
		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Unknown);
		chartSpace.selection.dataLbls = 0;
		chartSpace.selection.dataLbl = labelIndex;
		change();
		chartSpace.recalculate();
	}

	function Undo(chartSpace)
	{
		logicDocument.Document_Undo();
		chartSpace.recalculate();
	}

	function Redo(chartSpace)
	{
		logicDocument.Document_Redo();
		chartSpace.recalculate();
	}

	function AddTrendline(series, type, forward, backward)
	{
		const trendline = new AscFormat.CTrendLine();
		trendline.setTrendlineType(type);
		trendline.setForward(forward);
		trendline.setBackward(backward);
		series.addTrendline(trendline);
		return trendline;
	}

	QUnit.module("Charts");

	QUnit.test("Trendline settings of all series", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		const series = chartSpace.getAllSeries();
		function check(expected, message)
		{
			const settings = chartSpace.getAscSettings();
			const actual = [settings.getTrendlineType(), settings.getForecastForward(), settings.getForecastBackward()];
			assert.deepEqual(actual, expected, message);
		}

		check([null, null, null], "No trendline");
		AddTrendline(series[0], AscFormat.st_trendlinetypeLINEAR, 2, 0);
		check([undefined, undefined, undefined], "Only one series has a trendline");
		const trendline = AddTrendline(series[1], AscFormat.st_trendlinetypeLINEAR, 2, 0.5);
		check([AscFormat.st_trendlinetypeLINEAR, 2, undefined], "Only the backward forecast differs");
		trendline.setBackward(0);
		check([AscFormat.st_trendlinetypeLINEAR, 2, 0], "Same trendlines");
	});

	QUnit.test("Error bar type of all series", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		const series = chartSpace.getAllSeries();
		assert.strictEqual(chartSpace.getAscSettings().getErrorBarsValueType(), null, "No error bars");
		series[1].createAllErrBars(AscFormat.st_errvaltypeCUST);
		assert.strictEqual(chartSpace.getAscSettings().getErrorBarsValueType(), undefined, "Only one series has error bars");
		series[0].createAllErrBars(AscFormat.st_errvaltypeCUST);
		assert.strictEqual(chartSpace.getAscSettings().getErrorBarsValueType(), AscFormat.st_errvaltypeCUST, "Same error bars");
	});

	QUnit.test("Trendline equation state", function (assert)
	{
		const chartSpace = AddApiChart("bar", 3).Chart;
		const series = chartSpace.getAllSeries();
		assert.strictEqual(chartSpace.getDisplayTrendlinesEquation(), null, "No trendline");
		AddTrendline(series[0], AscFormat.st_trendlinetypeLINEAR, 0, 0).setTrendlineLbl(new AscFormat.CDLbl());
		assert.strictEqual(chartSpace.getDisplayTrendlinesEquation(), true, "The last series has no trendline");
		AddTrendline(series[1], AscFormat.st_trendlinetypeLINEAR, 0, 0);
		assert.strictEqual(chartSpace.getDisplayTrendlinesEquation(), undefined, "Mixed");
	});

	QUnit.test("Legend entries answer the text body checks", function (assert)
	{
		const chartSpace = AddApiChart("lineNormal", 2).Chart;
		chartSpace.recalculate();
		const entry = chartSpace.chart.legend.calcEntryes[0];
		assert.strictEqual(entry.isControl(), false, "A legend entry is no control");
		assert.strictEqual(entry.getHorizontalRule(), null, "A legend entry is no horizontal line");
	});

	QUnit.test("Change the type of the only series", function (assert)
	{
		const chartSpace = AddApiChart("bar", 1).Chart;
		const plotArea = chartSpace.chart.plotArea;
		plotArea.charts[0].tryCreateNewChartFormSeries(chartSpace.getAllSeries()[0], Asc.c_oAscChartTypeSettings.pie, false);
		assert.strictEqual(plotArea.charts.length, 1, "The empty bar chart is removed");
		assert.strictEqual(plotArea.charts[0].getObjectType(), AscDFH.historyitem_type_PieChart, "The series is in a pie chart");
		assert.strictEqual(chartSpace.getAllSeries().length, 1, "The series is kept");
	});

	QUnit.test("Format data labels of a waterfall chart", function (assert)
	{
		const chartSpace = AddWaterfallChart();
		const initialSize = GetLabelFontSizes(chartSpace)[0];

		ChangeLabels(chartSpace, 1, function ()
		{
			chartSpace.paragraphAdd(new AscCommonWord.ParaTextPr({FontSize : 22}));
		});
		assert.deepEqual(GetLabelFontSizes(chartSpace), [initialSize, 22, initialSize], "Font size of one label");
		Undo(chartSpace);
		assert.deepEqual(GetLabelFontSizes(chartSpace), [initialSize, initialSize, initialSize], "Undo");
		Redo(chartSpace);
		assert.deepEqual(GetLabelFontSizes(chartSpace), [initialSize, 22, initialSize], "Redo");

		ChangeLabels(chartSpace, null, function ()
		{
			chartSpace.paragraphAdd(new AscCommonWord.ParaTextPr({FontSize : 30}));
			const fill = new Asc.asc_CShapeFill();
			fill.type = Asc.c_oAscFill.FILL_TYPE_SOLID;
			fill.fill = new Asc.asc_CFillSolid();
			fill.fill.color = AscCommon.CreateAscColorCustom(255, 0, 0);
			chartSpace.changeFill(fill);
		});
		assert.deepEqual(GetLabelFontSizes(chartSpace), [30, 30, 30], "Font size of all labels");
		GetLabels(chartSpace).forEach(function (label)
		{
			assert.ok(label.brush.isSolidFillRGB(), "Fill of all labels");
		});
	});

	QUnit.test("Remove data labels of a waterfall chart", function (assert)
	{
		const chartSpace = AddWaterfallChart();
		const remove = chartSpace.remove.bind(chartSpace);

		ChangeLabels(chartSpace, 1, remove);
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, false, true], "One label is removed");
		Undo(chartSpace);
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, true, true], "Undo one label");
		Redo(chartSpace);
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, false, true], "Redo one label");

		ChangeLabels(chartSpace, null, remove);
		assert.deepEqual(GetVisibleLabels(chartSpace), [false, false, false], "All labels are removed");
		Undo(chartSpace);
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, false, true], "Undo all labels");
	});

	QUnit.test("Label visibility of a waterfall chart", function (assert)
	{
		function hideAll(target)
		{
			target.setVisibility(new AscFormat.CDataLabelVisibilities());
			target.visibility.setSeriesName(false);
			target.visibility.setCategoryName(false);
			target.visibility.setValue(false);
		}

		const chartSpace = AddWaterfallChart();
		const dataLabels = chartSpace.getAllSeries()[0].dataLabels;
		const label = new AscFormat.CDataLabel();
		label.setIdx(2);
		dataLabels.addDataLabel(label);
		hideAll(label);
		chartSpace.handleUpdateDataLabels();
		chartSpace.recalculate();
		assert.deepEqual(GetVisibleLabels(chartSpace), [true, true, false], "A label with its own visibility");

		hideAll(dataLabels);
		label.visibility.setValue(true);
		chartSpace.handleUpdateDataLabels();
		chartSpace.recalculate();
		assert.deepEqual(GetVisibleLabels(chartSpace), [false, false, true], "Only one label is shown");

		ChangeLabels(chartSpace, null, chartSpace.remove.bind(chartSpace));
		assert.deepEqual(GetVisibleLabels(chartSpace), [false, false, false], "Removing all labels includes that one");
	});

	QUnit.test("Chart style index", function (assert)
	{
		[[1, 1], [48, 48], [0, 2], [49, 2], [201, 2], [-1, 2], [2.5, 2], [NaN, 2], [Infinity, 2], [null, 2], [undefined, 2], ["5", 2]].forEach(function (pair)
		{
			const chartSpace = AddApiChart("bar", 1, pair[0]).Chart;
			assert.strictEqual(chartSpace.style, pair[1], "Style " + pair[0]);
			chartSpace.recalculate();
			assert.ok(chartSpace.chartObj, "Chart with style " + pair[0] + " is calculated");
		});
	});

	QUnit.test("New chart titles get the chart style and keep the given font", function (assert)
	{
		const apiChart = AddApiChart("bar", 2);
		const plotArea = apiChart.Chart.chart.plotArea;
		apiChart.SetTitle("Title", 21, true);
		apiChart.SetHorAxisTitle("Horizontal", 11, true);
		apiChart.SetVerAxisTitle("Vertical", 12, true);
		[
			[apiChart.Chart.chart.title, 21],
			[plotArea.getHorizontalAxis().title, 11],
			[plotArea.getVerticalAxis().title, 12]
		].forEach(function (pair)
		{
			const text = pair[0].tx.rich.content;
			assert.ok(pair[0].spPr, "Title has the shape style of the chart");
			assert.strictEqual(GetFontSize(text), pair[1], "Font size");
			assert.strictEqual(text.Content[0].Content[0].Pr.Bold, true, "Bold");
		});

		apiChart.SetTitle("");
		assert.strictEqual(apiChart.Chart.chart.title, null, "An empty text removes the title");
	});

	QUnit.test("New data labels get the chart style", function (assert)
	{
		const apiChart = AddApiChart("bar", 2);
		const chart = apiChart.Chart.chart.plotArea.charts[0];
		const series = chart.series[0];
		chart.setDLbls(null);
		series.setDLbls(null);
		apiChart.SetShowPointDataLabel(0, 0, false, false, true, false);
		assert.ok(series.dLbls.txPr, "Labels of the series have a text style");
		assert.deepEqual([series.dLbls.showVal, series.dLbls.findDLblByIdx(0).showVal], [false, true], "Only the given label is shown");
		apiChart.SetShowDataLabels(false, false, true, false);
		assert.ok(chart.dLbls.txPr, "Labels of the chart have a text style");
	});

	function Reopen(chartSpace)
	{
		const writer = new AscCommon.BinaryChartWriter(new AscCommon.CMemory(false));
		writer.WriteCT_ChartSpace(chartSpace, undefined, true);
		const data = writer.memory.GetData();
		const stream = AscFormat.CreateBinaryReader(writer.memory.GetBase64Memory(), 0, writer.memory.GetBase64Memory().length);
		const newChartSpace = new AscFormat.CChartSpace();
		new AscCommon.BinaryChartReader(stream).ExternalReadCT_ChartSpace(data.length, newChartSpace, logicDocument);
		return newChartSpace;
	}

	QUnit.test("Settings that a file leaves out keep the meaning they have in Office", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		const forms = AscFormat.CHART_STYLE_FORM;
		let result = Reopen(chartSpace);
		assert.deepEqual([result.roundedCorners, result.chart.legend.overlay, result.getStyleForm()], [false, false, forms.both], "Given settings are kept");

		chartSpace.roundedCorners = null;
		chartSpace.setStyleForm(forms.none);
		chartSpace.chart.legend.overlay = null;
		chartSpace.chart.showDLblsOverMax = null;
		chartSpace.chart.plotArea.charts[0].varyColors = null;
		result = Reopen(chartSpace);
		assert.strictEqual(result.roundedCorners, true, "Corners are round");
		assert.strictEqual(result.chart.legend.overlay, true, "The legend is over the plot area");
		assert.strictEqual(result.getStyleForm(), forms.none, "The missing style is not added");
		assert.notOk(AscFormat.isRealBool(result.chart.showDLblsOverMax), "showDLblsOverMax is not added");
		assert.strictEqual(result.chart.plotArea.charts[0].varyColors, null, "varyColors is not added");

		result = Reopen(result);
		assert.strictEqual(result.getStyleForm(), forms.none, "The style stays missing");
		assert.strictEqual(result.copy().getStyleForm(), forms.none, "Copies have no style either");
		result.setStyle(5);
		result = Reopen(result);
		assert.deepEqual([result.style, result.getStyleForm()], [5, forms.both], "A new style is written");

		result.setStyleForm(forms.old);
		result = Reopen(result);
		assert.deepEqual([result.style, result.getStyleForm()], [5, forms.old], "The old form of the style is kept");
	});

	QUnit.test("Linked workbook keeps its update setting", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		[true, false].forEach(function (value)
		{
			const memory = new AscCommon.CMemory(false);
			new AscCommon.BinaryChartWriter(memory).WriteCT_ExternalData({m_autoUpdate: value});
			const base64 = memory.GetBase64Memory();
			const reader = new AscCommon.BinaryChartReader(AscFormat.CreateBinaryReader(base64, 0, base64.length));
			const result = {};
			reader.bcr.Read1(memory.GetCurPosition(), function (t, l) {return reader.ReadCT_ExternalData(t, l, result);});
			assert.strictEqual(result.m_autoUpdate, value, "autoUpdate " + value);
		});
	});

	QUnit.test("Charts with round corners are drawn", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		chartSpace.setRoundedCorners(true);
		chartSpace.recalculate();
		const area = chartSpace.chartObj.areaChart;
		area.recalculate(chartSpace.chartObj);
		const path = chartSpace.GetPath(area.paths);
		assert.ok(path, "The frame has a path");
	});

	QUnit.test("Lines without a color", function (assert)
	{
		const GetColor = function (line)
		{
			const color = line.Fill.fill.color.RGBA;
			return [color.R, color.G, color.B];
		};
		const chartSpace = AddApiChart("bar", 2).Chart;
		const axis = chartSpace.chart.plotArea.valAx || chartSpace.chart.plotArea.axId.filter(function (item) {return item instanceof AscFormat.CValAx;})[0];
		const Check = function (expected, message)
		{
			chartSpace.recalculateGridLines();
			chartSpace.recalculateAxisTickMark();
			assert.deepEqual([GetColor(axis.compiledMajorGridLines), GetColor(axis.compiledLn), GetColor(axis.compiledTickMarkLn)], [expected, expected, expected], message);
			chartSpace.recalculatePenBrush();
			assert.deepEqual([GetColor(axis.compiledMajorGridLines), GetColor(axis.compiledTickMarkLn)], [expected, expected], message + ", new theme colors");
		};
		const CreateLine = function (fill)
		{
			const line = new AscFormat.CLn();
			line.setW(12700);
			fill && line.setFill(fill);
			const spPr = new AscFormat.CSpPr();
			spPr.setLn(line);
			return spPr;
		};
		const Apply = function (fill)
		{
			axis.setSpPr(CreateLine(fill));
			axis.setMajorGridlines(CreateLine(fill));
		};
		Apply(null);
		Check([134, 134, 134], "Chart with a style");
		Apply(AscFormat.CreateSolidFillRGB(0, 0, 0));
		Check([0, 0, 0], "Black lines of the file");
		Apply(null);
		chartSpace.setStyleForm(AscFormat.CHART_STYLE_FORM.none);
		Check([0, 0, 0], "Chart without a style");
	});

	QUnit.test("Legend without a position is on the right", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		const legend = chartSpace.chart.legend;
		const GetPlace = function (position)
		{
			legend.legendPos = position;
			chartSpace.recalcInfo.recalculateLegend = true;
			chartSpace.handleUpdateInternalChart();
			chartSpace.recalculate();
			return [legend.x, legend.y, legend.extX, legend.extY];
		};
		const right = GetPlace(Asc.c_oAscChartLegendShowSettings.right);
		assert.notDeepEqual(GetPlace(Asc.c_oAscChartLegendShowSettings.bottom), right, "The bottom is another place");
		assert.deepEqual(GetPlace(null), right, "Place");
		assert.strictEqual(legend.legendPos, null, "The file still gives no position");
		assert.strictEqual(legend.getPropsPos(), legend.isOverlay() ? Asc.c_oAscChartLegendShowSettings.rightOverlay : Asc.c_oAscChartLegendShowSettings.right, "Shown in the settings");
	});

	QUnit.test("Axis steps leave room for the labels", function (assert)
	{
		const chartSpace = AddApiChart("bar", 2).Chart;
		const axis = chartSpace.chart.plotArea.axId.filter(function (item) {return item instanceof AscFormat.CValAx;})[0];
		assert.ok(chartSpace.getAxisLabelHeight(axis) > 0, "Labels have a height");
		axis.setDelete(true);
		assert.strictEqual(chartSpace.getAxisLabelHeight(axis), 0, "An axis that is not shown needs no room");
		axis.setDelete(false);

		// every font has the same size in the tests
		const GetSteps = function (labelHeight)
		{
			chartSpace.getAxisLabelHeight = function () {return labelHeight;};
			chartSpace.handleUpdateInternalChart();
			chartSpace.recalculate();
			return axis.scale.length - 1;
		};
		const count = GetSteps(0.1);
		// the labels of the other axis and half a label at the top take room as well
		const height = chartSpace.chartObj.plotAreaHeight;
		const tight = height / (count + 1.5);
		assert.strictEqual(GetSteps(tight * 0.95), count, "Labels that fit change nothing");
		const fewer = GetSteps(tight * 1.05);
		assert.ok(fewer < count, "Fewer steps: " + count + " > " + fewer);
		assert.ok(fewer * tight * 1.05 < height, "Labels don't touch each other");
	});

	QUnit.test("Steps of a horizontal axis are the ones Office uses", function (assert)
	{
		const POINT = 25.4 / 72;
		const chartSpace = AddApiChart("horizontalBar", 1).Chart;
		const axis = chartSpace.chart.plotArea.axId.filter(function (item) {return item instanceof AscFormat.CValAx;})[0];
		chartSpace.recalculate();
		const drawer = chartSpace.chartObj;
		chartSpace.chart.legend = null;
		// category labels of 22 points and digits of half the text size
		const GetSteps = function (min, max, width, size, step)
		{
			chartSpace.extX = width * POINT;
			chartSpace.getAxisLabelFontSize = function () {return size;};
			chartSpace.getAxisLabelWidth = function (item, values)
			{
				return POINT * (item !== axis ? 22 : 0.553 * size * Math.max.apply(null, values.map(function (value) {return String(value).length;})));
			};
			drawer.plotAreaWidth = (width - 27) * POINT;
			const values = drawer._getArrayDataValues(step, min, max, null, null);
			const result = drawer._correctDataValuesFromSize({
				arrayValues : values, step : step, axisMin : min, axisMax : max, manualMin : null, manualMax : null, axis : axis
			}, chartSpace);
			return [result[1] - result[0], result[0], result[result.length - 1]];
		};
		// all measured in Office
		assert.deepEqual(GetSteps(0, 15.75, 98, 10, 2), [20, 0, 20], "98 pt");
		assert.deepEqual(GetSteps(0, 15.75, 150, 10, 2), [10, 0, 20], "150 pt");
		assert.deepEqual(GetSteps(0, 15.75, 250, 10, 2), [5, 0, 20], "250 pt");
		assert.deepEqual(GetSteps(0, 15.75, 400, 10, 2), [2, 0, 16], "400 pt");
		assert.deepEqual(GetSteps(0, 15.75, 250, 18, 2), [10, 0, 20], "250 pt, larger text");
		assert.deepEqual(GetSteps(-13.35, 16.35, 118, 10, 5), [20, -20, 20], "Both signs, 118 pt");
		assert.deepEqual(GetSteps(-13.35, 16.35, 173, 10, 5), [10, -20, 20], "Both signs, 173 pt");
		assert.deepEqual(GetSteps(-13.35, 16.35, 299, 10, 5), [5, -15, 20], "Both signs, 299 pt");
		assert.deepEqual(GetSteps(0, 15750000, 210, 10, 2000000), [10000000, 0, 20000000], "Every second long label is left out");
		assert.deepEqual(GetSteps(0, 15750000, 300, 10, 2000000), [5000000, 0, 20000000], "Long labels");
	});

	QUnit.test("Points with colors of their own are drawn completely", function (assert)
	{
		const GetChart = function (type, change)
		{
			const chartSpace = AddApiChart(type, 2).Chart;
			const chart = chartSpace.chart.plotArea.charts[0];
			while (chart.series.length > 1)
				chart.removeSeries(1);
			chart.series[0].setSpPr(null);
			chart.series[0].setMarker(null);
			chart.setVaryColors(null);
			change(chart);
			chartSpace.handleUpdateInternalChart();
			chartSpace.recalculate();
			return chartSpace;
		};
		const chartSpace = GetChart("scatter", function (chart) {chart.setScatterStyle(AscFormat.SCATTER_STYLE_LINE_MARKER);});
		const series = chartSpace.chart.plotArea.charts[0].series[0];
		assert.ok(series.xVal, "Has x values");
		series.compiledSeriesMarker = null;
		const value = chartSpace.chartObj._getScatterPointVal(series, 1);
		assert.strictEqual(value.yPoint, series.getNumPts()[1], "Marker of the point is known");
		series.getNumPts().forEach(function (point)
		{
			assert.deepEqual(point.compiledMarker.pen.Fill.fill.color.RGBA, point.compiledMarker.brush.fill.color.RGBA, "Outline of marker " + point.idx);
		});

		const drawer = chartSpace.chartObj;
		const cache = {pts : ["a", "b", "c"]};
		const radar = {getObjectType : function () {return AscDFH.historyitem_type_RadarSeries;}};
		assert.deepEqual([1, 2, 3].map(function (index) {return drawer._getLinePoint(radar, cache, index);}), ["b", "c", "a"], "Lines of a radar chart");
		assert.strictEqual(drawer._getLinePoint(series, cache, 3), undefined, "Other lines have an end");
	});

	QUnit.test("Colors vary if the file says nothing about it", function (assert)
	{
		const GetColors = function (type, count, varyColors)
		{
			const chartSpace = AddApiChart(type, count).Chart;
			const chart = chartSpace.chart.plotArea.charts[0];
			chart.varyColors = varyColors;
			chart.series[0].setSpPr(null);
			chartSpace.recalculateSeriesColors();
			const colors = chart.series[0].getNumPts().map(function (point)
			{
				const brush = point.brush || point.compiledMarker && point.compiledMarker.brush;
				const color = brush.fill.color.RGBA;
				return [color.R, color.G, color.B].join();
			});
			return new Set(colors).size;
		};
		assert.ok(GetColors("bar", 1, null) > 1, "Columns");
		assert.ok(GetColors("pie", 1, null) > 1, "Pie");
		assert.strictEqual(GetColors("bar", 1, false), 1, "Turned off");
		assert.strictEqual(GetColors("bar", 2, null), 1, "Several series");
		assert.strictEqual(new AscFormat.CStockChart().isVaryColors(), false, "Stock charts don't have the setting");
	});

	QUnit.test("Negative columns have the colors Office gives them", function (assert)
	{
		const RED = [255, 0, 0], BLUE = [0, 0, 255], WHITE = [255, 255, 255], BLACK = [0, 0, 0], GREEN = [0, 176, 80];
		const Rgb = function (color) {return [color.RGBA.R, color.RGBA.G, color.RGBA.B];};
		const Fill = function (rgb) {return AscFormat.CreateSolidFillRGB(rgb[0], rgb[1], rgb[2]);};
		const apiChart = builderApi.CreateChart("bar", [[-10, -20, 30]], ["A"], ["x", "y", "z"], 4051300, 2347595);
		apiSlide.AddObject(apiChart);
		const chartSpace = apiChart.Chart;
		const series = chartSpace.getAllSeries()[0];
		assert.strictEqual(series.invertIfNegative, false, "New charts don't invert");
		const GetPoints = function ()
		{
			chartSpace.recalculateSeriesColors();
			return series.getNumPts();
		};
		const GetFills = function () {return GetPoints().map(function (point) {return Rgb(point.brush.fill.color);});};
		const SetFill = function (fill)
		{
			const spPr = new AscFormat.CSpPr();
			spPr.setFill(fill);
			series.setSpPr(spPr);
		};
		SetFill(Fill(RED));
		assert.deepEqual(GetFills(), [RED, RED, RED], "Turned off");
		series.setInvertIfNegative(true);
		assert.deepEqual(GetFills(), [WHITE, WHITE, RED], "Turned on");
		assert.deepEqual(Rgb(GetPoints()[0].pen.Fill.fill.color), BLACK, "Line around a white column");
		series.invertIfNegative = null;
		assert.deepEqual(GetFills(), [WHITE, WHITE, RED], "Nothing said");
		const getEditorId = Asc.editor.getEditorId;
		Asc.editor.getEditorId = function () {return AscCommon.c_oEditorId.Spreadsheet;};
		assert.deepEqual(GetFills(), [RED, RED, RED], "Nothing said in a workbook");
		Asc.editor.getEditorId = getEditorId;

		const line = new AscFormat.CLn();
		line.setW(28575);
		line.setFill(Fill(GREEN));
		series.spPr.setLn(line);
		const pen = GetPoints()[0].pen;
		assert.deepEqual([Rgb(pen.Fill.fill.color), pen.w], [GREEN, 28575], "A line of the file stays");

		series.addKeptExt('<c:ext><c14:invertSolidFillFmt><c14:spPr><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></c14:spPr></c14:invertSolidFillFmt></c:ext>');
		assert.deepEqual(GetFills(), [GREEN, GREEN, RED], "Color for negative values");
		series.clearKeptExt();
		series.addKeptExt('<c:ext><c14:invertSolidFillFmt><c14:spPr><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="50000"/><a:lumOff val="50000"/></a:schemeClr></a:solidFill></c14:spPr></c14:invertSolidFillFmt></c:ext>');
		const mods = series.getInvertedSolidFill().fill.color;
		assert.deepEqual([mods.color.id, mods.Mods.Mods.map(function (mod) {return mod.name + mod.val;})], [15, ["lumMod50000", "lumOff50000"]], "Theme color for negative values");
		series.clearKeptExt();

		let dPt = series.createDPt(0);
		assert.strictEqual(dPt.invertIfNegative, true, "A new point does what the series does");
		dPt.invertIfNegative = false;
		assert.deepEqual(GetFills(), [RED, WHITE, RED], "One point is not inverted");
		series.setInvertIfNegative(false);
		dPt.invertIfNegative = null;
		assert.deepEqual(GetFills(), [WHITE, RED, RED], "A point about which nothing is said is inverted");
		series.removeAllDPts();
		dPt = series.createDPt(0);
		assert.strictEqual(dPt.invertIfNegative, false, "A new point of a series that is not inverted");
		assert.deepEqual(GetFills(), [RED, RED, RED], "The point keeps the color");
		series.removeAllDPts();

		series.setInvertIfNegative(true);
		GetPoints();
		chartSpace.selection.chart = series.parent.Id;
		chartSpace.selection.series = series.idx;
		chartSpace.selection.datPoint = 0;
		chartSpace.changeLine(AscFormat.CreatePenFromParams(Fill(BLUE), undefined, undefined, undefined, undefined, 1));
		dPt = series.getDptByIdx(0);
		assert.ok(dPt.spPr.ln && !dPt.spPr.Fill, "A new line doesn't write the inverted fill to the file");
		assert.deepEqual(GetFills(), [WHITE, WHITE, RED], "The column stays inverted");
		chartSpace.changeFill(Fill(GREEN));
		assert.strictEqual(dPt.invertIfNegative, false, "A column that got a color is not inverted");
		assert.deepEqual(GetFills(), [GREEN, WHITE, RED], "The column has the new color");
		chartSpace.selection.chart = null;
		chartSpace.selection.series = null;
		chartSpace.selection.datPoint = null;
		series.removeAllDPts();
		SetFill(AscFormat.CreatePatternFillUniFill(0, AscFormat.CreateUniColorRGB(255, 0, 0), AscFormat.CreateUniColorRGB(0, 0, 255)));
		const GetPattern = function (point) {return [Rgb(point.brush.fill.bgClr), Rgb(point.brush.fill.fgClr)];};
		const patterns = GetPoints().map(GetPattern);
		assert.deepEqual([patterns[0], patterns[2]], [[BLUE, RED], [RED, BLUE]], "The colors of a pattern change places");
	});

	QUnit.test("Columns made of lines are not inverted", function (assert)
	{
		const chartSpace = AddApiChart("lineNormal", 2).Chart;
		assert.ok(chartSpace.changeChartType(Asc.c_oAscChartTypeSettings.barNormal) !== false, "Change the type");
		chartSpace.getAllSeries().forEach(function (series)
		{
			assert.ok(series instanceof AscFormat.CBarSeries, "Column");
			assert.strictEqual(series.invertIfNegative, false, "Not inverted");
		});
	});

	QUnit.test("Legend position", function (assert)
	{
		const apiChart = AddApiChart("bar", 2);
		const chart = apiChart.Chart.chart;
		const positions = Asc.c_oAscChartLegendShowSettings;

		["left", "top", "right", "bottom"].forEach(function (position)
		{
			assert.strictEqual(apiChart.SetLegendPos(position), true, "Move the legend to " + position);
			assert.strictEqual(chart.legend.legendPos, positions[position], "The legend is at " + position);
		});
		const oldLegend = chart.legend;
		["center", "", null, undefined].forEach(function (position)
		{
			assert.strictEqual(apiChart.SetLegendPos(position), false, "Unknown position " + position);
		});
		assert.strictEqual(chart.legend, oldLegend, "Unknown positions keep the legend");
		assert.strictEqual(chart.legend.legendPos, positions.bottom, "Unknown positions don't move the legend");

		assert.strictEqual(apiChart.SetLegendPos("none"), true, "Remove the legend");
		assert.strictEqual(chart.legend, null, "The legend is removed");
		assert.strictEqual(apiChart.SetLegendPos("center"), false, "Unknown position without a legend");
		assert.strictEqual(chart.legend, null, "No legend is added");

		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Unknown);
		assert.strictEqual(apiChart.SetLegendPos("left"), true, "Add a legend");
		const newLegend = chart.legend;
		function checkNewLegend(message)
		{
			assert.strictEqual(chart.legend, newLegend, message);
			assert.deepEqual([newLegend.legendPos, newLegend.overlay], [positions.left, false], message + ": position");
			assert.ok(newLegend.txPr && newLegend.spPr, message + ": chart style");
		}
		checkNewLegend("New legend");
		Undo(apiChart.Chart);
		assert.strictEqual(chart.legend, null, "Undo removes the legend");
		Redo(apiChart.Chart);
		checkNewLegend("Redo");
	});

	QUnit.test("A deleted title is saved as deleted", function (assert)
	{
		const apiChart = AddApiChart("bar", 1);
		const chart = apiChart.Chart.chart;
		const title = new AscFormat.CTitle();
		chart.setTitle(title);
		assert.strictEqual(chart.autoTitleDeleted, false, "With a title");

		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Unknown);
		chart.setTitle(null);
		assert.strictEqual(chart.autoTitleDeleted, true, "Office would add the name of the series again");
		Undo(apiChart.Chart);
		assert.deepEqual([chart.title === title, chart.autoTitleDeleted], [true, false], "Undo");
		Redo(apiChart.Chart);
		assert.deepEqual([chart.title, chart.autoTitleDeleted], [null, true], "Redo");
		chart.setTitle(title);
		assert.strictEqual(chart.autoTitleDeleted, false, "A new title");
	});

	QUnit.test("Extensions the editor doesn't use are saved again", function (assert)
	{
		const save = function (chartSpace)
		{
			const memory = new AscCommon.CMemory(false);
			new AscCommon.BinaryChartWriter(memory).WriteCT_ChartSpace(chartSpace, undefined, true);
			return AscFormat.ExecuteNoHistory(function ()
			{
				const stream = new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition());
				const result = new AscFormat.CChartSpace();
				new AscCommon.BinaryChartReader(stream).ExternalReadCT_ChartSpace(memory.GetCurPosition(), result, null);
				return result;
			}, this, []);
		};
		const chartSpace = AddApiChart("bar", 2).Chart;
		const chart = chartSpace.chart.plotArea.charts[0];
		const series = chart.series[0];
		const point = new AscFormat.CDPt();
		point.setIdx(0);
		series.addDPt(point);
		const range = new AscFormat.CStrRef();
		range.setF("Sheet1!$D$1:$D$3");
		series.setDataLabelsRange(range);
		chartSpace.addKeptExt("<c:ext uri=\"space\"/>");
		chart.addKeptExt("<c:ext uri=\"hidden series\"/>");
		series.addKeptExt("<c:ext uri=\"id\"/>");
		series.addKeptExt("<c:ext uri=\"color\">\n</c:ext>");
		point.addKeptExt("<c:ext uri=\"point\"/>");

		const check = function (result, message)
		{
			const saved = result.chart.plotArea.charts[0];
			assert.deepEqual(result.getKeptExt(), ["<c:ext uri=\"space\"/>"], message + ": chart space");
			assert.deepEqual(saved.getKeptExt(), ["<c:ext uri=\"hidden series\"/>"], message + ": group of series");
			assert.deepEqual(saved.series[0].getKeptExt(), ["<c:ext uri=\"id\"/>", "<c:ext uri=\"color\"> </c:ext>"], message + ": series");
			assert.deepEqual(saved.series[0].dPt[0].getKeptExt(), ["<c:ext uri=\"point\"/>"], message + ": point");
			assert.strictEqual(saved.series[0].datalabelsRange.f, "Sheet1!$D$1:$D$3", message + ": cells with the labels");
		};
		check(save(chartSpace), "Saved");
		check(save(chartSpace.copy()), "Copied and saved");

		const added = series.createDuplicate();
		added.clearKeptExt();
		assert.notOk(added.keptExt || added.dPt.some(function (pt) {return pt.keptExt;}), "A new series has no ids of another one");

		const ref = series.val.numRef || GetSizes("Sheet1!$A$1").numRef;
		ref.addKeptExt("<c:ext uri=\"unfiltered\"/>");
		ref.setF(ref.f);
		assert.ok(ref.keptExt, "The same cells");
		ref.setF("Sheet1!$Z$1:$Z$3");
		assert.strictEqual(ref.keptExt, null, "Other cells");
	});

	// Saves the chart and returns the types of chart that are in the file
	function GetSavedTypes(chartSpace)
	{
		const types = [];
		const writer = new AscCommon.BinaryChartWriter(new AscCommon.CMemory(false));
		["Area", "Area3D", "Bubble", "Line3D", "OfPie", "Pie", "Scatter", "Surface", "Surface3D"].forEach(function (type)
		{
			const name = "WriteCT_" + type + "Chart";
			writer[name] = function (chart)
			{
				types.push(type);
				AscCommon.BinaryChartWriter.prototype[name].call(this, chart);
			};
		});
		writer.WriteCT_ChartSpace(chartSpace, undefined, true);
		return types.join();
	}
	// chart: of a type that the editor shows as another one. It gets the series and axes of the chart that is there
	function ReplaceChart(chartSpace, chart)
	{
		const plotArea = chartSpace.chart.plotArea;
		const old = plotArea.charts[0];
		old.series.forEach(function (ser)
		{
			const copy = chart.getEmptySeries();
			ser.fillObject(copy);
			chart.addSer(copy);
		});
		chart.addAxes(old.axId);
		plotArea.charts[0] = chart;
		return chart;
	}
	function GetSizes(formula)
	{
		const sizes = new AscFormat.CYVal();
		const ref = new AscFormat.CNumRef();
		ref.setF(formula);
		sizes.setNumRef(ref);
		return sizes;
	}

	QUnit.test("Bubble charts stay bubble charts", function (assert)
	{
		const chartSpace = AddApiChart("scatter", 2).Chart;
		const bubbles = ReplaceChart(chartSpace, new AscFormat.CBubbleChart());
		bubbles.setBubbleScale(70);
		bubbles.setShowNegBubbles(true);
		bubbles.series[0].setBubbleSize(GetSizes("Sheet1!$D$2:$D$4"));
		bubbles.series[0].setBubble3D(true);
		bubbles.series[0].setInvertIfNegative(false);
		bubbles.series[0].setSpPr(new AscFormat.CSpPr());
		bubbles.series[0].spPr.setFill(AscFormat.CreateSolidFillRGB(1, 2, 3));

		function Check(chartSpace, message)
		{
			const chart = chartSpace.chart.plotArea.charts[0];
			const file = chart.series[0].fileSeries;
			assert.ok(chart instanceof AscFormat.CScatterChart, message + ": shown as markers");
			assert.deepEqual([chart.fileChart.bubbleScale, chart.fileChart.showNegBubbles, chart.series.length], [70, true, 2], message + ": settings");
			assert.deepEqual([file.bubbleSize.numRef.f, file.bubble3D, file.invertIfNegative], ["Sheet1!$D$2:$D$4", true, false], message + ": series");
			assert.strictEqual(file.spPr.Fill.fill.color.color.RGBA.R, 1, message + ": colour");
			assert.strictEqual(GetSavedTypes(chartSpace), "Bubble", message + ": saved type");
		}
		let result = Reopen(chartSpace);
		Check(result, "Opened");
		result = Reopen(result);
		Check(result, "Opened again");
		Check(result.copy(), "Copy");

		const chart = result.chart.plotArea.charts[0];
		const series = chart.series[0];
		series.handleOnChangeSheetName("Sheet1", "Data");
		assert.strictEqual(series.fileSeries.bubbleSize.numRef.f, "Data!$D$2:$D$4", "The sizes follow the name of the sheet");

		const dPt = series.createDPt(1);
		dPt.setMarker(new AscFormat.CMarker());
		dPt.marker.setSpPr(new AscFormat.CSpPr());
		dPt.marker.spPr.setFill(AscFormat.CreateSolidFillRGB(7, 2, 3));
		const savedPoint = Reopen(result).chart.plotArea.charts[0].series[0].getDptByIdx(1);
		assert.strictEqual(savedPoint.spPr.Fill.fill.color.color.RGBA.R, 7, "The color of one bubble is saved");
		assert.deepEqual([savedPoint.marker, savedPoint.bubble3D, savedPoint.invertIfNegative], [null, true, false], "Like the series");

		series.spPr.setFill(AscFormat.CreateSolidFillRGB(9, 2, 3));
		assert.strictEqual(Reopen(result).chart.plotArea.charts[0].series[0].fileSeries.spPr.Fill.fill.color.color.RGBA.R, 9, "A new colour is saved");

		AscCommon.History.Create_NewPoint(AscDFH.historydescription_Unknown);
		assert.strictEqual(chart.tryChangeType(Asc.c_oAscChartTypeSettings.scatterLine), true, "Another type");
		assert.strictEqual(GetSavedTypes(result), "Scatter", "The selected type is saved");
		AscCommon.History.Undo();
		assert.strictEqual(GetSavedTypes(result), "Bubble", "Undo");
	});

	QUnit.test("Bubbles have the sizes and colors of the file", function (assert)
	{
		function SetNumbers(source, values)
		{
			const cache = new AscFormat.CNumLit();
			cache.setPtCount(values.length);
			values.forEach(function (value, idx)
			{
				const point = new AscFormat.CNumericPoint();
				point.setIdx(idx);
				point.setVal(value);
				cache.addPt(point);
			});
			source.numRef.setNumCache(cache);
		}
		const chartSpace = AddApiChart("scatter", 2).Chart;
		const file = ReplaceChart(chartSpace, new AscFormat.CBubbleChart());
		file.setShowNegBubbles(true);
		file.series.forEach(function (series, idx)
		{
			series.setSpPr(new AscFormat.CSpPr());
			series.spPr.setFill(AscFormat.CreateSolidFillRGB(1 + idx, 2, 3));
			series.setInvertIfNegative(true);
			series.setBubbleSize(GetSizes("Sheet1!$D$2:$D$4"));
			SetNumbers(series.bubbleSize, idx ? [0, 1, 2] : [-4, 16, 4]);
		});
		const opened = Reopen(chartSpace);
		const chart = opened.chart.plotArea.charts[0];
		const series = chart.series[0];
		function GetDiameters()
		{
			const bubbles = AscFormat.CBubbles.get(chart);
			return [0, 1, 2].map(function (idx) {return bubbles.getDiameter(series, idx, 200, 100);});
		}
		assert.deepEqual(GetDiameters(), [12.5, 25, 12.5], "The area shows the size");
		chart.fileChart.setSizeRepresents(AscFormat.SIZE_REPRESENTS_W);
		assert.deepEqual(GetDiameters(), [6.25, 25, 6.25], "The width shows the size");
		chart.fileChart.setBubbleScale(200);
		assert.deepEqual(GetDiameters(), [12.5, 50, 12.5], "Scale");
		chart.fileChart.setShowNegBubbles(false);
		assert.deepEqual(GetDiameters(), [0, 50, 12.5], "Without negative bubbles");
		assert.strictEqual(AscFormat.CBubbles.get(chart).getDiameter(chart.series[1], 0, 200, 100), 0, "Size 0");

		opened.recalculateMarkers();
		const colors = series.getNumPts().map(function (point) {return point.compiledMarker.brush.fill.color.RGBA.R;});
		assert.deepEqual(colors, [255, 1, 1], "A negative size is white");
		assert.strictEqual(series.getNumPts()[0].compiledMarker.pen.Fill.fill.color.RGBA.R, 0, "It has a black line");
		opened.SetMarkerFill(AscFormat.CreateSolidFillRGB(7, 2, 3), 0, 0);
		opened.recalculateMarkers();
		assert.strictEqual(series.compiledSeriesMarker.brush.fill.color.RGBA.R, 1, "The legend has the color of the series");
	});

	QUnit.test("A new color of one point or marker is shown at once", function (assert)
	{
		const chart = AddApiChart("scatter", 2);
		const chartSpace = chart.Chart;
		const fill = AscFormat.CreateSolidFillRGB(7, 2, 3);
		chartSpace.recalculateMarkers();
		function Check(change, message)
		{
			chartSpace.recalcInfo.recalculateMarkers = false;
			chartSpace.recalcInfo.recalculateSeriesColors = false;
			assert.ok(change(), message);
			assert.deepEqual([chartSpace.recalcInfo.recalculateMarkers, chartSpace.recalcInfo.recalculateSeriesColors], [true, true], message + ": update");
		}
		Check(function () {return chartSpace.SetMarkerFill(fill, 0, 1);}, "Marker");
		Check(function () {return chartSpace.SetDataPointFill(fill, 0, 1);}, "Point");
	});

	QUnit.test("The axes of a bubble chart leave room for the bubbles", function (assert)
	{
		const drawer = AscFormat.CChartsDrawer.prototype;
		function Check(min, max, expected)
		{
			const res = drawer._getPaddedMinMax(1 / 6, min, max, false, true, null);
			assert.deepEqual([res.min, res.max].map(function (value) {return Math.round(value * 100) / 100;}), expected, min + " to " + max);
		}
		Check(80, 100, [0, 116.67]);
		Check(80, 90, [78.33, 91.67]);
		Check(-13, 16, [-17.83, 20.83]);
		Check(-100, -80, [-116.67, 0]);
		Check(5, 5, [0, 5.83]);
	});

	QUnit.test("A pie of pie stays one", function (assert)
	{
		const OF_PIE_TYPE_BAR = 0;
		const SPLIT_TYPE_CUST = 1;
		const chartSpace = AddApiChart("pie", 1).Chart;
		const pies = ReplaceChart(chartSpace, new AscFormat.COfPieChart());
		pies.setOfPieType(OF_PIE_TYPE_BAR);
		pies.setSplitType(SPLIT_TYPE_CUST);
		pies.addCustSplit(1);
		pies.addCustSplit(2);
		pies.setSecondPieSize(50);
		pies.setSerLines(new AscFormat.CSpPr());

		function Check(chartSpace, message)
		{
			const chart = chartSpace.chart.plotArea.charts[0];
			const file = chart.fileChart;
			assert.ok(chart instanceof AscFormat.CPieChart, message + ": shown as a pie");
			assert.deepEqual([file.ofPieType, file.splitType, file.custSplit, file.secondPieSize, !!file.serLines],
				[OF_PIE_TYPE_BAR, SPLIT_TYPE_CUST, [1, 2], 50, true], message + ": settings");
			assert.strictEqual(GetSavedTypes(chartSpace), "OfPie", message + ": saved type");
		}
		const result = Reopen(chartSpace);
		Check(result, "Opened");
		Check(Reopen(result).copy(), "Copy of the saved chart");
	});

	QUnit.test("Style entries keep what may be changed", function (assert)
	{
		const MODS = "allowNoFillOverride\nignoreCSTransforms\n\n\n";
		const chartSpace = AddApiChart("bar", 1).Chart;
		const entry = chartSpace.chartStyle.getStyleEntries().filter(function (item) {return !!item;})[0];
		entry.setMods(MODS);
		entry.setLineWidthScale(1.5);

		const Check = function (chartSpace, message)
		{
			const entries = chartSpace.chartStyle.getStyleEntries().filter(function (item) {return item && item.type === entry.type;});
			assert.deepEqual([entries[0].mods, entries[0].lineWidthScale], [MODS, 1.5], message);
		};
		const result = Reopen(chartSpace);
		Check(result, "Opened");
		Check(result.copy(), "Copied");
	});

	QUnit.test("Areas and surfaces stay 3-D", function (assert)
	{
		const chartSpace = AddApiChart("area", 1).Chart;
		assert.strictEqual(GetSavedTypes(chartSpace), "Area", "2-D area");
		const view = new AscFormat.CView3d();
		chartSpace.chart.setView3D(view);
		chartSpace.chart.plotArea.charts[0].setGapDepth(120);
		let result = Reopen(chartSpace);
		assert.strictEqual(GetSavedTypes(result), "Area3D", "3-D area");
		assert.strictEqual(result.copy().chart.plotArea.charts[0].gapDepth, 120, "Depth of the gap");

		ReplaceChart(chartSpace, new AscFormat.CSurfaceChart());
		assert.strictEqual(GetSavedTypes(chartSpace), "Surface3D", "3-D surface");
		view.setRotX(90);
		view.setRotY(0);
		view.setPerspective(0);
		result = Reopen(chartSpace);
		assert.strictEqual(GetSavedTypes(result), "Surface", "Office doesn't write rAngAx for a contour chart");
	});
});
