/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function(window, undefined)
{
	/**
	 * ST_ChartBuildStep, in the order in which the file format stores the values
	 */
	const CHART_BUILD_STEP = {
		allPts: 0,
		category: 1,
		gridLegend: 2,
		ptInCategory: 3,
		ptInSeries: 4,
		series: 5
	};

	/**
	 * A series or a point of a chart that is animated on its own. It exists only while the slide is shown.
	 * @param {CChartSpace} chartSpace
	 * @param {CSeriesBase} series
	 * @param {number} seriesIdx - position of the series in the chart
	 * @param {?number} pointIdx - null for the whole series
	 * @constructor
	 */
	function CChartPart(chartSpace, series, seriesIdx, pointIdx)
	{
		this.chartSpace = chartSpace;
		this.series = series;
		this.seriesIdx = seriesIdx;
		this.pointIdx = pointIdx;
		const parents = chartSpace.getParentObjects();
		AscCommonSlide.CWrapperBase.call(this, chartSpace.transform, parents.theme, null, chartSpace);
	}
	AscFormat.InitClassWithoutType(CChartPart, AscCommonSlide.CWrapperBase);
	CChartPart.prototype.registerId = function()
	{
		this.Id = [this.chartSpace.GetId(), "part", this.seriesIdx, this.pointIdx].join("_");
	};
	CChartPart.prototype.isBackground = function()
	{
		return false;
	};
	/**
	 * @param {CSeriesBase} series
	 * @param {number} [pointIdx] - not set for what belongs to the whole series, as a trendline
	 * @returns {boolean}
	 */
	CChartPart.prototype.isDrawn = function(series, pointIdx)
	{
		if (series !== this.series)
			return false;

		if (null === this.pointIdx)
			return true;

		if (undefined !== pointIdx)
			return pointIdx === this.pointIdx;

		const points = this.series.getNumPts();
		return points.length > 0 && points[points.length - 1].idx === this.pointIdx;
	};
	CChartPart.prototype.draw = function(graphics)
	{
		this.chartSpace.drawPart(this, graphics);
	};
	CChartPart.prototype.recalculateBounds = function()
	{
		const checker = new AscFormat.CSlideBoundsChecker();
		this.draw(checker);
		const bounds = checker.Bounds;
		// The checker starts with an area that is turned inside out
		this.isEmpty = !(bounds.min_x <= bounds.max_x && bounds.min_y <= bounds.max_y);
		if (this.isEmpty)
			return;

		const margin = 0.5;
		this.bounds.reset(bounds.min_x - margin, bounds.min_y - margin, bounds.max_x + margin, bounds.max_y + margin);
	};
	CChartPart.prototype.forEachAnimationDrawing = function(callback)
	{
		return !!callback(this);
	};
	CChartPart.prototype.forEachObjectToDraw = function(callback)
	{
		return !!callback(this);
	};
	CChartPart.prototype.getParentObjects = function()
	{
		return this.chartSpace.getParentObjects();
	};

	/**
	 * What of a chart is left when its series are animated on their own: areas, axes, titles and the legend
	 */
	const CHART_BACKGROUND = {
		isBackground: function() { return true; },
		isDrawn: function() { return false; }
	};

	function isPointStep(step)
	{
		return CHART_BUILD_STEP.category === step || CHART_BUILD_STEP.ptInCategory === step || CHART_BUILD_STEP.ptInSeries === step;
	}

	/**
	 * Some charts are drawn as one shape, or as one shape per series
	 */
	function canBeSplit(chart, isByPoints)
	{
		const isFilledRadar = chart.radarStyle === AscFormat.RADAR_STYLE_FILLED;
		switch (chart.getObjectType())
		{
			case AscDFH.historyitem_type_SurfaceChart:
			case AscDFH.historyitem_type_StockChart:
				return false;
			case AscDFH.historyitem_type_AreaChart:
				return !isByPoints;
			case AscDFH.historyitem_type_RadarChart:
				return !isByPoints && !isFilledRadar;
			case AscDFH.historyitem_type_LineChart:
				return !chart.upDownBars;
			default:
				return true;
		}
	}

	/**
	 * The parts of a chart that the effects of a slide animate
	 * @param {CChartSpace} chartSpace
	 * @param {CGraphicEl[]} targets - what the effects name
	 * @constructor
	 */
	function CChartParts(chartSpace, targets)
	{
		this.chartSpace = chartSpace;
		this.all = [];
		const isByPoints = targets.some(function(target) { return isPointStep(target.chartBuildStep); });
		const plotArea = chartSpace.chart && chartSpace.chart.plotArea;
		if (!plotArea || chartSpace.isChartEx() || chartSpace.bEmptySeries
			|| !plotArea.charts.every(function(chart) { return canBeSplit(chart, isByPoints); }))
			return;

		// Effects count the series as they are stored: chart by chart, whatever their own index and order are
		const allSeries = plotArea.charts.reduce(function(result, chart) { return result.concat(chart.series); }, []);
		allSeries.forEach(function(series, seriesIdx) {
			const points = isByPoints ? series.getNumPts().map(function(point) { return point.idx; }) : [null];
			points.forEach(function(pointIdx) {
				const part = new CChartPart(chartSpace, series, seriesIdx, pointIdx);
				if (!part.isEmpty)
					this.all.push(part);
			}, this);
		}, this);
	}
	/**
	 * @param {CGraphicEl} target
	 * @returns {Array} the chart itself stands for its background
	 */
	CChartParts.prototype.find = function(target)
	{
		const step = target.chartBuildStep;
		if (CHART_BUILD_STEP.gridLegend === step)
			return [this.chartSpace];
		if (CHART_BUILD_STEP.allPts === step)
			return [this.chartSpace].concat(this.all);

		return this.all.filter(function(part) {
			return (CHART_BUILD_STEP.category === step || part.seriesIdx === target.seriesIdx)
				&& (CHART_BUILD_STEP.series === step || part.pointIdx === target.categoryIdx);
		});
	};

	AscFormat.CChartSpace.prototype.createAnimationParts = function(targets)
	{
		return new CChartParts(this, targets);
	};
	AscFormat.CChartSpace.prototype.getAnimTexture = function(scale, isMorph, animParams, isNoContent, brushPen)
	{
		this.drawnPart = isNoContent ? CHART_BACKGROUND : null;
		const texture = AscFormat.CGraphicObjectBase.prototype.getAnimTexture.call(this, scale, isMorph, animParams, isNoContent, brushPen);
		this.drawnPart = null;
		return texture;
	};

	window['AscCommonSlide'] = window['AscCommonSlide'] || {};
	window['AscCommonSlide'].CChartPart = CChartPart;
	window['AscCommonSlide'].CHART_BUILD_STEP = CHART_BUILD_STEP;
})(window);
