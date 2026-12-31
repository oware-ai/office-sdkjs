/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function(window, undefined)
{
	/**
	 * The editor shows a bubble chart as a scatter chart. This class says how large the bubbles are and what color
	 * they have.
	 * @param {CScatterChart} chart
	 * @constructor
	 */
	function CBubbles(chart)
	{
		this.chart = chart;
		this.settings = chart.fileChart;
		this.maxSize = 0;
		chart.series.forEach(function(series)
		{
			const sizes = this.getSizes(series);
			(sizes ? sizes.pts : []).forEach(function(point)
			{
				const size = Math.abs(parseFloat(point.val));
				if (size > this.maxSize)
					this.maxSize = size;
			}, this);
		}, this);
	}
	/**
	 * @returns {?CBubbles} null when the chart isn't a bubble chart
	 */
	CBubbles.get = function(chart)
	{
		return chart && chart.fileChart instanceof AscFormat.CBubbleChart ? new CBubbles(chart) : null;
	};
	CBubbles.prototype.getScale = function()
	{
		return AscFormat.isRealNumber(this.settings.bubbleScale) ? this.settings.bubbleScale / 100 : 1;
	};
	/**
	 * How much room an axis has beside the values, as a part of its range. Measured in Excel: it depends neither on
	 * the sizes of the bubbles nor on the size of the chart.
	 * @returns {?number} null when the chart isn't a bubble chart
	 */
	CBubbles.getAxisPadding = function(chart)
	{
		const bubbles = CBubbles.get(chart);
		return bubbles ? bubbles.getScale() / 6 : null;
	};
	CBubbles.prototype.getSizes = function(series)
	{
		const sizes = series.fileSeries && series.fileSeries.bubbleSize;
		return sizes ? AscFormat.CChartsDrawer.prototype.getNumCache(sizes) : null;
	};
	/**
	 * @returns {number} 0 for a bubble that isn't shown
	 */
	CBubbles.prototype.getSize = function(series, idx)
	{
		const sizes = this.getSizes(series);
		if (!sizes || !sizes.pts.length)
			return this.maxSize || 1;

		const point = sizes.getPtByIndex(idx);
		return point && parseFloat(point.val) || 0;
	};
	/**
	 * The largest bubble takes a quarter of the shorter side of the plot area.
	 */
	CBubbles.prototype.getDiameter = function(series, idx, plotWidth, plotHeight)
	{
		const size = this.getSize(series, idx);
		if (size === 0 || (size < 0 && !this.settings.showNegBubbles))
			return 0;

		const part = Math.abs(size) / (this.maxSize || 1);
		const isWidth = this.settings.sizeRepresents === AscFormat.SIZE_REPRESENTS_W;
		return Math.min(plotWidth, plotHeight) / 4 * this.getScale() * (isWidth ? part : Math.sqrt(part));
	};
	/**
	 * Gives the points the colors of bubbles.
	 * @param {function(CUniFill|CLn)} calculate - calculates the colors of a fill or a line
	 */
	CBubbles.prototype.calculateColors = function(calculate)
	{
		this.chart.series.forEach(function(series)
		{
			let legendMarker = null;
			series.getNumPts().forEach(function(point)
			{
				if (!point.compiledMarker)
					return;

				const marker = this.createMarker(series, point.compiledMarker, series.getDptByIdx(point.idx));
				if (!legendMarker)
					legendMarker = this.createMarker(series, series.compiledSeriesMarker || point.compiledMarker, null);
				this.invertMarker(series, point, marker, calculate);
				calculate(marker.brush);
				calculate(marker.pen);
				this.showAsBall(series, point, marker);
				calculate(marker.brush);
				calculate(marker.pen);
				point.compiledMarker = marker;
			}, this);
			if (legendMarker)
			{
				this.showAsBall(series, null, legendMarker);
				calculate(legendMarker.brush);
				calculate(legendMarker.pen);
				series.compiledSeriesMarker = legendMarker;
			}
		}, this);
	};
	/**
	 * The marker with the colors that the legend shows for a series
	 */
	CBubbles.getLegendMarker = function(series, points)
	{
		return series.fileSeries ? series.compiledSeriesMarker : points[0] && points[0].compiledMarker;
	};
	/**
	 * The colors of a marker without the 3D effect
	 */
	CBubbles.getFlatMarker = function(marker)
	{
		return marker.flat || marker;
	};
	CBubbles.prototype.createMarker = function(series, defaults, dPt)
	{
		const marker = new AscFormat.CMarker();
		marker.setSymbol(AscFormat.SYMBOL_CIRCLE);
		marker.setSize(defaults.size);
		marker.setSpPr(new AscFormat.CSpPr());
		// markers without a fill, like crosses, have the color in the line
		const isLineOnly = defaults.brush.fill instanceof AscFormat.CNoFill && defaults.pen && defaults.pen.Fill;
		marker.spPr.setFill((isLineOnly ? defaults.pen.Fill : defaults.brush).createDuplicate());
		marker.spPr.setLn(new AscFormat.CLn());
		marker.spPr.ln.setFill(AscFormat.CreateNoFillUniFill());

		const spPr = series.spPr;
		const isChanged = spPr && (spPr.Fill || (spPr.ln && spPr.ln.Fill && !(spPr.ln.Fill.fill instanceof AscFormat.CNoFill)));
		[series.fileSeries, isChanged ? series : null, series.marker, dPt, dPt && dPt.marker].forEach(function(item)
		{
			const spPr = item && item.spPr;
			if (spPr && spPr.Fill)
				marker.spPr.setFill(spPr.Fill.createDuplicate());
			if (spPr && spPr.ln)
				marker.spPr.ln.merge(spPr.ln);
		});
		marker.brush = marker.spPr.Fill;
		marker.pen = marker.spPr.ln;
		return marker;
	};
	CBubbles.prototype.invertMarker = function(series, point, marker, calculate)
	{
		const isOn = AscFormat.isInvertIfNegative(series.getDptByIdx(point.idx) || series.fileSeries || series);
		point.isInverted = isOn && this.getSize(series, point.idx) < 0;
		if (point.isInverted)
			AscFormat.invertChartPoint(marker, marker.spPr.ln, null, calculate);
	};
	/**
	 * Bubbles with a 3D effect are balls with light from the front and no outline. The colors without the effect
	 * stay in marker.flat
	 */
	CBubbles.prototype.showAsBall = function(series, point, marker)
	{
		const dPt = point && series.getDptByIdx(point.idx);
		const item = dPt && AscFormat.isRealBool(dPt.bubble3D) ? dPt : series.fileSeries;
		const fill = marker.brush.fill;
		if (!item || !item.bubble3D || !(fill instanceof AscFormat.CSolidFill) || !fill.color)
			return;

		const ball = new AscFormat.CGradFill();
		[[0, "tint", 40000], [35000, null], [100000, "shade", 45000]].forEach(function(stop)
		{
			const gs = new AscFormat.CGs();
			gs.setPos(stop[0]);
			gs.setColor(fill.color.createDuplicate());
			if (stop[1])
				gs.color.addColorMod(new AscFormat.CColorMod(stop[1], stop[2]));
			ball.addColor(gs);
		});
		ball.setPath(new AscFormat.GradPath());
		const transparent = marker.brush.transparent;
		marker.flat = {brush: marker.brush, pen: marker.pen};
		marker.brush = AscFormat.CreateUniFillByUniColor(fill.color);
		marker.brush.setFill(ball);
		marker.brush.setTransparent(transparent);
		marker.pen = new AscFormat.CLn();
		marker.pen.setFill(AscFormat.CreateNoFillUniFill());
	};

	window['AscFormat'] = window['AscFormat'] || {};
	window['AscFormat'].CBubbles = CBubbles;
})(window);
