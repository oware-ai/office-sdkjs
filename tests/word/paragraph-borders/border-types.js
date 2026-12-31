/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {
	const type = AscWord.BorderType;

	function CreateBorder(value, size)
	{
		const border = new AscWord.CBorder();
		border.setValue(value);
		border.Size = size;
		return border;
	}
	function ReadAgain(border)
	{
		const memory = new AscCommon.CMemory();
		border.WriteToBinary(memory);
		const result = new AscWord.CBorder();
		result.ReadFromBinary(new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition()));
		return result;
	}
	function Draw(border, method, args)
	{
		const lines = [];
		const graphics = {
			p_dash         : function(dash) {lines.push(dash);},
			drawHorLineExt : function(align, y, x0, x1, width, left, right) {lines.push([align, y, x0 + left, x1 + right, width]);},
			drawVerLine    : function(align, x, y0, y1, width) {lines.push([align, x, y0, y1, width]);}
		};
		border[method].apply(border, [graphics].concat(args));
		return lines;
	}

	QUnit.module("Types of borders");

	QUnit.test("The type stays with the border", function (assert)
	{
		Object.keys(type).forEach(function (name)
		{
			const border = CreateBorder(type[name], 1);
			border.Color = new AscWord.CDocumentColor(0, 0, 0, true);
			const isNone = "none" === name || "nil" === name;
			const copies = [border, border.Copy(), AscWord.CBorder.FromObject(border), ReadAgain(border)];
			assert.ok(copies.every(function (copy)
			{
				return copy.Value === (isNone ? type.none : type.single) && copy.getValue() === type[name] && copy.Color.Auto && copy.IsEqual(border);
			}), name);
		});

		const border = CreateBorder(type.double, 1);
		border.Shadow = true;
		const result = ReadAgain(border);
		assert.ok(result.Shadow && !result.Frame && type.double === result.getValue(), "Shadow");
		assert.notOk(border.IsEqual(CreateBorder(type.double, 1)), "A border without a shadow is another one");
		assert.notOk(CreateBorder(type.double, 1).IsEqual(CreateBorder(type.single, 1)), "Another type");
		assert.ok(CreateBorder(type.nil, 1).IsEqual(CreateBorder(type.none, 1)), "No border is no border");

		border.SetNone();
		assert.strictEqual(border.getValue(), type.none, "The type doesn't bring back a removed border");
		border.setValue(type.nil);
		border.Value = type.single;
		assert.strictEqual(border.getValue(), type.single, "And doesn't hide a new one");
	});

	QUnit.test("Lines of a border", function (assert)
	{
		assert.strictEqual(CreateBorder(type.single, 2).GetWidth(), 2, "One line");
		assert.strictEqual(CreateBorder(type.double, 2).GetWidth(), 6, "Two lines and a gap");
		assert.strictEqual(CreateBorder(type.none, 2).GetWidth(), 0, "No border");

		const single = CreateBorder(type.single, 1);
		const double = CreateBorder(type.double, 1);
		assert.deepEqual(Draw(single, "DrawHorLine", [2, 10, 0, 50, -1, 1, {start : single, end : single}]), [[2, 10, -1, 51, 1]], "One line is drawn as it is");
		assert.deepEqual(Draw(double, "DrawHorLine", [0, 10, 0, 50, -3, 3, {start : double, end : single}]),
			[[1, 10.5, -3, 53, 1], [1, 12.5, -1, 53, 1]], "The inner line ends at the inner line of the same border");
		assert.deepEqual(Draw(double, "DrawHorLine", [2, 10, 0, 50, 0, 0, {isReverse : true}]), [[1, 9.5, 0, 50, 1], [1, 7.5, 0, 50, 1]], "Lower border");
		assert.deepEqual(Draw(double, "DrawVerLine", [1, 10, 0, 50, {end : double}]), [[0, 8.5, 0, 50, 1], [0, 10.5, 0, 48, 1]], "Vertical border");
		assert.deepEqual(Draw(CreateBorder(type.dotted, 1), "DrawVerLine", [1, 10, 0, 50]), [[1, 1], [1, 10, 0, 50, 1], null], "Dots");
	});
});
