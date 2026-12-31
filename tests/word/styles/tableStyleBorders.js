/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();

	function CreateBorder(size)
	{
		const border = new CDocumentBorder();
		border.Value = size ? border_Single : border_None;
		border.Size = size;
		return border;
	}

	// The sizes of the borders tell where they come from
	function CreateTable(rows, cols, parts, look)
	{
		const style = AscTest.CreateStyle(styletype_Table, "Style" + AscCommon.g_oIdCounter.Get_NewId());
		const tablePr = new CTablePr();
		["Top", "Bottom", "Left", "Right", "InsideH", "InsideV"].forEach(function (name) {tablePr.TableBorders[name] = CreateBorder(1);});
		style.Set_TablePr(tablePr);
		Object.keys(parts).forEach(function (name)
		{
			const part = new CTableStylePr();
			Object.keys(parts[name]).forEach(function (side) {part.TableCellPr.TableCellBorders[side] = CreateBorder(parts[name][side]);});
			style["Set_" + name](part);
		});

		AscTest.ClearDocument();
		const table = AscTest.CreateTable(rows, cols);
		logicDocument.AddToContent(0, table);
		table.Set_TableStyle(style.GetId());
		table.Set_TableLook(look);
		return table;
	}

	// Top, right, bottom and left
	function GetSizes(table, row, col)
	{
		const cell = table.GetRow(row).GetCell(col);
		return [0, 1, 2, 3].map(function (side) {return cell.Get_Border(side).Size;});
	}

	QUnit.module("Inner borders of table style parts");

	QUnit.test("First row and first column", function (assert)
	{
		// FirstCol, FirstRow, LastCol, LastRow, BandHor, BandVer
		let table = CreateTable(3, 3, {TableFirstRow : {InsideV : 5, InsideH : 7}}, new AscCommon.CTableLook(false, true, false, false, false, false));
		assert.deepEqual(GetSizes(table, 0, 0), [1, 5, 1, 1], "First cell of the row");
		assert.deepEqual(GetSizes(table, 0, 1), [1, 5, 1, 5], "Cell in the middle");
		assert.deepEqual(GetSizes(table, 0, 2), [1, 1, 1, 5], "Last cell of the row");
		assert.deepEqual(GetSizes(table, 1, 1), [1, 1, 1, 1], "Another row");

		table = CreateTable(3, 3, {TableFirstCol : {InsideV : 5, InsideH : 7}}, new AscCommon.CTableLook(true, false, false, false, false, false));
		assert.deepEqual(GetSizes(table, 0, 0), [1, 1, 7, 1], "Top cell of the column");
		assert.deepEqual(GetSizes(table, 1, 0), [7, 1, 7, 1], "Cell in the middle of the column");
		assert.deepEqual(GetSizes(table, 2, 0), [7, 1, 1, 1], "Bottom cell of the column");
	});

	QUnit.test("Bands", function (assert)
	{
		const table = CreateTable(4, 2, {TableBand1Horz : {InsideV : 0, InsideH : 7}}, new AscCommon.CTableLook(false, true, false, false, true, false));
		assert.deepEqual(GetSizes(table, 1, 0), [1, 0, 1, 1], "No line between the cells of the band");
		assert.deepEqual(GetSizes(table, 1, 1), [1, 1, 1, 0], "The outer line stays");
		assert.deepEqual(GetSizes(table, 2, 0), [1, 1, 1, 1], "The other band");
	});

	QUnit.test("Copying and co-editing", function (assert)
	{
		const cellPr = new CTableCellPr();
		cellPr.TableCellBorders.InsideH = CreateBorder(5);
		assert.notOk(cellPr.Is_Empty(), "An inner border is a setting");
		cellPr.TableCellBorders.InsideV = CreateBorder(7);
		assert.ok(cellPr.Is_Equal(cellPr.Copy()), "Copied");
		assert.notOk(cellPr.Is_Equal(new CTableCellPr()), "A difference is seen");

		const writer = new AscCommon.CMemory();
		cellPr.Write_ToBinary(writer);
		const received = new CTableCellPr();
		received.Read_FromBinary(new AscCommon.FT_Stream2(writer.data, writer.GetCurPosition()));
		assert.ok(cellPr.Is_Equal(received), "Sent to other editors");
	});
});
