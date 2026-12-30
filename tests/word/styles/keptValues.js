/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const LenType = AscWord.KeptValues.LenType;
	const EM      = '<w:rPr><w:em w:val="dot"/></w:rPr>';
	const KINSOKU = '<w:pPr><w:kinsoku w:val="0"/></w:pPr>';

	function CreateStream(memory)
	{
		const data = new Uint8Array(memory.data.buffer ? memory.data.buffer.slice(0, memory.GetCurPosition()) : memory.data.slice(0, memory.GetCurPosition()));
		return new AscCommon.FT_Stream2(data, data.length);
	}
	// The items the converter would send
	function WriteItems(items)
	{
		const memory = new AscCommon.CMemory();
		items.forEach(function (item)
		{
			memory.WriteByte(item[0]);
			memory.WriteByte(item[1]);
			if (LenType.Byte === item[1])
				memory.WriteByte(item[2]);
			else if (LenType.Long === item[1])
				memory.WriteLong(item[2]);
			else if ("string" === typeof item[2])
				memory.WriteString2(item[2]);
			else
			{
				memory.WriteLong(item[2].length);
				item[2].forEach(function (byte) {memory.WriteByte(byte);});
			}
		});
		return memory;
	}
	function ReadRunPr(memory)
	{
		const stream = CreateStream(memory);
		const textPr = new AscWord.CTextPr();
		new Binary_rPrReader(logicDocument, {}, stream).Read(memory.GetCurPosition(), textPr, null, null);
		return textPr;
	}
	function ReadParaPr(memory)
	{
		const stream = CreateStream(memory);
		const paraPr = new AscWord.CParaPr();
		new Binary_pPrReader(logicDocument, {}, stream).Read(memory.GetCurPosition(), paraPr, null, null);
		return paraPr;
	}
	function WriteRunPr(textPr)
	{
		const memory = new AscCommon.CMemory();
		new Binary_rPrWriter(memory, {}).Write_rPr(textPr, null, null);
		return memory;
	}
	function CopyOverBinary(pr, Class)
	{
		const memory = new AscCommon.CMemory();
		pr.WriteToBinary(memory);
		const reader = new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition());
		const result = new Class();
		result.ReadFromBinary(reader);
		return result;
	}
	function CreateKept(values)
	{
		const kept = new AscWord.KeptValues();
		Object.keys(values).forEach(function (key) {kept.Add(key, values[key]);});
		return kept;
	}

	QUnit.module("Values that the editor keeps");

	QUnit.test("Text properties", function (assert)
	{
		const source = ReadRunPr(WriteItems([
			[0, LenType.Byte, 1], // bold
			[44, LenType.Long, 150],
			[45, LenType.Byte, 0],
			[53, LenType.Variable, [1, 2, 250, 0]],
			[56, LenType.Long, 28],
			[200, LenType.Variable, EM]
		]));
		assert.strictEqual(source.Bold, true, "What the editor knows is read as before");
		assert.deepEqual(source.Kept.Values, {"w44" : 150, "w45" : 0, "w53" : "AQL6AA==", "w56" : 28, "xw:em" : EM}, "The rest is kept");

		const result = ReadRunPr(WriteRunPr(source));
		assert.deepEqual(result.Kept.Values, source.Kept.Values, "Written back unchanged");
		assert.strictEqual(result.Bold, true, "Next to the other settings");
	});

	QUnit.test("Paragraph properties", function (assert)
	{
		const source = ReadParaPr(WriteItems([[46, LenType.Byte, 0], [200, LenType.Variable, KINSOKU]]));
		assert.deepEqual(source.Kept.Values, {"w46" : 0, "xw:kinsoku" : KINSOKU}, "Read");

		const memory = new AscCommon.CMemory();
		new Binary_pPrWriter(memory, null, null, {}).Write_pPr(source);
		assert.deepEqual(ReadParaPr(memory).Kept.Values, source.Kept.Values, "Written back unchanged");
	});

	QUnit.test("Section and table row", function (assert)
	{
		const kept = CreateKept({"w14" : "AQL6AA==", "w15" : 1, "xw:vAlign" : '<w:sectPr><w:vAlign w:val="center"/></w:sectPr>'});
		const section = new AscWord.SectPr(logicDocument);
		section.SetKeptValues(kept);

		const memory = new AscCommon.CMemory();
		new Binary_pPrWriter(memory, null, null, {}).WriteSectPr(section, logicDocument);
		const reader = new Binary_pPrReader(logicDocument, {headers : [], footers : []}, CreateStream(memory));
		const result = new AscWord.SectPr(logicDocument);
		reader.bcr.Read1(memory.GetCurPosition(), function (type, length) {return reader.Read_SecPr(type, length, result, {});});
		assert.deepEqual(result.Kept && result.Kept.Values, kept.Values, "Section written and read");

		const copy = new AscWord.SectPr(logicDocument);
		copy.Copy(section);
		assert.ok(kept.IsEqual(copy.Kept), "Section copied");

		const rowPr = new CTableRowPr();
		rowPr.Kept = CreateKept({"xw:hidden" : "<w:trPr><w:hidden/></w:trPr>"});
		assert.ok(rowPr.Is_Equal(rowPr.Copy()), "Row copied");
		assert.ok(rowPr.Is_Equal(CopyOverBinary(rowPr, CTableRowPr)), "Row sent to another user");
		assert.notOk(rowPr.Is_Equal(new CTableRowPr()), "Rows compared");
	});

	QUnit.test("Copy, merge and compare", function (assert)
	{
		[AscWord.CTextPr, AscWord.CParaPr].forEach(function (Class)
		{
			const pr = new Class();
			pr.Kept = CreateKept({"w45" : 0, "a" : 1});
			assert.ok(pr.IsEqual ? pr.IsEqual(pr.Copy()) : pr.Is_Equal(pr.Copy()), "Copied");
			assert.deepEqual(CopyOverBinary(pr, Class).Kept.Values, pr.Kept.Values, "Sent to another user");
			assert.strictEqual(CopyOverBinary(new Class(), Class).Kept, undefined, "Nothing is made up");

			const other = new Class();
			other.Kept = CreateKept({"a" : 2, "b" : 3});
			const merged = pr.Copy();
			merged.Merge(other);
			assert.deepEqual(merged.Kept.Values, {"w45" : 0, "a" : 2, "b" : 3}, "The direct setting is stronger than the style");
			assert.deepEqual(pr.Kept.Values, {"w45" : 0, "a" : 1}, "The source doesn't change");
			assert.notOk(pr.Is_Empty(), "Kept values are settings");
		});

		const textPr = new AscWord.CTextPr();
		textPr.Ligatures = Asc.LigaturesType.Standard;
		const kept = textPr.Copy();
		kept.Kept = CreateKept({"a" : 1});
		assert.strictEqual(CopyOverBinary(textPr, AscWord.CTextPr).Ligatures, textPr.Ligatures, "Ligatures without kept values");
		assert.strictEqual(CopyOverBinary(kept, AscWord.CTextPr).Ligatures, textPr.Ligatures, "Ligatures with kept values");
		kept.Ligatures = undefined;
		assert.strictEqual(CopyOverBinary(kept, AscWord.CTextPr).Ligatures, undefined, "Only kept values");
	});

	QUnit.test("Undo and clear formatting", function (assert)
	{
		AscTest.ClearDocument();
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		const run = AscTest.CreateRun();
		paragraph.AddToContent(0, run);
		run.AddText("text");
		const kept = CreateKept({"xw:em" : EM});
		run.SetKeptValues(kept);

		logicDocument.StartAction(0);
		run.Clear_TextFormatting();
		logicDocument.FinalizeAction();
		assert.strictEqual(run.Pr.Kept, undefined, "Cleared");
		AscCommon.History.Undo();
		assert.ok(kept.IsEqual(run.Pr.Kept), "Back after undo");
	});

	QUnit.test("Distributed text", function (assert)
	{
		AscTest.ClearDocument();
		const sectPr = AscTest.GetFinalSection();
		sectPr.SetPageSize(400, 1000);
		sectPr.SetPageMargins(50, 50, 50, 50);
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		const run = AscTest.CreateRun();
		paragraph.AddToContent(0, run);
		run.AddText("abc");

		function GetEnds(jc)
		{
			paragraph.SetParagraphAlign(jc);
			AscTest.Recalculate();
			const range = paragraph.Lines[0].Ranges[0];
			const letters = run.Content.map(function (item) {return item.GetWidthVisible();});
			return {start : range.XVisible, letters : letters, width : range.W};
		}

		const left = GetEnds(AscCommon.align_Left);
		const both = GetEnds(AscCommon.align_Distributed);
		assert.strictEqual(both.start, 50, "Starts at the margin");
		const added = (300 - left.width) / 2;
		assert.ok(Math.abs(both.letters[0] - left.letters[0] - added) < 0.01, "The only line is stretched, also between letters");
		assert.ok(Math.abs(both.letters[1] - left.letters[1] - added) < 0.01, "Each gap gets the same");
	});

	QUnit.test("A copied equation keeps its alignment", function(assert)
	{
		const math = new AscWord.ParaMath();
		assert.strictEqual(math.Copy().Jc, undefined, "The default of the document");
		math.Set_Align(AscCommon.align_Left);
		assert.strictEqual(math.Copy().Jc, AscCommon.align_Left);
	});
});
