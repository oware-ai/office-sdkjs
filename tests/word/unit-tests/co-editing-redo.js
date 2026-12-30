/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const localHistory  = AscCommon.History;
	const coEditing     = AscCommon.CollaborativeEditing;
	const coHistory     = coEditing.CoHistory;
	coHistory.saveChanges = function () {};

	const FIRST_CODE = 0x4E00;
	let nextCode, run, paragraph;

	function Reset()
	{
		AscTest.ClearDocument();
		paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		run = AscTest.CreateRun();
		paragraph.AddToContent(0, run);
		coHistory.clear();
		localHistory.Clear();
		nextCode = FIRST_CODE;
	}
	// Every character is there once, so that each can be followed
	function Insert(pos, count)
	{
		for (let i = 0; i < count; ++i)
			run.AddToContent(pos + i, new AscWord.CRunText(nextCode++));
	}
	function Remove(pos, count)
	{
		run.RemoveFromContent(pos, count);
	}
	function GetText()
	{
		return run.Content.map(function (item) {return String.fromCharCode(item.GetCodePoint());}).join("");
	}
	function GetChanges(edit)
	{
		localHistory.Create_NewPoint(0);
		edit();
		const changes = localHistory.Points[localHistory.Index].Items.map(function (item) {return item.Data;});
		localHistory.Remove_LastPoint();
		coEditing.Clear_DCChanges();
		return changes;
	}
	function Own(edit)
	{
		coHistory.AddOwnChanges(GetChanges(edit), null);
	}
	function Other(edit)
	{
		GetChanges(edit).forEach(function (change) {coHistory.AddChange(change);});
	}
	function Undo()
	{
		coEditing.Undo();
	}
	function Redo()
	{
		coEditing.Redo();
	}
	function Only(text, chars)
	{
		return text.split("").filter(function (char) {return chars.includes(char);}).join("");
	}

	QUnit.module("Redo of own steps while others are in the document", {beforeEach : Reset});

	QUnit.test("Steps come back in their order", function (assert)
	{
		Own(function () {Insert(0, 3);});
		Own(function () {Insert(1, 2);});
		Own(function () {Remove(0, 2);});
		const text = GetText();
		assert.false(coEditing.CanRedo());
		Undo();
		Undo();
		Undo();
		assert.strictEqual(GetText(), "");
		assert.false(coEditing.CanUndo());
		Redo();
		assert.strictEqual(GetText().length, 3);
		Redo();
		assert.strictEqual(GetText().length, 5);
		Redo();
		assert.strictEqual(GetText(), text);
		assert.false(coEditing.CanRedo());
		Undo();
		assert.strictEqual(GetText().length, 5, "A step that came back can be undone again");
		assert.true(coEditing.CanRedo());
	});

	QUnit.test("A new own step ends the redo, one of another person doesn't", function (assert)
	{
		Own(function () {Insert(0, 3);});
		Undo();
		Other(function () {Insert(0, 1);});
		assert.true(coEditing.CanRedo());
		Own(function () {Insert(0, 1);});
		assert.false(coEditing.CanRedo());
	});

	QUnit.test("Formatting and paragraphs come back", function (assert)
	{
		Own(function () {Insert(0, 2);});
		Own(function () {run.SetBold(true);});
		Own(function ()
		{
			const added = AscTest.CreateParagraph();
			logicDocument.AddToContent(1, added);
		});
		const count = logicDocument.GetElementsCount();
		Undo();
		Undo();
		assert.strictEqual(logicDocument.GetElementsCount(), count - 1);
		assert.notStrictEqual(run.GetDirectTextPr().Bold, true);
		Other(function () {logicDocument.AddToContent(0, AscTest.CreateParagraph());});
		Redo();
		Redo();
		assert.strictEqual(logicDocument.GetElementsCount(), count + 1);
		assert.strictEqual(logicDocument.GetElement(1), paragraph);
		assert.strictEqual(run.GetDirectTextPr().Bold, true);
	});

	QUnit.test("Any mix of steps with changes of another person in between", function (assert)
	{
		let seed = 1;
		const random = function (count)
		{
			seed = (seed * 16807) % 2147483647;
			return seed % count;
		};
		const edit = function ()
		{
			const length = run.Content.length;
			if (length > 2 && 0 === random(3))
			{
				const pos = random(length - 1);
				Remove(pos, 1 + random(Math.min(3, length - pos)));
			}
			else
			{
				Insert(random(length + 1), 1 + random(3));
			}
		};
		const failed = [];
		for (let round = 0; round < 400; ++round)
		{
			Reset();
			Other(function () {Insert(0, 8);});
			let removedByOther = "";
			const other = function ()
			{
				if (random(2))
					return;
				const before = GetText();
				Other(edit);
				const after = GetText();
				removedByOther += before.split("").filter(function (char) {return !after.includes(char);}).join("");
			};
			const steps = 1 + random(4);
			for (let i = 0; i < steps; ++i)
			{
				Own(edit);
				other();
			}
			const start = GetText();
			const undone = 1 + random(steps);
			for (let i = 0; i < undone; ++i)
			{
				Undo();
				other();
			}
			const isStopped = random(3) === 0;
			if (isStopped)
			{
				// Part of the way and back
				Redo();
				other();
				Undo();
				other();
			}
			const middle = GetText();
			for (let i = 0; i < undone; ++i)
			{
				Redo();
				other();
			}
			const end = GetText();
			const kept = start.split("").filter(function (char) {return !removedByOther.includes(char);}).join("");
			if (Only(end, kept) !== kept)
				failed.push([round, "lost or moved", start, end].join(" "));
			else if (Only(end, middle) !== Only(middle, end))
				failed.push([round, "order", middle, end].join(" "));
			else if (new Set(end).size !== end.length)
				failed.push([round, "twice", end].join(" "));
		}
		assert.deepEqual(failed.slice(0, 5), [], failed.length + " of 400 rounds");
	});
});
