/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// Whole documents go through the binary format: styles, comments and content controls come back as they were
$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();

	// The forms addon packs its part with a wasm module that the test page doesn't load
	function MemoryZLib()
	{
		this.files = {};
	}
	MemoryZLib.prototype.create     = function() {this.files = {}; return true;};
	MemoryZLib.prototype.addFile    = function(path, data) {this.files[path] = Array.from(data); return true;};
	MemoryZLib.prototype.getFile    = function(path) {return this.files[path] ? new Uint8Array(this.files[path]) : null;};
	MemoryZLib.prototype.removeFile = function(path) {return delete this.files[path];};
	MemoryZLib.prototype.getPaths   = function() {return Object.keys(this.files);};
	MemoryZLib.prototype.save       = function() {return new TextEncoder().encode(JSON.stringify(this.files));};
	MemoryZLib.prototype.open       = function(data) {this.files = JSON.parse(new TextDecoder().decode(data)); return true;};
	MemoryZLib.prototype.close      = function() {this.files = {};};

	function WithZLib(func)
	{
		const api = logicDocument.DrawingDocument.m_oWordControl.m_oApi;
		if (!api.macros)
			api.macros = new AscCommon.CDocumentMacros();

		const zLib = AscCommon.ZLib;
		try
		{
			AscCommon.ZLib = MemoryZLib;
			return func();
		}
		finally
		{
			AscCommon.ZLib = zLib;
		}
	}
	function Save()
	{
		return WithZLib(function() {return new AscCommonWord.BinaryFileWriter(logicDocument).Write();});
	}
	function Open(data)
	{
		// Lists and building blocks would be added to those of the last file, twice as many each time
		logicDocument.Numbering.AbstractNum = {};
		logicDocument.Numbering.Num = {};
		logicDocument.GetGlossaryDocument().FileDocParts = [];
		WithZLib(function() {new AscCommonWord.BinaryFileReader(logicDocument, {}).Read(data);});
	}
	function Reopen()
	{
		Open(Save());
	}
	function GetStyle(name)
	{
		return logicDocument.Styles.Get(logicDocument.Styles.GetStyleIdByName(name));
	}
	function AddStyle(name, fileId, type)
	{
		const style = new AscWord.CStyle(name, null, null, type);
		if (fileId)
		{
			style.Kept = new AscWord.KeptValues();
			style.Kept.Add("id", fileId);
		}
		logicDocument.Styles.Add(style);
		return style;
	}
	function GetFileIds()
	{
		const result = {};
		const styles = logicDocument.Styles.Style;
		Object.keys(styles).forEach(function(id) {result[styles[id].Name] = styles[id].Kept && styles[id].Kept.Get("id");});
		return result;
	}

	QUnit.module("Settings of a file that the editor doesn't use", {
		beforeEach : function()
		{
			AscTest.ClearDocument();
			logicDocument.Styles = new AscWord.CStyles();
			logicDocument.Comments = new AscCommon.CComments(logicDocument);
			logicDocument.AddToContent(0, AscTest.CreateParagraph());
		}
	});

	QUnit.test("Styles keep their ids", function (assert)
	{
		const base  = AddStyle("My base", "MyBase");
		const style = AddStyle("My style", "MyStyle");
		style.Set_BasedOn(base.GetId());
		style.Set_Next(base.GetId());
		style.Kept.Add("aliases", "short");
		style.Kept.Add("w22", 1);
		logicDocument.GetElement(0).SetPStyle(style.GetId());

		for (let trip = 1; trip < 3; ++trip)
		{
			Reopen();
			const result = GetStyle("My style");
			assert.strictEqual(result.Kept.Get("id"), "MyStyle", "Id after trip " + trip);
			assert.strictEqual(GetStyle("My base").Kept.Get("id"), "MyBase", "Id of the base after trip " + trip);
			assert.strictEqual(result.BasedOn, GetStyle("My base").GetId(), "Base after trip " + trip);
			assert.strictEqual(result.Next, GetStyle("My base").GetId(), "Next after trip " + trip);
			assert.strictEqual(result.Kept.Get("aliases"), "short", "Aliases after trip " + trip);
			assert.strictEqual(result.Kept.Get("w22"), 1, "Locked after trip " + trip);
			assert.strictEqual(logicDocument.GetElement(0).GetParagraphStyle(), result.GetId(), "Used after trip " + trip);
		}
	});

	QUnit.test("Ids of styles stay unique", function (assert)
	{
		const own = AddStyle("Own", null);
		AddStyle("Taken", own.GetId());
		AddStyle("First", "Same");
		AddStyle("Second", "Same");
		Reopen();

		const ids = GetFileIds();
		assert.strictEqual(ids["Taken"], own.GetId(), "The style from the file keeps its id");
		assert.notStrictEqual(ids["Own"], own.GetId(), "The new style gets another one");
		assert.strictEqual(ids["First"], "Same", "The first one keeps the id");
		assert.notStrictEqual(ids["Second"], "Same", "The second one gets another");
		const values = Object.values(ids).filter(function(id) {return !!id;}); // the others were not in the file
		assert.strictEqual(new Set(values).size, values.length, "All ids are different");
	});

	QUnit.test("Window, place and history of links", function (assert)
	{
		const FRAME = AscCommon.Base64.encode(new Uint8Array([95, 0, 98, 0])); // _b
		const getLinks = function()
		{
			return logicDocument.GetElement(0).Content.filter(function(item) {return item instanceof ParaHyperlink;});
		};
		const add = function(values)
		{
			const link = new ParaHyperlink();
			link.SetValue("https://example.com/");
			const run = new AscWord.CRun();
			run.AddText("Link");
			link.AddToContent(0, run);
			if (values)
			{
				const kept = new AscWord.KeptValues();
				Object.keys(values).forEach(function(key) {kept.Add(key, values[key]);});
				link.SetKept(kept);
			}
			logicDocument.GetElement(0).AddToContentToEnd(link);
		};
		add({w4 : 0, w5 : FRAME, w6 : FRAME});
		add({w4 : 0, w7 : 1});
		add(null);
		Reopen();
		Reopen();

		const links = getLinks();
		assert.strictEqual(links.length, 3);
		assert.deepEqual(links[0].Kept.Values, {w4 : 0, w5 : FRAME, w6 : FRAME}, "As it was");
		assert.deepEqual(links[1].Kept.Values, {w4 : 0, w7 : 1}, "Subdocument");
		assert.strictEqual(links[2].Kept.Get("w4"), 1, "A new link is added to the history");
		assert.deepEqual(links[0].Copy(false).Kept.Values, links[0].Kept.Values, "Copy");

		const change = new CChangesHyperlinkKeptValues(links[0], undefined, links[0].Kept);
		const memory = new AscCommon.CMemory();
		change.WriteToBinary(memory);
		const result = new CChangesHyperlinkKeptValues(links[2]);
		result.ReadFromBinary(new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition()));
		result.Redo();
		assert.deepEqual(links[2].Kept.Values, links[0].Kept.Values, "For others and for the server");

		links[0].SetValue("https://example.com/");
		assert.strictEqual(links[0].Kept.Get("w5"), FRAME, "The same address");
		links[0].SetValue("https://example.org/");
		assert.deepEqual(links[0].Kept.Values, {w4 : 0, w6 : FRAME}, "The place was in the old one");
		links[1].SetValue("https://example.org/");
		assert.deepEqual(links[1].Kept.Values, {w4 : 0}, "Not the subdocument anymore");
	});

	QUnit.test("Subdocument flag before the address, as written by the converter", function (assert)
	{
		// The SDK writes the address first, so reopening its own output misses this case.
		const item = (type, bytes) => [type, bytes.length, 0, 0, 0, ...bytes];
		const address = Array.from("chapter.docx").flatMap(c => [c.charCodeAt(0), 0]);
		const run = item(5, item(8, item(0, address)));
		const link = item(10, [...item(7, [1]), ...item(1, address), ...item(0, run)]);
		const paragraph = item(0, item(2, link));
		// One document table at offset 6.
		const data = new Uint8Array([1, 6, 6, 0, 0, 0, paragraph.length, 0, 0, 0, ...paragraph]);
		WithZLib(function() {
			new AscCommonWord.BinaryFileReader(logicDocument, {}).ReadFromStream(new AscCommon.FT_Stream2(data, data.length));
		});
		Reopen();
		const result = logicDocument.GetElement(0).Content.find(item => item instanceof ParaHyperlink);
		assert.strictEqual(result.GetValue(), "chapter.docx");
		assert.strictEqual(result.Kept.Get("w7"), 1, "Still a subdocument after saving");
	});

	QUnit.test("Columns and place of bookmarks and moved text", function (assert)
	{
		g_oTableId.TurnOff(); // the classes of moved text use the table directly, not the one of the tests
		const paragraph = logicDocument.GetElement(0);
		const create = function(mark, values)
		{
			mark.Kept = new AscWord.KeptValues();
			Object.keys(values).forEach(function(key) {mark.Kept.Add(key, values[key]);});
			paragraph.AddToContentToEnd(mark);
		};
		create(new CParagraphBookmark(true, "77", "Columns"), {w2 : 1, w3 : 0, w4 : 2});
		create(new CParaRevisionMove(true, true, "moved", undefined), {w1 : 1, w2 : 3, w4 : 0});
		create(new CParaRevisionMove(false, true, "moved", undefined), {w4 : 1});
		create(new CParagraphBookmark(false, "77", "Columns"), {w2 : 0});
		Reopen();
		Reopen();

		const marks = logicDocument.GetElement(0).Content.filter(function(item) {return item instanceof CParagraphBookmark || item instanceof CParaRevisionMove;});
		const expected = [{w2 : 1, w3 : 0, w4 : 2}, {w1 : 1, w2 : 3, w4 : 0}, {w4 : 1}, {w2 : 0}];
		assert.deepEqual(marks.map(function(mark) {return mark.Kept && mark.Kept.Values;}), expected, "Saved and opened");
		assert.deepEqual(marks.map(function(mark) {return mark.Copy().Kept.Values;}), expected, "Copied");

		marks.forEach(function(mark, index)
		{
			const memory = new AscCommon.CMemory();
			mark.Write_ToBinary2(memory);
			const reader = new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition());
			reader.GetLong();
			const result = mark.Copy();
			result.Kept = undefined;
			result.Read_FromBinary2(reader);
			assert.deepEqual(result.Kept.Values, expected[index], "For others and for the server");
		});
		g_oTableId.TurnOn();
	});

	QUnit.test("Background of the pages", function (assert)
	{
		const XML = '<w:background><v:background o:bwmode="white"/><v:fill recolor="t"/></w:background>';
		const background = new AscWord.DocumentBackground(new AscWord.CDocumentColor(255, 0, 0));
		background.Kept = new AscWord.KeptValues();
		background.Kept.Add("xv:background", XML);

		const memory = new AscCommon.CMemory();
		background.copy().writeToBinary(memory);
		const result = new AscWord.DocumentBackground();
		result.readFromBinary(new AscCommon.FT_Stream2(memory.data, memory.GetCurPosition()));
		assert.strictEqual(result.Kept.Get("xv:background"), XML, "For others and for the server");
	});

	QUnit.test("Content of comments", function (assert)
	{
		const CONTENT = AscCommon.Base64.encode(new Uint8Array([1, 2, 3, 4, 5]));
		function CreateData(text, id)
		{
			const data = new AscCommon.CCommentData();
			data.m_sText      = text;
			data.m_sUserName  = "A & B";
			data.m_nDurableId = id;
			return data;
		}
		// What the writer sends to the converter
		function GetWritten()
		{
			const memory = new AscCommon.CMemory();
			const writer = new BinaryCommentsTableWriter(memory, logicDocument, {}, {}, comment.IsGlobalComment());
			writer.WriteComments();
			const stream = new AscCommon.FT_Stream2(memory.GetData(), memory.GetCurPosition());
			const comments = {};
			const reader = new Binary_CommentsTableReader(logicDocument, {}, stream, comments);
			reader.bcr.Read1(memory.GetCurPosition(), function(t, l) {return reader.ReadComments(t, l);});
			return Object.values(comments);
		}

		const data  = CreateData("text", 100);
		const reply = CreateData("reply", 101);
		data.Add_Reply(reply);
		logicDocument.Comments.SetFileContent(data, CONTENT);
		logicDocument.Comments.SetFileContent(reply, CONTENT);
		const comment = new AscCommon.CComment(logicDocument.Comments, data);
		logicDocument.Comments.Add(comment);

		assert.strictEqual(GetWritten()[0].Content, CONTENT, "Unchanged comment");
		assert.strictEqual(GetWritten()[0].Replies[0].Content, CONTENT, "Unchanged reply");

		data.m_bSolved = true;
		assert.strictEqual(GetWritten()[0].Content, CONTENT, "Solved comment");

		data.m_sText = "other";
		assert.strictEqual(GetWritten()[0].Content, CONTENT, "Edited comment: the converter changes its text");
		assert.strictEqual(GetWritten()[0].Text, "other", "Text of the edited comment");
		assert.strictEqual(logicDocument.Comments.GetFileContent(data, {}).text, "text", "Text that the content has");
		data.m_sText = "";
		assert.strictEqual(GetWritten()[0].Content, undefined, "Comment without text");
		assert.strictEqual(GetWritten()[0].Replies[0].Content, CONTENT, "Its reply is still the same");
	});

	QUnit.test("Comments that the interface makes anew", function (assert)
	{
		const Create = function(name, text, time, id)
		{
			const data = new AscCommon.CCommentData();
			data.m_sUserName  = name;
			data.m_sUserId    = "id of " + name;
			data.m_sText      = text;
			data.m_sTime      = time;
			data.m_nDurableId = id;
			return data;
		};
		const old = Create("Ann", "text", "1", 100);
		old.m_sInitials   = "XY";
		old.m_sProviderId = "AD";
		old.Add_Reply(Create("Bo", "yes", "2", 101));
		old.Add_Reply(Create("Bo", "no", "3", 102));
		old.m_aReplies[1].m_sInitials = "BB";

		const changed = Create("Ann", "text", "1", 100);
		changed.Add_Reply(Create("Bo", "no", "3", 7));
		changed.Add_Reply(Create("Ann", "yes", "2", 8));
		changed.KeepFileData(old);
		assert.deepEqual([changed.m_sInitials, changed.m_sProviderId], ["XY", "AD"], "The comment");
		assert.deepEqual(changed.m_aReplies.map(reply => [reply.m_nDurableId, reply.m_sInitials]), [[102, "BB"], [8, ""]], "Its replies");

		const other = Create("Bo", "text", "1", 100);
		other.KeepFileData(old);
		assert.deepEqual([other.m_sInitials, other.m_sProviderId], ["", ""], "Of another person");
	});

	QUnit.test("Lists in comments", function (assert)
	{
		const numbering = logicDocument.GetNumbering();
		numbering.CreateNum(); // so that the list gets another number than in the file
		const num  = numbering.CreateNum();
		const data = new AscCommon.CCommentData();
		data.m_sText      = "text";
		data.m_nDurableId = 100;

		const comments = logicDocument.Comments;
		const content  = AscCommon.Base64.encode(new Uint8Array([9, 0x2C, 1, 0, 0, 9]));
		comments.SetFileContent(data, content, [1], {300 : num});

		const map = BinaryNumberingTableWriter.GetNumIdMap(logicDocument);
		assert.strictEqual(map[num.GetId()], Object.keys(numbering.Num).indexOf(num.GetId()) + 1, "Number in the new file");
		assert.deepEqual(Array.from(comments.GetFileContent(data, map).bytes), [9, map[num.GetId()], 0, 0, 0, 9], "The list has the new number");
		assert.strictEqual(comments.GetFileContent(data, {}), null, "The list is gone");

		data.m_nDurableId = 101;
		comments.SetFileContent(data, content, [1], {});
		assert.strictEqual(comments.GetFileContent(data, map), null, "The file has no such list");
	});

	QUnit.test("Content controls", function (assert)
	{
		function AddControl(text)
		{
			const paragraph = AscTest.CreateParagraph();
			logicDocument.AddToContent(0, paragraph);
			const control = new AscWord.CInlineLevelSdt();
			paragraph.AddToContent(0, control);
			control.ReplacePlaceHolderWithContent();
			const run = AscTest.CreateRun();
			control.AddToContent(0, run);
			run.AddText(text);
			return control;
		}
		function CreateKept(values)
		{
			const kept = new AscWord.KeptValues();
			Object.keys(values).forEach(function(key) {kept.Add(key, values[key]);});
			return kept;
		}
		function Find()
		{
			return logicDocument.GetElement(0).GetAllContentControls()[0];
		}

		let control = AddControl("some text");
		control.SetContentControlText(true);
		const endPr = AscCommon.Base64.encode(new Uint8Array([0, 1, 1])); // bold
		control.SetKeptValues(CreateKept({"multiLine" : 1, "tabIndex" : 3, "endPr" : endPr}));
		assert.true(control.IsPlainTextContent(), "Plain text");
		assert.true(control.Copy(false).IsPlainTextContent(), "Copy is plain text too");
		assert.strictEqual(control.Copy(false).Pr.Kept.Get("tabIndex"), 3, "Copy has the kept values");
		Reopen();
		assert.true(Find().Pr.Text, "Still a plain text control");
		assert.strictEqual(Find().Pr.Kept.Get("endPr"), endPr, "Formatting of its end");
		assert.strictEqual(Find().Pr.Kept.Get("multiLine"), 1, "Multiple lines");
		assert.strictEqual(Find().Pr.Kept.Get("tabIndex"), 3, "Tab index");

		control = Find();
		const bold = AscTest.CreateRun();
		bold.AddText("bold");
		bold.SetBold(true);
		control.AddToContent(control.Content.length, bold);
		assert.false(control.IsPlainTextContent(), "Partly bold text is not plain");
		Reopen();
		assert.false(!!Find().Pr.Text, "Written as rich text, because Word refuses the file otherwise");

		AscTest.ClearDocument();
		control = AddControl("citation");
		control.SetKeptValues(CreateKept({"type" : 1}));
		Reopen();
		assert.strictEqual(Find().Pr.Kept.Get("type"), 1, "Citation");

		logicDocument.StartAction(0);
		Find().SetKeptValues(undefined);
		logicDocument.FinalizeAction();
		assert.strictEqual(Find().Pr.Kept, undefined, "Removed");
		AscCommon.History.Undo();
		assert.strictEqual(Find().Pr.Kept.Get("type"), 1, "Back after undo");
	});

	QUnit.test("Lists", function (assert)
	{
		const style = AddStyle("My list", "MyList");
		const num = logicDocument.GetNumbering().CreateNum();
		const abstractNum = logicDocument.GetNumbering().GetAbstractNum(num.GetAbstractNumId());
		abstractNum.SetLvlPStyle(0, style.GetId());
		abstractNum.Kept = new AscWord.KeptValues();
		abstractNum.Kept.Add("w3", 2);
		abstractNum.Kept.Add("w39", 0x7310EC42);
		abstractNum.Kept.Add("w41", "TQB5AA==");
		const level = abstractNum.GetLvl(1).Copy();
		level.Kept = new AscWord.KeptValues();
		level.Kept.Add("w30", 1);
		level.Kept.Add("w31", 0x040C0019);
		abstractNum.SetLvl(1, level);
		logicDocument.GetElement(0).SetNumPr(num.GetId(), 0);
		const data = Save();
		logicDocument.Numbering = new AscWord.CNumbering();
		Open(data);

		const numPr  = logicDocument.GetElement(0).GetNumPr();
		const result = logicDocument.GetNumbering().GetAbstractNum(logicDocument.GetNumbering().GetNum(numPr.NumId).GetAbstractNumId());
		assert.strictEqual(result.GetLvl(0).GetPStyle(), GetStyle("My list").GetId(), "A level finds its style by the id of the file");
		assert.strictEqual(result.Kept.Get("w3"), 2, "Kind of list");
		assert.strictEqual(result.Kept.Get("w39"), 0x7310EC42, "Template");
		assert.strictEqual(result.Kept.Get("w41"), "TQB5AA==", "Name");
		assert.deepEqual(result.GetLvl(1).Copy().Kept.Values, {"w30" : 1, "w31" : 0x040C0019}, "Unused level and its template");
	});

	QUnit.test("Settings", function (assert)
	{
		const xml = '<w:kept><w:content><w:settings><w:updateFields w:val="true"/></w:settings></w:content></w:kept>';
		logicDocument.Settings.Kept = new AscWord.KeptValues();
		logicDocument.Settings.Kept.Add("xw:content", xml);
		const data = Save();
		logicDocument.Settings.Kept = undefined;
		Open(data);
		assert.strictEqual(logicDocument.Settings.Kept.Get("xw:content"), xml, "They come back");
		logicDocument.Settings.Kept = undefined;
	});

	QUnit.test("Compatibility settings", function (assert)
	{
		const settings = logicDocument.Settings;
		const url = "http://schemas.microsoft.com/office/word";
		const setting = {name : "useWord2013TrackBottomHyphenation", url : url, value : "1"};

		settings.CompatSettings = [setting];
		settings.CompatFlags = [0, (1 << 9) | (1 << 5), 0];
		settings.DoNotUseHTMLParagraphAutoSpacing = true;
		Reopen();
		assert.deepEqual(settings.CompatSettings, [setting], "Only those of the file");
		assert.strictEqual(settings.CompatFlags[1], (1 << 9) | (1 << 5), "Also the switches that the editor doesn't use");

		settings.CompatSettings = [];
		Reopen();
		assert.deepEqual(settings.CompatSettings, [], "None");

		settings.CompatSettings = undefined;
		settings.CompatFlags = null;
		settings.DoNotUseHTMLParagraphAutoSpacing = false;
		Reopen();
		assert.deepEqual(settings.CompatSettings.map(function (item) {return item.name;}),
			["overrideTableStyleFontSizeAndJustification", "enableOpenTypeFeatures", "doNotFlipMirrorIndents"], "Defaults for a file without any");
		settings.CompatSettings = undefined;
		settings.CompatFlags = null;
	});

	QUnit.test("Building blocks", function (assert)
	{
		const glossary = logicDocument.GetGlossaryDocument();
		const docPart  = glossary.CreateDocPart("My block");
		docPart.SetDocPartCategory("General", 1);
		const run = new AscWord.CRun();
		run.AddText("Text of the block");
		docPart.GetFirstParagraph().AddToContent(0, run);
		glossary.AddFileDocPart(docPart);
		const settings = new AscWord.DocumentSettings(null);
		settings.ListSeparator = ";";
		glossary.SetFileSettings(settings);
		const data = Save();

		logicDocument.GlossaryDocument = new CGlossaryDocument(logicDocument);
		Open(data);
		const result = logicDocument.GetGlossaryDocument();
		assert.strictEqual(result.GetFileDocParts().length, 1, "Nothing refers to it, but it is saved. The default ones are not");
		assert.strictEqual(result.GetFileDocParts()[0].GetDocPartName(), "My block", "Name");
		assert.strictEqual(result.GetFileDocParts()[0].GetText().trim(), "Text of the block", "Content");
		assert.strictEqual(result.GetFileSettings().ListSeparator, ";", "Its settings");
	});

	QUnit.test("Sides of a picture that get text", function (assert)
	{
		const largest = 1;
		const drawing = AscTest.CreateImage(50, 50);
		drawing.Set_DrawingType(drawing_Anchor);
		drawing.Set_WrappingType(WRAPPING_TYPE_SQUARE);
		drawing.SetWrapText(largest);
		const run = new AscWord.CRun();
		run.AddToContent(0, drawing);
		logicDocument.GetElement(0).AddToContent(0, run);
		assert.strictEqual(drawing.Copy().wrapText, largest, "A copy");

		[WRAPPING_TYPE_SQUARE, WRAPPING_TYPE_TIGHT, WRAPPING_TYPE_THROUGH].forEach(function(type)
		{
			logicDocument.GetAllDrawingObjects()[0].Set_WrappingType(type);
			Reopen();
			const drawings = logicDocument.GetAllDrawingObjects();
			assert.strictEqual(drawings.length, 1, "The picture is there");
			assert.strictEqual(drawings[0].wrappingType, type, "Wrapping");
			assert.strictEqual(drawings[0].wrapText, largest, "Sides");
		});
	});

	QUnit.test("Soft hyphens", function (assert)
	{
		const run = new AscWord.CRun();
		run.AddText("hy");
		run.AddToContentToEnd(AscWord.CreateSoftHyphen());
		run.AddText("phen \u00AD");
		logicDocument.GetElement(0).AddToContent(0, run);
		Reopen();
		const items = [];
		logicDocument.GetElement(0).CheckRunContent(function(run)
		{
			run.Content.forEach(function(item)
			{
				if (item.IsText() && 0x00AD === item.GetCodePoint())
					items.push(item.IsSoftHyphen());
			});
		});
		assert.deepEqual(items, [true, false], "The soft hyphen and the character are both there");
	});

	QUnit.test("Settings of table cells", function (assert)
	{
		const hideMark = "w12", fitText = "w14";
		const table = AscTest.CreateTable(1, 2);
		logicDocument.AddToContent(0, table);
		const pr = table.GetRow(0).GetCell(0).Pr.Copy();
		pr.Kept = new AscWord.KeptValues();
		pr.Kept.Add(hideMark, 1);
		pr.Kept.Add(fitText, 0);
		table.GetRow(0).GetCell(0).Set_Pr(pr);

		const getKept = function(table, cell) {return table.GetRow(0).GetCell(cell).Pr.Kept;};
		assert.strictEqual(getKept(table.Copy(logicDocument), 0).Get(hideMark), 1, "A copy of the table");

		const writer = new AscCommon.CMemory();
		pr.Write_ToBinary(writer);
		const copy = new CTableCellPr();
		copy.Read_FromBinary(new AscCommon.FT_Stream2(writer.data, writer.GetCurPosition()));
		assert.ok(copy.Is_Equal(pr), "Changes");

		Reopen();
		const result = logicDocument.GetElement(0);
		assert.strictEqual(getKept(result, 0).Get(hideMark), 1, "hideMark");
		assert.strictEqual(getKept(result, 0).Get(fitText), 0, "tcFitText");
		assert.strictEqual(getKept(result, 1), undefined, "The other cell has none");
	});

	QUnit.test("Notes without a reference", function (assert)
	{
		AscTest.ClearDocument();
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		const addText = function(note, text)
		{
			const run = new AscWord.CRun(note.GetElement(0));
			run.AddText(text);
			note.GetElement(0).AddToContent(0, run);
		};
		const addNote = function(controller, text, Reference)
		{
			const note = controller.CreateFootnote ? controller.CreateFootnote() : controller.CreateEndnote();
			addText(note, text);
			const run = new AscWord.CRun(paragraph);
			run.AddToContent(0, new Reference(note));
			paragraph.AddToContent(0, run);
			return run;
		};
		const getTexts = function(controller)
		{
			return (controller.unusedNotes || []).map(function(note) {return note.content.GetElement(0).GetText().trim();});
		};
		const unused = new AscCommonWord.CFootEndnote(logicDocument.Footnotes);
		addText(unused, "Nobody refers to it");
		logicDocument.Footnotes.unusedNotes = [{type : null, content : unused}];
		addNote(logicDocument.Footnotes, "Used", AscWord.CRunFootnoteReference);
		addNote(logicDocument.Endnotes, "Used at the end", AscWord.CRunEndnoteReference);

		for (let trip = 1; trip < 3; ++trip)
		{
			Reopen();
			assert.deepEqual(getTexts(logicDocument.Footnotes), ["Nobody refers to it"], "Kept after trip " + trip);
			assert.deepEqual(getTexts(logicDocument.Endnotes), [], "Not the endnote that is used, trip " + trip);
		}

		logicDocument.GetElement(0).Content.slice(0, 2).forEach(function(run) {run.ClearContent && run.ClearContent();});
		Reopen();
		assert.deepEqual(getTexts(logicDocument.Footnotes), ["Nobody refers to it"], "A note that is deleted in the editor doesn't come back");
		assert.deepEqual(getTexts(logicDocument.Endnotes), [], "Nor an endnote");
	});

	QUnit.test("Ink that is shown as a picture", function (assert)
	{
		const drawing = AscTest.CreateImage(50, 50);
		drawing.GraphicObj.blipFill.RasterImageId = "image1.png";
		drawing.GraphicObj.keptRecords = [{type : 200, data : new Uint8Array([1, 2])}];
		drawing.GraphicObj.keptImage = "image1.png";
		const run = new AscWord.CRun();
		run.AddToContent(0, drawing);
		logicDocument.GetElement(0).AddToContent(0, run);

		for (let trip = 1; trip < 3; ++trip)
		{
			Reopen();
			const data = logicDocument.GetAllDrawingObjects().map(function(drawing) {return drawing.GraphicObj.keptRecords;}).filter(Boolean)
				.map(function(records) {return Array.from(records[0].data);});
			assert.deepEqual(data, [[1, 2]], "The ink is there after trip " + trip);
		}
	});

	QUnit.test("Extensions of a drawing", function (assert)
	{
		const paragraph = logicDocument.GetElement(0);
		const shape = AscFormat.ExecuteNoHistory(function()
		{
			const result = new AscFormat.CShape();
			result.setBDeleted(false);
			result.setWordShape(true);
			result.setSpPr(new AscFormat.CSpPr());
			result.spPr.setParent(result);
			result.spPr.setXfrm(new AscFormat.CXfrm());
			result.spPr.xfrm.setExtX(20);
			result.spPr.xfrm.setExtY(20);
			result.spPr.setGeometry(AscFormat.CreateGeometry("rect"));
			return result;
		}, this, []);
		const drawing = new AscCommonWord.ParaDrawing(20, 20, shape, logicDocument.DrawingDocument, logicDocument, null);
		shape.setParent(drawing);
		const run = new AscWord.CRun(paragraph);
		run.AddToContent(0, drawing);
		paragraph.AddToContent(0, run);

		const creationId = [1, 0, 0, 0, 65, 0];
		const extension  = [2, 0, 0, 0, 60, 0, 47, 0];
		drawing.docPr.keptRecords = [{type : 2, data : new Uint8Array(creationId)}, {type : 200, data : new Uint8Array(extension)}];
		shape.spPr.keptRecords = [{type : 5, data : new Uint8Array([1, 2, 3])}];

		for (let trip = 1; trip < 3; ++trip)
		{
			Reopen();
			const result = logicDocument.GetAllDrawingObjects()[0];
			assert.ok(result, "The drawing is there after trip " + trip);
			const records = result.docPr.keptRecords || [];
			assert.deepEqual(records.map(function(record) {return [record.type, Array.from(record.data)];}),
				[[2, creationId], [200, extension]], "Extensions after trip " + trip);
			assert.deepEqual(Array.from(result.GraphicObj.spPr.keptRecords[0].data), [1, 2, 3], "3D settings after trip " + trip);
		}
	});

	function AddTextBox(text, link)
	{
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(logicDocument.GetElementsCount(), paragraph);
		const shape = AscFormat.ExecuteNoHistory(function()
		{
			const result = new AscFormat.CShape();
			result.setBDeleted(false);
			result.setWordShape(true);
			result.setSpPr(new AscFormat.CSpPr());
			result.spPr.setParent(result);
			result.spPr.setXfrm(new AscFormat.CXfrm());
			result.spPr.xfrm.setExtX(20);
			result.spPr.xfrm.setExtY(20);
			result.spPr.setGeometry(AscFormat.CreateGeometry("rect"));
			if (text)
				result.createTextBoxContent();
			return result;
		}, this, []);
		const drawing = new AscCommonWord.ParaDrawing(20, 20, shape, logicDocument.DrawingDocument, logicDocument, null);
		shape.setParent(drawing);
		shape.textBoxLink = link;
		const run = new AscWord.CRun(paragraph);
		run.AddToContent(0, drawing);
		paragraph.AddToContent(0, run);
		return drawing;
	}

	QUnit.test("Placement of a drawing", function (assert)
	{
		const drawing = AddTextBox(false);
		drawing.Set_DrawingType(drawing_Anchor);
		drawing.Set_AllowOverlap(false);
		drawing.Set_LayoutInCell(false);
		drawing.Set_Locked(true);
		AddTextBox(false).Set_DrawingType(drawing_Anchor);

		const copy = drawing.Copy();
		assert.deepEqual([copy.AllowOverlap, copy.LayoutInCell, copy.Locked], [false, false, true], "Copy");

		for (let trip = 1; trip < 3; ++trip)
		{
			Reopen();
			const drawings = logicDocument.GetAllDrawingObjects();
			assert.deepEqual(drawings.map(function(item) {return [item.AllowOverlap, item.LayoutInCell, item.Locked];}),
				[[false, false, true], [true, true, false]], "Trip " + trip);
		}
	});

	QUnit.test("Hidden drawings", function (assert)
	{
		const inline = AddTextBox(false);
		const anchor = AddTextBox(false);
		anchor.Set_DrawingType(drawing_Anchor);
		anchor.Set_WrappingType(WRAPPING_TYPE_SQUARE);
		AddTextBox(false);
		inline.docPr.setIsHidden(true);
		anchor.docPr.setIsHidden(true);
		assert.ok(inline.Copy().IsHidden(), "Copying an inline drawing keeps it hidden");
		assert.ok(anchor.Copy().IsHidden(), "Copying a floating drawing keeps it hidden");

		for (let trip = 1; trip < 3; ++trip)
		{
			Reopen();
			const drawings = logicDocument.GetAllDrawingObjects();
			assert.deepEqual(drawings.map(function(drawing) {return drawing.IsHidden();}), [true, true, false], "Trip " + trip);
			assert.notOk(drawings[1].Use_TextWrap(), "The text isn't wrapped around it");
			AscTest.Recalculate();
			const shown = logicDocument.DrawingObjects.getAllObjectsOnPage(0);
			assert.deepEqual(drawings.map(function(drawing) {return shown.includes(drawing.GraphicObj);}), [false, false, true], "Only the other one is on the page");
			assert.ok(drawings[0].Width > 0, "The one in the line keeps its place");
		}
	});

	QUnit.test("Linked text boxes", function (assert)
	{
		const get = function()
		{
			return logicDocument.GetAllDrawingObjects().map(function(drawing)
			{
				const link = drawing.GraphicObj.textBoxLink;
				return link ? link.id + "/" + link.seq : "-";
			});
		};

		AddTextBox(false, {id : 4, seq : 2});
		AddTextBox(true, {id : 4, seq : 0});
		AddTextBox(false, {id : 4, seq : 1});
		AddTextBox(true);
		AddTextBox(true, {id : 5, seq : 0});
		for (let trip = 1; trip < 3; ++trip)
		{
			Reopen();
			assert.deepEqual(get(), ["4/2", "4/0", "4/1", "-", "-"], "Trip " + trip);
		}

		// a copy doesn't have the number, or the ones that follow would belong to both
		const first = logicDocument.GetAllDrawingObjects()[1].GraphicObj;
		const getLength = function(copyParams)
		{
			const memory = new AscCommon.CMemory();
			AscCommon.pptx_content_writer.WriteTextBoxLink.call({BinaryFileWriter : {
				StartRecord : function() {memory.WriteByte(1);}, _WriteUInt1 : function() {}, EndRecord : function() {}
			}}, first, logicDocument, copyParams, new AscCommonWord.DocSaveParams());
			return memory.GetCurPosition();
		};
		assert.deepEqual([getLength({}), getLength({isCopyPaste : true})], [1, 0], "Saved, but not copied");

		// the one in the middle gets a text of its own
		const middle = logicDocument.GetAllDrawingObjects()[2].GraphicObj;
		AscFormat.ExecuteNoHistory(function() {middle.createTextBoxContent();}, this, []);
		Reopen();
		assert.deepEqual(get(), ["-", "-", "-", "-", "-"], "The links end there");
	});

	QUnit.test("Switches of a table of contents that we don't support", function (assert)
	{
		const change = function(instruction)
		{
			const toc = new CFieldInstructionParser().GetInstructionClass(instruction);
			const pr = new Asc.CTableOfContentsPr();
			pr.put_Hyperlink(toc.IsHyperlinks());
			pr.put_OutlineRange(1, 2);
			toc.SetPr(pr);
			return toc.ToString();
		};
		assert.strictEqual(change('TOC \\o "1-3" \\h \\z \\u'), 'TOC \\o "1-2" \\h \\z \\u ');
		assert.strictEqual(change('TOC \\b "My part" \\f C \\o "1-3" \\* MERGEFORMAT'), 'TOC \\o "1-2" \\b "My part" \\f C \\* MERGEFORMAT ');
		assert.strictEqual(change('TOC \\o "1-3"'), 'TOC \\o "1-2" ');
	});

	QUnit.test("Tooltip of a hyperlink", function (assert)
	{
		AscTest.ClearDocument();
		const paragraph = AscTest.CreateParagraph();
		logicDocument.PushToContent(paragraph);
		["", "My text"].forEach(function (text, index)
		{
			const hyperlink = new ParaHyperlink();
			hyperlink.SetValue("https://example.com/");
			hyperlink.SetToolTip(text);
			const run = new AscWord.Run(paragraph);
			run.AddText("link");
			hyperlink.Add_ToContent(0, run);
			paragraph.AddToContent(index, hyperlink);
		});
		Reopen();
		const links = logicDocument.GetAllHyperlinks ? logicDocument.GetAllHyperlinks() : logicDocument.GetElement(0).Content.filter(item => item instanceof ParaHyperlink);
		assert.deepEqual(links.map(link => link.ToolTip || ""), ["", "My text"], "Only the text that somebody set is saved");
	});

	QUnit.test("Types and behaviors of a building block", function (assert)
	{
		const glossary = logicDocument.GetGlossaryDocument();
		glossary.FileDocParts = []; // those of the tests before
		const TYPES = Asc.c_oAscDocPartType, BEHAVIORS = Asc.c_oAscDocPartBehavior;
		const add = function(name, types, behavior)
		{
			const docPart = glossary.CreateDocPart(name);
			docPart.Pr.Types    = types;
			docPart.Pr.Behavior = behavior;
			glossary.AddFileDocPart(docPart);
		};
		add("Several", TYPES.AutoExp | TYPES.Toolbar, BEHAVIORS.Content | BEHAVIORS.Pg);
		add("All", TYPES.All | TYPES.Normal, BEHAVIORS.P);
		add("Nothing", TYPES.Undefined, BEHAVIORS.Undefined);
		const get = function()
		{
			return glossary.GetFileDocParts().map(function(docPart) {return [docPart.Pr.Name, docPart.Pr.Types, docPart.Pr.Behavior].join();});
		};
		const before = get();
		assert.strictEqual(before.length, 3);
		const data = Save();
		glossary.FileDocParts = [];
		Open(data);
		assert.deepEqual(get(), before);
	});
});
