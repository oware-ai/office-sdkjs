/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

$(function ()
{
	const Api = AscBuilder.Word.Api;
	const saved = {};

	QUnit.module("Tracked changes and fields in the JS API", {
		beforeEach : function()
		{
			const editor = AscTest.Editor;
			saved.isDocumentEditor = editor.isDocumentEditor;
			saved.onTrackRevisions = editor.sync_OnTrackRevisionsChange;
			saved.docInfo          = editor.DocInfo;

			saved.localTrack = AscTest.GetLogicDocument().GetLocalTrackRevisions();
			editor.isDocumentEditor = true;
			editor.sync_OnTrackRevisionsChange = function() {};
			editor.sync_SearchEndCallback = editor.sync_SearchEndCallback || function() {};
			editor.DocInfo = null;
			AscTest.DrawingDocument.Set_RulerState_Columns = function() {};
			AscTest.ClearDocument();
			AscTest.GetLogicDocument().AddToContent(0, new AscWord.Paragraph());
		},
		afterEach : function()
		{
			const editor = AscTest.Editor;
			Api.GetDocument().SetAssistantTrackRevisions(false);
			AscTest.GetLogicDocument().SetLocalTrackRevisions(saved.localTrack);
			AscTest.ClearDocument();
			editor.isDocumentEditor = saved.isDocumentEditor;
			editor.sync_OnTrackRevisionsChange = saved.onTrackRevisions;
			editor.DocInfo = saved.docInfo;
		}
	});

	function addParagraph(text)
	{
		const paragraph = Api.CreateParagraph();
		paragraph.AddText(text);
		Api.GetDocument().Push(paragraph);
		return paragraph;
	}
	function track(name)
	{
		Api.GetDocument().SetAssistantTrackRevisions(true, name);
	}
	function describe(revision)
	{
		return [revision.GetType(), revision.GetText(), revision.GetAuthorName()];
	}
	function getRevisions()
	{
		return Api.GetDocument().GetAllRevisions();
	}
	function addFieldChar(run, type)
	{
		run.Run.AddToContent(-1, new ParaFieldChar(type, AscTest.GetLogicDocument()));
	}
	/**
	 * A field whose result goes on in the next paragraph, as in a table of contents
	 */
	function addFieldOverTwoParagraphs(code)
	{
		const first = addParagraph("");
		const run   = first.AddText("");
		addFieldChar(run, fldchartype_Begin);
		run.Run.AddInstrText(code);
		addFieldChar(run, fldchartype_Separate);
		first.AddText("Chapter 1");

		const last = addParagraph("Chapter 2");
		addFieldChar(last.AddText(""), fldchartype_End);
		AscTest.Recalculate();
		return [first, last];
	}

	QUnit.test("The assistant is the author without a signed-in user", function (assert)
	{
		const paragraph = addParagraph("One");
		track("Assistant");
		paragraph.AddText(" two");
		assert.deepEqual(getRevisions().map(describe), [["TextAdd", " two", "Assistant"]]);
		assert.ok(getRevisions()[0].GetDate() > 0, "Date");
	});

	QUnit.test("The signed-in user comes back after the assistant", function (assert)
	{
		const userInfo = new Asc.asc_CUserInfo();
		userInfo.put_Id("anna-id");
		userInfo.put_FullName("Anna");
		AscTest.Editor.DocInfo = new Asc.asc_CDocInfo();
		AscTest.Editor.DocInfo.put_UserInfo(userInfo);

		const doc = Api.GetDocument();
		doc.SetAssistantTrackRevisions(false);
		assert.strictEqual(userInfo.get_FullName(), "Anna", "Switching off what isn't on changes nothing");
		track("Assistant");
		track("Second assistant");
		assert.strictEqual(userInfo.get_FullName(), "Second assistant");
		doc.SetAssistantTrackRevisions(false);
		assert.strictEqual(userInfo.get_FullName(), "Anna");
		assert.strictEqual(userInfo.get_Id(), "anna-id");
		assert.strictEqual(doc.IsTrackRevisions(), false);
	});

	QUnit.test("The assistant is tracked when the user has switched tracking off", function (assert)
	{
		const logicDocument = AscTest.GetLogicDocument();
		const global        = logicDocument.GetGlobalTrackRevisions();
		const paragraph     = addParagraph("One");
		logicDocument.SetLocalTrackRevisions(false);
		track("Assistant");
		paragraph.AddText(" two");
		assert.strictEqual(getRevisions().length, 1, "Tracked");
		assert.strictEqual(logicDocument.GetGlobalTrackRevisions(), global, "The setting of the document stays");
		Api.GetDocument().SetAssistantTrackRevisions(false);
		assert.strictEqual(logicDocument.GetLocalTrackRevisions(), false, "The setting of the user comes back");
	});

	QUnit.test("Accept and reject single changes", function (assert)
	{
		const paragraph = addParagraph("Start ");
		track("Anna");
		paragraph.AddText("same ");
		track("Bo");
		paragraph.AddText("other ");
		track("Anna");
		paragraph.AddText("same ");

		const revisions = getRevisions();
		assert.deepEqual(revisions.map(describe), [["TextAdd", "same ", "Anna"], ["TextAdd", "other ", "Bo"], ["TextAdd", "same ", "Anna"]]);
		assert.strictEqual(new Set(revisions.map(function(revision) {return revision.GetInternalId();})).size, 3, "Different ids");
		assert.strictEqual(revisions[0].GetClassType(), "revision");
		assert.ok(revisions[0].GetElement().GetText().indexOf("Start") === 0, "Paragraph of the change");

		assert.strictEqual(revisions[1].Accept(), true, "Accept the one in the middle");
		assert.strictEqual(revisions[0].Accept(), true, "Accept the first");
		assert.deepEqual(getRevisions().map(describe), [["TextAdd", "same ", "Anna"]], "The last one is left");
		assert.strictEqual(getRevisions()[0].GetInternalId(), revisions[2].GetInternalId(), "Its id stays");
		assert.strictEqual(revisions[0].Accept(), false, "It can't be accepted twice");
		assert.strictEqual(paragraph.GetText().trim(), "Start same other same");
		assert.strictEqual(revisions[2].Reject(), true, "Reject the last with the object from the start");
		assert.strictEqual(paragraph.GetText().trim(), "Start same other");
	});

	QUnit.test("Additions of one author that come to lie next to each other are one change", function (assert)
	{
		const paragraph = addParagraph("Start ");
		track("Anna");
		paragraph.AddText("one ");
		track("Bo");
		paragraph.AddText("other ");
		track("Anna");
		paragraph.AddText("two ");
		getRevisions()[1].Reject();
		assert.deepEqual(getRevisions().map(describe), [["TextAdd", "one two ", "Anna"]]);
	});

	QUnit.test("The style and settings of a paragraph are tracked", function (assert)
	{
		const doc = Api.GetDocument();
		const style = doc.CreateStyle("Review style");
		const paragraph = addParagraph("Text");
		paragraph.SetStyle(style);
		paragraph.SetJc("right");
		assert.deepEqual(getRevisions(), [], "Nothing is tracked without the mode");

		track("Assistant");
		paragraph.SetJc("center");
		paragraph.SetStyle(doc.CreateStyle("Other review style"));
		const revisions = getRevisions();
		assert.deepEqual(revisions.map(describe), [["ParaPr", "", "Assistant"]], "One change");
		assert.strictEqual(revisions[0].Reject(), true);
		assert.strictEqual(paragraph.GetStyle().GetName(), "Review style", "The style is back");
		assert.strictEqual(paragraph.GetJc(), "right", "The alignment is back");

		const free = Api.CreateParagraph();
		free.SetJc("center");
		assert.notOk(free.Paragraph.HavePrChange(), "A paragraph outside the document has no tracked changes");
	});

	QUnit.test("Fields of a paragraph, a range and the document", function (assert)
	{
		const before = addParagraph("Before");
		const field  = addFieldOverTwoParagraphs('TOC \\o "1-3"');
		const after  = addParagraph("After");
		const getCodes = function(object) {return object.GetAllFields().map(function(item) {return item.GetCode();});};

		assert.deepEqual(getCodes(before), []);
		assert.deepEqual(getCodes(field[0]), ['TOC \\o "1-3"'], "Where it begins");
		assert.deepEqual(getCodes(field[1]), ['TOC \\o "1-3"'], "Where it ends");
		assert.deepEqual(getCodes(after), []);
		assert.deepEqual(getCodes(Api.GetDocument()), ['TOC \\o "1-3"']);
		assert.deepEqual(getCodes(field[1].GetRange(1, 4)), ['TOC \\o "1-3"'], "Range in the result");
		assert.deepEqual(getCodes(after.GetRange(0, 3)), []);

		const item = Api.GetDocument().GetAllFields()[0];
		assert.strictEqual(item.GetClassType(), "field");
		assert.ok(/Chapter 1[\s\S]*Chapter 2/.test(item.GetText()), "Result: " + item.GetText());
	});

	QUnit.test("Deleting a paragraph doesn't cut a field in two", function (assert)
	{
		const field = addFieldOverTwoParagraphs('TOC \\o "1-3"');
		const after = addParagraph("After");
		const count = Api.GetDocument().GetElementsCount();

		assert.strictEqual(field[0].Delete(), false, "The beginning of the field");
		assert.strictEqual(field[1].Delete(), false, "The end of the field");
		track("Assistant");
		assert.strictEqual(field[0].Delete(), false, "As a tracked change");
		assert.strictEqual(Api.GetDocument().GetElementsCount(), count);
		assert.deepEqual(getRevisions(), []);
		Api.GetDocument().SetAssistantTrackRevisions(false);
		assert.strictEqual(after.Delete(), true, "A paragraph without a field");
	});

	QUnit.test("Search over the ends of paragraphs", function (assert)
	{
		const document = Api.GetDocument();
		addParagraph("The first ends here.");
		addParagraph("Middle");
		addParagraph("Then the last one");
		assert.strictEqual(document.Search("here.^pMiddle", true).length, 1, "Two paragraphs");
		assert.strictEqual(document.Search("HERE.\nmiddle\rthen", false).length, 1, "Three paragraphs, line breaks");
		assert.strictEqual(document.Search("HERE.^pMiddle", true).length, 0, "Other case");
		assert.strictEqual(document.Search("first^pMiddle", true).length, 0, "Not at the end");
		assert.strictEqual(document.Search("here.^pMiddle^p^pThen", true).length, 0, "No empty paragraph there");

		const range = document.Search("here.^pMiddle^pThen", true)[0];
		assert.strictEqual(range.GetText({"ParaSeparator" : "|"}), "here.|Middle|Then", "The range holds the text");
	});

	QUnit.test("Type over a range", function (assert)
	{
		const document  = Api.GetDocument();
		const paragraph = addParagraph("A plain ");
		paragraph.AddText("bold").SetBold(true);
		paragraph.AddText(" text");
		const getTexts = function()
		{
			return AscTest.GetLogicDocument().Content.slice(-3).map(function (item)
			{
				return Api.private_CreateApiParagraph(item).GetText().trim();
			});
		};

		assert.strictEqual(document.Search("bold", true)[0].SetText("strong"), true);
		assert.strictEqual(paragraph.GetText().trim(), "A plain strong text");
		assert.strictEqual(document.Search("strong", true)[0].GetTextPr().GetBold(), true, "Keeps the formatting");

		document.Search("strong", true)[0].SetText("one\nmiddle\r\ntwo");
		assert.deepEqual(getTexts(), ["A plain one", "middle", "two text"], "Line breaks begin paragraphs");

		document.Search("one^pmiddle^ptwo", true)[0].SetText("1");
		assert.strictEqual(getTexts().pop(), "A plain 1 text", "Paragraphs are joined again");
	});

	QUnit.test("Type over a range with tracked changes", function (assert)
	{
		const document  = Api.GetDocument();
		const paragraph = addParagraph("Within 5 days");
		track("Anna");
		document.Search("5", true)[0].SetText("8");
		assert.deepEqual(getRevisions().map(describe).sort(), [["TextAdd", "8", "Anna"], ["TextRem", "5", "Anna"]]);
		document.RejectAllRevisionChanges();
		assert.strictEqual(paragraph.GetText().trim(), "Within 5 days", "Rejected");
	});
});
