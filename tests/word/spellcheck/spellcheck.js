/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {

	let logicDocument = AscTest.CreateLogicDocument();

	function collectWords(text, softHyphenPos)
	{
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		AscTest.AddTextToParagraph(p, text);
		if (undefined !== softHyphenPos)
			p.GetElement(0).AddToContent(softHyphenPos, AscWord.CreateSoftHyphen());

		p.SpellChecker.Clear();
		p.private_CollectSpellCheckerElements(true);
		return p.SpellChecker.Elements.map(function(element) { return element.GetWord(); });
	}

	QUnit.module("Spell check word collection");

	QUnit.test("Emoji are not words", function (assert)
	{
		assert.deepEqual(collectWords("Hallo 😀🦄🌈 Welt"), ["Hallo", "Welt"], "standalone emoji");
		assert.deepEqual(collectWords("Hallo🦄Welt"), ["Hallo", "Welt"], "emoji between letters splits the word");
		assert.deepEqual(collectWords("👍🏽 🇩🇪 ❤️"), [], "skin tone, flag and heart");
		assert.deepEqual(collectWords("Hallo 🏳️‍🌈 ❤️‍🔥 Welt"), ["Hallo", "Welt"], "ZWJ sequences with variation selectors");
	});

	QUnit.test("Letters are still words", function (assert)
	{
		assert.deepEqual(collectWords("Straße über café"), ["Straße", "über", "café"], "BMP letters");
		// Deseret lowercase, above U+FFFF
		assert.deepEqual(collectWords("𐐨𐐯"), ["𐐨𐐯"], "letters above U+FFFF stay intact");
		assert.deepEqual(collectWords("𐐨 a"), [], "a single letter above U+FFFF is skipped like a single BMP letter");
		assert.deepEqual(collectWords("क्‍ष"), ["क्‍ष"], "ZWJ inside an Indic word");
	});

	QUnit.test("Soft hyphens don't split words", function (assert)
	{
		assert.deepEqual(collectWords("hyphen word", 2), ["hyphen", "word"], "Inside a word");
		assert.deepEqual(collectWords("hyphen word", 0), ["hyphen", "word"], "Before a word");
	});

	QUnit.test("Signs of symbol fonts are not words", function (assert)
	{
		const p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		["Hallo", "abc", "Welt"].forEach(function(text, index)
		{
			const run = new AscWord.Run(p);
			run.AddText(text);
			if (1 === index)
				run.Set_RFonts2({Ascii : {Name : "Wingdings", Index : -1}, HAnsi : {Name : "Wingdings", Index : -1}});
			p.AddToContent(index, run);
		});

		p.SpellChecker.Clear();
		p.private_CollectSpellCheckerElements(true);
		assert.deepEqual(p.SpellChecker.Elements.map(function(element) { return element.GetWord(); }), ["Hallo", "Welt"]);
	});
});
